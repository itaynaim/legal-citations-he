"""A temporary folder with a draft, and the engine run on it: shared by the test files."""
import contextlib
import io
import json
import os
import sys
import tempfile
import unittest
import zipfile
from unittest import mock

SCRIPTS = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                       "plugins", "legal-citations-he", "skills", "legal-citations-he", "scripts")
if SCRIPTS not in sys.path:
    sys.path.insert(0, SCRIPTS)
import certainty  # noqa: E402
import docx_cite as dc  # noqa: E402
import minixml as etree  # noqa: E402
import verify_docx as vd  # noqa: E402

FULL = "אלון לוי \"זמן ומקום\" <b>משפט ומרחב</b> ד 45[[, {page}]] (2019)"
SHORT = "לוי, לעיל ה\"ש {n}[[, בעמ' {page}]]"


def source(**extra):
    return dict({"full": FULL, "short": SHORT}, **extra)


class Workspace(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.draft = os.path.join(tmp.name, "עבודה.docx")
        self.out = os.path.join(tmp.name, "עבודה - עם אזכורים.docx")
        self.report = os.path.join(tmp.name, "עבודה - עם אזכורים - דוח ודאות.docx")
        self.dir = tmp.name

    def run_cmd(self, cmd, sources, plan):
        paths = []
        for name, obj in (("sources.json", sources), ("sites.json", plan)):
            paths.append(os.path.join(self.dir, name))
            with open(paths[-1], "w", encoding="utf-8") as fh:
                json.dump(obj, fh, ensure_ascii=False)
        argv = ["docx_cite.py", cmd, self.draft, "--sources", paths[0], "--sites", paths[1]]
        if cmd == "apply":
            argv += ["--out", self.out, "--strict"]
        old, sys.argv, screen = sys.argv, argv, io.StringIO()
        try:
            with contextlib.redirect_stdout(screen):
                dc.main()
        finally:
            sys.argv = old
        return screen.getvalue()

    def levels(self, sources, plan):
        """{footnote number: (level, reasons)} as computed for the report."""
        return {row.number: (row.level, " ".join(row.reasons)) for row in self.rows(sources, plan)}

    def rows(self, sources, plan):
        with mock.patch.object(certainty, "write_report", wraps=certainty.write_report) as report:
            self.run_cmd("apply", sources, plan)
        return report.call_args[0][2]

    def report_text(self):
        with zipfile.ZipFile(self.report) as z:
            doc = etree.fromstring(z.read("word/document.xml"))
        return "\n".join(dc.para_text(p) for p in doc.iter(dc.W + "p"))

    def notes(self):
        parts = dc.load_docx(self.out)
        root = etree.fromstring(parts["word/footnotes.xml"])
        return {int(n.get(dc.W + "id")): vd.note_text(n) for n in root.findall(dc.W + "footnote") if dc.is_numbered_note(n)}
