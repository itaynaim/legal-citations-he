#!/usr/bin/env python3
"""verify_docx.py — check a .docx that docx_cite.py wrote, without Word or LibreOffice.

Usage: python3 verify_docx.py OUT.docx [--against IN.docx]

Exit code 0 = no errors. WARNING lines are things a person should look at.
"""
import argparse
import difflib
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # "python -I" hides the folder of the script
import minixml as etree  # noqa: E402
from docx_cite import body_paragraphs, para_text, run_cli  # noqa: E402
from docx_package import auto_marks, is_numbered_note, load_docx, localname, read_parts, w  # noqa: E402

MARK_RE = re.compile(r"\[\^(\d+)\]")
INVISIBLE_RE = re.compile("[‎‏]")
SUPRA_RE = re.compile(r'(?:לעיל|להלן) ה"ש (\d+)')


def note_text(note):
    """Visible text of a footnote; field codes are w:instrText, so only their cached result shows."""
    return INVISIBLE_RE.sub("", " ".join(para_text(p, False) for p in note.findall(".//" + w("p")))).strip()


def check_structure(parts):
    errors = []
    for name, data in parts.items():
        if name.endswith((".xml", ".rels")):
            try:
                etree.fromstring(data)
            except ValueError as e:
                errors.append("%s: %s" % (name, e))
    return errors


def left_as_is(note):
    """True for a footnote that is yellow from end to end: the author's own words, kept because they were not understood."""
    runs = [r for r in note.iter(w("r")) if INVISIBLE_RE.sub("", "".join(t.text or "" for t in r.iter(w("t")))).strip()]
    return bool(runs) and all(any(True for _ in r.iter(w("highlight"))) for r in runs)


def check_notes(doc, notes):
    errors, warnings = [], []
    marks = [int(m.get(w("id"))) for m in auto_marks(doc)]
    bodies = {int(n.get(w("id"))): n for n in notes.findall(w("footnote")) if is_numbered_note(n)}
    if sorted(marks) != sorted(bodies):
        errors.append("footnote marks and footnote texts do not match: %s" % sorted(set(marks) ^ set(bodies)))
    if marks != sorted(marks):
        errors.append("footnote ids are not in the order of the text")
    names = {b.get(w("name")) for b in doc.iter(w("bookmarkStart"))}
    for n, note in sorted(bodies.items()):
        text = note_text(note)
        if not text:
            errors.append("footnote %d is empty" % n)
        elif text[-1] not in ".?!" and not text.endswith((".]", '."', ".)")) and text[-1] != "]":
            if not left_as_is(note):
                warnings.append("footnote %d does not end with a period: …%s" % (n, text[-40:]))
        for field in note.iter(w("instrText")):
            m = re.search(r"NOTEREF (\S+)", field.text or "")
            if m and m.group(1) not in names:
                errors.append("footnote %d refers to a missing bookmark %s" % (n, m.group(1)))
        for m in SUPRA_RE.finditer(text):
            target = int(m.group(1))
            if target not in bodies:
                errors.append('footnote %d points to ה"ש %d, which does not exist' % (n, target))
            elif m.group(0).startswith("לעיל") and target >= n:
                errors.append('footnote %d says לעיל ה"ש %d, which is not before it' % (n, target))
        if any(localname(h) == "highlight" for h in note.iter(w("highlight"))):
            warnings.append("footnote %d still has a yellow item to complete: %s" % (n, text[:110]))
    return errors, warnings


def check_placement(doc):
    out = []
    for i, p in enumerate(body_paragraphs(doc)):
        t = para_text(p)
        for m in MARK_RE.finditer(t):
            before = t[:m.start()].rstrip("\"'”״)]")
            if MARK_RE.search(t[max(0, m.start() - 8):m.start()] + "|") and t[:m.start()].endswith("]"):
                out.append("P%d: marks stand next to each other at footnote %s" % (i, m.group(1)))
            elif before and before[-1] not in ".?!" and t[m.end():].strip():
                out.append("P%d: mark %s is in the middle of a sentence" % (i, m.group(1)))
    return out


def body_changes(doc, original):
    """Paragraphs whose own words changed (marks aside): [(before, after)]."""
    def texts(root):
        return [re.sub(r"\s+", " ", MARK_RE.sub("", para_text(p))).strip() for p in body_paragraphs(root)]
    return [(a, b) for a, b in zip(texts(original), texts(doc)) if a != b]


def short_diff(a, b):
    ops = difflib.SequenceMatcher(a=a, b=b, autojunk=False).get_opcodes()
    return "; ".join("-[%s] +[%s]" % (a[i1:i2], b[j1:j2]) for tag, i1, i2, j1, j2 in ops if tag != "equal")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("docx")
    ap.add_argument("--against", help="the draft the file was made from: lists every change in the body text")
    args = ap.parse_args()
    errors = check_structure(read_parts(args.docx))
    parts = load_docx(args.docx)
    doc = etree.fromstring(parts["word/document.xml"])
    if "word/footnotes.xml" not in parts:
        sys.exit("ERROR: the file has no footnotes")
    more, warnings = check_notes(doc, etree.fromstring(parts["word/footnotes.xml"]))
    errors += more
    warnings += check_placement(doc)
    if args.against:
        original = etree.fromstring(load_docx(args.against)["word/document.xml"])
        if len(body_paragraphs(original)) != len(body_paragraphs(doc)):
            errors.append("the number of paragraphs changed")
        for a, b in body_changes(doc, original):
            print("BODY CHANGED: %s" % short_diff(a, b))
    for m in warnings:
        print("WARNING:", m)
    for m in errors:
        print("ERROR:", m)
    print("%s: %d footnotes, %d errors, %d warnings" % ("FAILED" if errors else "OK", len(auto_marks(doc)), len(errors), len(warnings)))
    sys.exit(1 if errors else 0)


if __name__ == "__main__":
    run_cli(main)
