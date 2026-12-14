"""certainty.py — how sure can the author be of each footnote, and what was left undone.

The level is computed from evidence that the plan declares, never from a feeling:

  "basis" of a source (in sources.json), and of a pinpoint (in the citation, in sites.json):
    "file"    read in a file the author attached        + "evidence": file name and page
    "web"     read on a page that was opened            + "evidence": its address
    "search"  seen only in search results, page unopened (the details must be in <hl>)
    "draft"   as the author wrote it (also when no basis is given)
  "doubt" of a site: one line on what is unclear.

A footnote is as certain as its weakest part. The report is a separate Word file for the author.
"""
import re
from collections import namedtuple
from urllib.parse import quote

import minixml as etree
from docx_package import CT_NS, OFFICE_REL, PKG_REL_NS, W_NS, save_docx, w
from sentences import SENTENCE_END, TRAILING_CLOSERS, parentheses, sentence_around

HIGH, MEDIUM, LOW = "high", "medium", "low"
RANK = {HIGH: 0, MEDIUM: 1, LOW: 2}
BASES = ("file", "web", "search", "draft")
# a section number is part of the author's own statement, so it stands or falls with the law itself
PINS = ("page", "para", "raw")
SECONDARY_SITES = ("wikipedia.org",)
REPORT_SUFFIX = " - דוח ודאות.docx"

YELLOW_RE = re.compile(r"<hl>(.*?)</hl>", re.S)
ANY_TAG_RE = re.compile(r"</?(?:b|i|sc|u|hl|L|R)>")
OPTIONAL_RE = re.compile(r"\[\[.*?\]\]", re.S)
ADDRESS_RE = re.compile(r"""https?://[^\s<>]*[^\s<>.,;:)"']""")
URL_SAFE = "%/:?#[]@!$&'()*+,;=~"  # what an address may hold as is; the rest (Hebrew, quotation marks) is encoded
SITE_RE = re.compile(r"https?://(?:www\.)?([^/?#]+)")
TODO_WORDS = "חסר|לאמת|להשלים|להוסיף|לבדוק|לברר"
MARK_RE = re.compile(
    r"\[\s*(?:%s|מקור\s*[?:])[^\[\]]*\]" % TODO_WORDS
    + r"|\(\s*(?:%s|בהערת שוליים)(?![א-ת])[^()]*\)" % TODO_WORDS
    + r"|עמ['׳’]\s*(?:\?|_{2,})"
    + r"|\[\s*\?+\s*\]"
    + r"""|\(\s*(?:הערה|הערת שוליים|ה["״]ש|מקור)?\s*\?*\s*\)""")
# parentheses that are part of the text, not a source
PROSE_RE = re.compile(r"\(\s*(?:להלן|ראו (?:פרק|חלק|לעיל|להלן)|ה?הדגש|התרגום|תרגום|כך ב|[א-תA-Za-z]{1,2}\s*\)|\d{1,4}\s*\))")

Row = namedtuple("Row", "number level reasons markup place")
Undone = namedtuple("Undone", "where text why need")


def plain(markup):
    return ANY_TAG_RE.sub("", markup).strip()


# ----------------------------------------------------------------------------
# levels
# ----------------------------------------------------------------------------
def check_basis(owner, item):
    basis = item.get("basis", "draft")
    if basis not in BASES:
        raise ValueError("%s: basis must be one of %s, not %r. What you only remember is not a basis: "
                         "look it up, or mark it <hl>[לאמת …]</hl>" % (owner, ", ".join(BASES), basis))
    return basis


def check_sources(sources):
    for key, src in sources.items():
        if isinstance(src, dict) and check_basis("source %s" % key, src) == "search" and "<hl>" not in src.get("full", ""):
            raise ValueError("source %s: its details were seen only in search results, so they must be yellow in the "
                             "footnote; wrap them in <hl>…</hl> in \"full\", or open the page and set basis to \"web\"" % key)


def judge(item, what):
    """(level, reason) for one declared basis; `what` is 'הפרטים' or the pinpoint."""
    basis, evidence = item.get("basis", "draft"), (item.get("evidence") or "").strip()
    if basis == "search":
        return LOW, "%s: הושלם מתוצאות חיפוש, בלי לפתוח את המקור" % what
    if basis == "draft":
        return MEDIUM, "%s: לפי מה שכתבתם, לא נבדק מול המקור" % what
    if not evidence or (basis == "web" and not ADDRESS_RE.search(evidence)):
        return MEDIUM, "%s: לא נרשם מול מה נבדק" % what
    if any(site in evidence for site in SECONDARY_SITES):
        return MEDIUM, "%s: נבדק רק במקור משני, %s" % (what, evidence)
    return HIGH, "%s: נבדק מול %s" % (what, evidence)


def source_name(src):
    name = plain(OPTIONAL_RE.sub("", src.get("short") or src.get("full") or ""))
    return re.sub(r"\{\w+\}|^(?:ס|תק)['׳]\s*(?:\{\w+\}\s*)?", "", name.split(",")[0]).strip()


def judge_cite(cite, src, several):
    name = " של %s" % source_name(src) if several else ""
    found = [judge(src, "פרטי המקור%s" % name)]
    for pin in PINS:
        value = str(cite.get(pin) or "")
        if value and "<hl>" not in value:
            found.append(judge(cite, "ההפניה ל%s%s" % ({"page": "עמ' ", "para": "פס' ", "raw": ""}[pin] + plain(value), name)))
    return found


def grade(groups, sources, places):
    """One Row per footnote. Judged from the sites themselves, so merging loses no doubt and no evidence."""
    rows = []
    for g in groups:
        sites = [m[0] for m in g["members"] if not m[0].get("_kept")]
        if not sites:
            continue
        cites = [p for s in sites for p in s.get("parts", []) if isinstance(p, dict)]
        found = [f for c in cites for f in judge_cite(c, sources[c["src"]], len({c["src"] for c in cites}) > 1)]
        markup = " ".join(g["rendered"])
        missing = [re.sub(r"^לאמת\s+", "", plain(y).strip("[] ")) for y in YELLOW_RE.findall(markup)]
        if missing:
            found.append((LOW, "להשלים: %s" % ", ".join(dict.fromkeys(missing))))
        found += [(LOW, str(s["doubt"])) for s in sites if s.get("doubt")]
        if not found:
            found = [(MEDIUM, "הערה בלי מקור רשום: הטקסט לפי מה שכתבתם")]
        level = max((f[0] for f in found), key=RANK.get)
        # what lowered the level comes first; the same reason is said once
        reasons = list(dict.fromkeys(r for _, r in sorted(found, key=lambda f: -RANK[f[0]])))
        rows.append(Row(g["number"], level, reasons, markup, places.get(g["number"], "")))
    return rows


# ----------------------------------------------------------------------------
# what was not done
# ----------------------------------------------------------------------------
def check_not_done(items, texts, note_texts, claimed):
    """Validate "not_done" and return [Undone]. texts: paragraph texts; note_texts: {number: text}."""
    out = []
    for k, item in enumerate(items, 1):
        owner = "not_done item %d" % k
        for field in ("why", "need"):
            if not (item.get(field) or "").strip():
                raise ValueError("%s: %r is missing; say why it was left and what the author should give (need)" % (owner, field))
        if item.get("fn") is not None:
            fid = int(item["fn"])
            if fid not in note_texts:
                raise ValueError("%s: the document has no footnote %d" % (owner, fid))
            if fid in claimed:
                raise ValueError("%s: footnote %d also has a site in \"sites\"; keep only one of the two" % (owner, fid))
            out.append(Undone("הערה %d בטיוטה" % fid, note_texts[fid], item["why"], item["need"]))
            continue
        para, text = item.get("para"), item.get("text") or ""
        if not isinstance(para, int) or not 0 <= para < len(texts) or not text or text not in texts[para]:
            raise ValueError("%s: needs \"fn\", or \"para\" with \"text\" copied exactly from that paragraph" % owner)
        s = texts[para].index(text)
        out.append(Undone("בגוף הטקסט", sentence_around(texts[para], s, s + len(text)), item["why"], item["need"]))
    return out


def unhandled_marks(texts, handled):
    """Author's marks ("[חסר מקור]", "עמ' ?") that the plan neither uses nor lists. handled: {para: [(start, end)]}."""
    out = []
    for i, text in enumerate(texts):
        for m in MARK_RE.finditer(text):
            if not any(s < m.end() and m.start() < e for s, e in handled.get(i, [])):
                out.append((i, m.group(0)))
    return out


def source_parentheses(text):
    """[(start, end)] of the parentheses that close a sentence, the place where a source is given."""
    out = []
    for s, e in parentheses(text):
        before, after = text[:s].rstrip().rstrip(TRAILING_CLOSERS), text[e:].lstrip(TRAILING_CLOSERS + " ")
        closes = not after or after[0] in SENTENCE_END or before[-1:] in tuple(SENTENCE_END)
        if closes and not PROSE_RE.match(text, s):
            out.append((s, e))
    return out


def unhandled_parentheses(texts, handled):
    """Parentheses that close a sentence and that the plan does not mention."""
    return [(i, text[s:e]) for i, text in enumerate(texts) for s, e in source_parentheses(text)
            if not MARK_RE.search(text[s:e]) and not any(a < e and s < b for a, b in handled.get(i, []))]


def summary(rows, undone):
    """One line for the message to the author: how many footnotes there are at each level, and which."""
    def level(lv):
        numbers = [r.number for r in rows if r.level == lv]
        return "%s %d%s" % (lv, len(numbers), " %s" % numbers if numbers else "")
    return "CERTAINTY: %s, not done %d" % (", ".join(map(level, RANK)), len(undone))


# ----------------------------------------------------------------------------
# the report as a Word file
# ----------------------------------------------------------------------------
FONT, SIZE = "David", 22
EVIDENCE_COLUMN = "על מה זה מבוסס"
PAGE_WIDTH = 9638  # A4 less 2 cm margins, in twentieths of a point
SECTIONS = (
    (LOW, "ודאות נמוכה", "F8D7DA", "חסר פרט, או שיש ספק. אל תגישו לפני שבדקתם."),
    (MEDIUM, "ודאות בינונית", "FFF3CD", "האזכור מסודר לפי הכללים, אבל פרט אחד לפחות נלקח ממה שכתבתם ולא נבדק מול המקור."),
    (HIGH, "ודאות גבוהה", "D4EDDA", "כל הפרטים נבדקו מול קובץ שצירפתם או מול דף שנפתח."),
)
INTRO = ("הדוח אומר עד כמה פרטי האזכור (שם, שנה, כרך, עמוד) נבדקו, ומול מה. "
         "הוא לא בודק אם המקור באמת תומך במה שכתבתם. את זה צריך לבדוק בעצמכם.")


class Report:
    """Builds the body; make_runs(markup, direction, font, half_points) is the engine's own run builder."""

    def __init__(self, make_runs):
        self.make_runs = make_runs
        self.root = etree.fromstring('<w:document xmlns:w="%s"><w:body/></w:document>' % W_NS)
        self.body = self.root.find(w("body"))

    def paragraph(self, markup, parent=None, size=SIZE, after=80, keep_next=False, links=False):
        """links: show each address as the name of its site, with a link (plain text only)."""
        p = etree.SubElement(self.body if parent is None else parent, w("p"))
        ppr = etree.SubElement(p, w("pPr"))
        if keep_next:
            etree.SubElement(ppr, w("keepNext"))
        etree.SubElement(ppr, w("bidi"))
        etree.SubElement(ppr, w("spacing")).set(w("after"), str(after))
        for line_no, line in enumerate(markup.split("\n")):
            if line_no:
                etree.SubElement(etree.SubElement(p, w("r")), w("br"))
            at = 0
            for m in ADDRESS_RE.finditer(line) if links else ():
                self.runs(p, line[at:m.start()], size)
                link = etree.SubElement(p, w("fldSimple"))
                link.set(w("instr"), 'HYPERLINK "%s"' % quote(m.group(0), safe=URL_SAFE))
                self.runs(link, "<u>%s</u>" % SITE_RE.match(m.group(0)).group(1), size)
                at = m.end()
            self.runs(p, line[at:], size)

    def runs(self, parent, markup, size):
        for run in self.make_runs(markup, "R", FONT, size) if markup else []:
            parent.append(run)

    def table(self, header, rows, shares, shade):
        tbl = etree.SubElement(self.body, w("tbl"))
        pr = etree.SubElement(tbl, w("tblPr"))
        etree.SubElement(pr, w("bidiVisual"))
        width = etree.SubElement(pr, w("tblW"))
        width.set(w("w"), str(PAGE_WIDTH)); width.set(w("type"), "dxa")
        borders = etree.SubElement(pr, w("tblBorders"))
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            b = etree.SubElement(borders, w(side))
            b.set(w("val"), "single"); b.set(w("sz"), "4"); b.set(w("color"), "BFBFBF")
        etree.SubElement(pr, w("tblLayout")).set(w("type"), "fixed")
        padding = etree.SubElement(pr, w("tblCellMar"))
        for side, x in (("top", "40"), ("left", "90"), ("bottom", "40"), ("right", "90")):
            m = etree.SubElement(padding, w(side))
            m.set(w("w"), x); m.set(w("type"), "dxa")
        widths = [PAGE_WIDTH * s // sum(shares) for s in shares]
        grid = etree.SubElement(tbl, w("tblGrid"))
        for x in widths:
            etree.SubElement(grid, w("gridCol")).set(w("w"), str(x))
        for k, cells in enumerate([["<b>%s</b>" % h for h in header]] + rows):
            tr = etree.SubElement(tbl, w("tr"))
            trpr = etree.SubElement(tr, w("trPr"))
            etree.SubElement(trpr, w("cantSplit"))
            if k == 0:
                etree.SubElement(trpr, w("tblHeader"))
            for c, (x, markup) in enumerate(zip(widths, cells)):
                tc = etree.SubElement(tr, w("tc"))
                tcpr = etree.SubElement(tc, w("tcPr"))
                tcw = etree.SubElement(tcpr, w("tcW"))
                tcw.set(w("w"), str(x)); tcw.set(w("type"), "dxa")
                if k == 0:
                    shd = etree.SubElement(tcpr, w("shd"))
                    shd.set(w("val"), "clear"); shd.set(w("color"), "auto"); shd.set(w("fill"), shade)
                self.paragraph(markup or " ", tc, size=20, after=0, links=k > 0 and header[c] == EVIDENCE_COLUMN)
        self.paragraph(" ", after=0)

    def save(self, path):
        save_docx(_package(self.finish()), path)

    def finish(self):
        sect = etree.SubElement(self.body, w("sectPr"))
        size = etree.SubElement(sect, w("pgSz"))
        size.set(w("w"), "11906"); size.set(w("h"), "16838")
        margins = etree.SubElement(sect, w("pgMar"))
        for side in ("top", "right", "bottom", "left"):
            margins.set(w(side), "1134")
        for side in ("header", "footer"):
            margins.set(w(side), "567")
        margins.set(w("gutter"), "0")
        etree.SubElement(sect, w("bidi"))
        return etree.tostring(self.root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _package(document):
    ct = ('<Types xmlns="%s"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.'
          'wordprocessingml.document.main+xml"/></Types>' % CT_NS)
    rels = ('<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/officeDocument" Target="word/document.xml"/>'
            '</Relationships>' % (PKG_REL_NS, OFFICE_REL))
    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    return {"[Content_Types].xml": (head + ct).encode(), "_rels/.rels": (head + rels).encode(), "word/document.xml": document}


def write_report(path, paper, rows, undone, make_runs):
    """rows: [Row] with display-ready markup; undone: [Undone]. Sections that need the author come first."""
    r = Report(make_runs)
    r.paragraph("<b>דוח ודאות: %s</b>" % paper, size=32, after=120)
    r.paragraph(INTRO, after=160)
    count = {lv: [x for x in rows if x.level == lv] for lv in RANK}
    r.table(["מה", "כמה"], [["לא בוצע", str(len(undone))]] + [[name, str(len(count[lv]))] for lv, name, _, _ in SECTIONS],
            (3, 1), "E9ECEF")
    if undone:
        r.paragraph("<b>לא בוצע</b>", size=28, keep_next=True)
        r.paragraph("המקומות האלה נשארו כמו שכתבתם, כי לא היה ברור מה המקור.", keep_next=True)
        r.table(["איפה", "מה כתוב", "למה לא בוצע", "מה צריך מכם"],
                [[u.where, u.text, u.why, u.need] for u in undone], (2, 4, 3, 4), "E2E3E5")
    for level, name, shade, meaning in SECTIONS:
        if count[level]:
            r.paragraph("<b>%s</b>" % name, size=28, keep_next=True)
            r.paragraph(meaning, keep_next=True)
            r.table(['ה"ש', "המשפט בעבודה", "ההערה", EVIDENCE_COLUMN],
                    [[str(x.number), x.place, x.markup, "\n".join(x.reasons)] for x in count[level]], (1, 4, 5, 5), shade)
    r.save(path)
