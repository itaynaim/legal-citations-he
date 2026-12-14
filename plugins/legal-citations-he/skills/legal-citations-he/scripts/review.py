"""review.py — what the author approves before any footnote is written.

    python3 review.py scan   IN.docx
    python3 review.py report IN.docx --review review.json --out "IN - לפני עבודה.docx"

scan lists every place the author marked, numbered in the order of the text: footnotes, parentheses, to-do marks;
and quotations that have no mark at all. report turns the decisions about them into a Word file for the author.

review.json:
  "sources":  { key: {name, file?, missing?} }
  "places":   [ {n, src: [key, …], todo?, ask?}  |  {n, ask}  |  {n, keep} ]      one entry for every scanned number
  "unmarked": [ {para, text, why} ]                 sentences with no mark that may need a source
"""
import argparse
import json
import os
import re
import sys
from collections import namedtuple

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # "python -I" hides the folder of the script
import minixml as etree  # noqa: E402
from certainty import MARK_RE, PROSE_RE, Report, source_parentheses  # noqa: E402
from docx_cite import ParaEditor, body_paragraphs, build_runs, fn_ref_positions, footnote_texts, run_cli  # noqa: E402
from docx_package import load_docx  # noqa: E402
from sentences import parentheses, sentence_around, sentence_span  # noqa: E402

SOURCE_HINT_RE = re.compile(r"""עמ['׳’]|[א-ת]["״][א-ת]|\sנ['׳’]\s|\bv\.?\s|סעיף|ס['׳’]\s*\d|חוק|\d{3,}|https?://|\.(?:pdf|docx?)\b""")
QUOTE_RE = re.compile(r"""(?<![\wא-ת])["״“”]([^"״“”]{25,}?)["״“”](?![\wא-ת])""")
KINDS = {"footnote": "הערה", "parentheses": "סוגריים", "mark": "סימון"}

Place = namedtuple("Place", "number para kind fn written sentence")


# ----------------------------------------------------------------------------
# scan
# ----------------------------------------------------------------------------
def anchor(text, start, spans):
    """Where the sentence of a mark at `start` ends: before the mark and before any parentheses next to it."""
    at = len(text[:start].rstrip())
    for s, e in reversed(spans):
        if e == at:
            at = len(text[:s].rstrip())
    return at


def places_in(text, notes):
    """[(position, kind, footnote id, written, position of its sentence, end)] of one paragraph.

    notes: {id: (position, text)}; `end` is where the marked text ends."""
    inside = parentheses(text)
    closing = source_parentheses(text)
    spans = [(s, e) for s, e in inside if (s, e) in closing
             or (SOURCE_HINT_RE.search(text[s:e]) and not PROSE_RE.match(text, s))]
    marks = [m.span() for m in MARK_RE.finditer(text)]
    found = [(s, "mark", s, e) for s, e in marks if not any(a <= s and e <= b and (a, b) != (s, e) for a, b in spans)]
    found += [(s, "parentheses", s, e) for s, e in spans if (s, e) not in marks]
    out = [(at, kind, None, text[s:e], anchor(text, s, inside), e) for at, kind, s, e in found]
    out += [(pos, "footnote", fid, written, anchor(text, pos, inside), pos) for fid, (pos, written) in notes.items()]
    return sorted(out, key=lambda x: x[0])


def scan(parts):
    """([Place], [(paragraph, quotation with no mark in its sentence)])."""
    doc = etree.fromstring(parts["word/document.xml"])
    written = footnote_texts(parts)
    places, quotes = [], []
    for i, p in enumerate(body_paragraphs(doc)):
        text = ParaEditor(p).text
        here = places_in(text, {fid: (pos, written.get(fid, "")) for fid, (pos, _) in fn_ref_positions(p).items()})
        written_marks = [(start, end) for start, *_, end in here if end > start]
        for _, kind, fid, words, at, _ in here:
            sentence = sentence_around(text, max(0, at - 1), at, written_marks)
            places.append(Place(len(places) + 1, i, kind, fid, words, sentence))
        marked = {sentence_span(text, max(0, at - 1), at) for *_, at, _ in here}
        quotes += [(i, m.group(0)) for m in QUOTE_RE.finditer(text) if sentence_span(text, *m.span()) not in marked]
    return places, quotes


# ----------------------------------------------------------------------------
# the decisions
# ----------------------------------------------------------------------------
def check_review(review, places, texts):
    """Every scanned place has exactly one decision, and everything named exists."""
    sources = review.get("sources", {})
    decided = {}
    for item in review.get("places", []):
        n = item.get("n")
        if not isinstance(n, int) or not 1 <= n <= len(places):
            raise ValueError("place %r: the scan has numbers 1 to %d" % (n, len(places)))
        if n in decided:
            raise ValueError("place %d appears twice" % n)
        if item.get("keep") and (item.get("src") or item.get("ask")) or not (item.get("keep") or item.get("src") or item.get("ask")):
            raise ValueError('place %d: give "src" (and "ask" if you are not sure), or "ask", or "keep"' % n)
        unknown = [k for k in item.get("src", []) if k not in sources]
        if unknown:
            raise ValueError('place %d: %s is not in "sources"' % (n, ", ".join(unknown)))
        decided[n] = item
    forgotten = [p for p in places if p.number not in decided]
    if forgotten:
        raise ValueError("no decision for: " + "; ".join("%d %s" % (p.number, p.written[:60]) for p in forgotten))
    for item in review.get("unmarked", []):
        para = item.get("para")
        if not isinstance(para, int) or not 0 <= para < len(texts) or not item.get("text") or item["text"] not in texts[para]:
            raise ValueError("unmarked: %r is not in paragraph %r; copy it exactly" % (item.get("text"), para))
    return decided


def write_review(path, paper, places, decided, review):
    sources = review.get("sources", {})
    unmarked = review.get("unmarked", [])
    writing = [p for p in places if decided[p.number].get("src")]
    asking = [p for p in places if decided[p.number].get("ask")]
    waiting = [p for p in asking if p not in writing]
    keeping = [p for p in places if decided[p.number].get("keep")]
    used = {k: [p.number for p in writing if k in decided[p.number]["src"]] for k in sources}
    with_file = [k for k in sources if sources[k].get("file")]

    def shown(p):
        return "%s: %s" % (KINDS[p.kind], p.written or "(ריקה)")

    def names(p):
        return "; ".join(sources[k]["name"] for k in decided[p.number].get("src", []))

    r = Report(build_runs)
    r.paragraph("<b>לפני שמתחילים: %s</b>" % paper, size=32, after=120)
    r.paragraph("עוד לא נכתבה אף הערה, והעבודה לא השתנתה. בדקו שאלה כל המקומות שצריכים הערה ושאלה המקורות, "
                "וענו בשיחה לפי המספרים. אחרי האישור ייכתבו ההערות.", after=160)
    r.table(["מה", "כמה"], [["מקומות שסימנתם", str(len(places))], ["מתוכם: ייכתבו כהערות", str(len(writing))],
                             ["מתוכם: מחכים לתשובה שלכם", str(len(waiting))], ["מתוכם: יישארו בטקסט", str(len(keeping))],
                             ["משפטים בלי סימון, שאולי צריכים מקור", str(len(unmarked))],
                             ["מקורות שונים", str(len(sources))], ["מתוכם: הקובץ צורף", str(len(with_file))]], (3, 1), "E9ECEF")
    if asking:
        r.paragraph("<b>שאלות אליכם</b>", size=28, keep_next=True)
        r.table(["מס'", "המשפט", "מה סימנתם", "השאלה"],
                [[str(p.number), p.sentence, shown(p), decided[p.number]["ask"]] for p in asking], (1, 5, 4, 5), "F8D7DA")
    if unmarked:
        r.paragraph("<b>לא סימנתם, ואולי צריך מקור</b>", size=28, keep_next=True)
        r.table(["מס'", "המשפט", "למה אולי צריך"],
                [[str(n), u["text"], u.get("why", "")] for n, u in enumerate(unmarked, len(places) + 1)], (1, 8, 6), "FFF3CD")
    if sources:
        r.paragraph("<b>המקורות</b>", size=28, keep_next=True)
        r.paragraph("מקור שהקובץ שלו צורף אפשר להשלים ולבדוק ממנו. שאר הפרטים יחופשו ברשת, ומה שלא יימצא ייצבע בצהוב.", keep_next=True)
        r.table(["המקור", "במקומות", "הקובץ", "מה חסר"],
                [[s["name"], ", ".join(map(str, used[k])) or "–", s.get("file") or "לא צורף", s.get("missing") or "–"]
                 for k, s in sources.items()], (6, 2, 3, 3), "E9ECEF")
    if writing:
        r.paragraph("<b>ההערות שייכתבו</b>", size=28, keep_next=True)
        r.table(["מס'", "המשפט", "מה סימנתם", "המקור", "מה יושלם"],
                [[str(p.number), p.sentence, shown(p), names(p), decided[p.number].get("todo") or "–"] for p in writing],
                (1, 5, 4, 4, 3), "D4EDDA")
    if keeping:
        r.paragraph("<b>יישאר בטקסט כמו שהוא</b>", size=28, keep_next=True)
        r.table(["מס'", "מה כתוב", "למה"], [[str(p.number), p.written, decided[p.number]["keep"]] for p in keeping], (1, 6, 5), "E2E3E5")
    r.save(path)
    return ("REVIEW: %d places = %d to write + %d waiting for an answer + %d to keep; %d questions; %d sources, %d with a file; "
            "%d sentences with no mark%s"
            % (len(places), len(writing), len(waiting), len(keeping), len(asking), len(sources), len(with_file), len(unmarked),
               " %s" % list(range(len(places) + 1, len(places) + len(unmarked) + 1)) if unmarked else ""))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    one = sub.add_parser("scan", help="list every place the author marked")
    two = sub.add_parser("report", help="write the Word file the author approves")
    for sp in (one, two):
        sp.add_argument("docx")
    two.add_argument("--review", required=True)
    two.add_argument("--out", required=True)
    args = ap.parse_args()
    parts = load_docx(args.docx)
    places, quotes = scan(parts)
    if args.cmd == "scan":
        for p in places:
            print("%d | P%d | %s%s | %s\n      %s" % (p.number, p.para, p.kind, " %d" % p.fn if p.fn else "", p.written, p.sentence))
        for para, words in quotes:
            print("QUOTATION WITH NO MARK | P%d | %s" % (para, words))
        print("SCAN: %d places, %d quotations with no mark" % (len(places), len(quotes)))
        return
    if os.path.realpath(args.out) == os.path.realpath(args.docx):
        raise ValueError("--out must differ from the paper itself")
    with open(args.review, encoding="utf-8-sig") as fh:
        review = json.load(fh)
    texts = [ParaEditor(p).text for p in body_paragraphs(etree.fromstring(parts["word/document.xml"]))]
    decided = check_review(review, places, texts)
    paper = os.path.splitext(os.path.basename(args.docx))[0]
    print("%s -> %s" % (write_review(args.out, paper, places, decided, review), args.out))


if __name__ == "__main__":
    run_cli(main)
