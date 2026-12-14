#!/usr/bin/env python3
"""
docx_cite.py — inject legal footnotes into a .docx according to a citation plan.

Usage:
  python3 docx_cite.py dump   IN.docx [--out OUT.txt] [--json OUT.json]
  python3 docx_cite.py check  IN.docx --sources S.json --sites T.json
  python3 docx_cite.py apply  IN.docx --sources S.json --sites T.json --out OUT.docx
                              [--font NAME --size 10 --strict]

Needs Python 3.8+ and nothing else. The engine never edits IN.docx; it writes a new file.

Plan model (see SKILL.md for the full spec):
  sources.json : { key: {lang, full, short, ibid?, name?} }   templates with {page}/{para}/{section}/{raw}/{n}
                 and optional blocks [[ ... ]] that are dropped when a placeholder inside is missing.
  sites.json   : { "sites": [ {id, para, remove | after, place, parts:[str | {src, page|para|section|raw, force?}]} ],
                   "not_done": [ {fn | para + text, why, need} ] }
  Both may say what each detail rests on ("basis", "evidence"); certainty.py turns that into a report.

Footnote text markup: <b>..</b> bold, <i>..</i> italic, <sc>..</sc> small caps, <u>..</u> underline,
<hl>..</hl> yellow highlight (for [לאמת] flags), <L>..</L> / <R>..</R> force direction. "\n" starts a new paragraph.
"""
import argparse
import copy
import os
import json
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # "python -I" hides the folder of the script
import certainty  # noqa: E402
import minixml as etree  # noqa: E402
from docx_fonts import body_font  # noqa: E402
from docx_package import (CT_NS, OFFICE_REL as R_NS, PKG_REL_NS, W, W_NS, DocxError, auto_marks,  # noqa: E402
                          comments_by_paragraph, is_auto_mark, is_numbered_note, load_docx, save_docx, w,
                          warnings_for)
from sentences import LATIN_RE, TRAILING_CLOSERS, is_terminator, sentence_around  # noqa: E402

FOOTNOTES_REL_TYPE = R_NS + "/footnotes"
FOOTNOTES_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"

LRM, RLM = "\u200e", "\u200f"
HEBREW_RE = re.compile(r"[\u0590-\u05FF]")
DIGIT_RE = re.compile(r"[0-9]")
CLOSING_PUNCT = ".,;:)]}»\"'?!"
OPENERS = {"(": ")", "[": "]", "{": "}"}
CLOSERS = {v: k for k, v in OPENERS.items()}


# ----------------------------------------------------------------------------
# docx helpers
# ----------------------------------------------------------------------------
def body_paragraphs(doc_root):
    """All w:p elements in document order (body, tables, text boxes), same enumeration as `dump`."""
    return list(doc_root.iter(w("p")))


def run_atoms(run):
    """Return list of (element, text) atoms for a run, in order. Text atoms are w:t; tab/br are 1-char."""
    atoms = []
    for child in run:
        tag = etree.QName(child).localname
        if tag == "t":
            atoms.append((child, child.text or ""))
        elif tag == "tab":
            atoms.append((child, "\t"))
        elif tag in ("br", "cr"):
            atoms.append((child, "\n"))
        elif tag == "footnoteReference":
            atoms.append((child, ""))
        elif tag == "noBreakHyphen":
            atoms.append((child, "\u2011"))
        elif tag == "softHyphen":
            atoms.append((child, "\u00AD"))
    return atoms


def para_runs(p):
    """Runs that carry visible text, in document order, skipping deleted (w:del) content."""
    runs = []
    for r in p.iter(w("r")):
        anc = r.getparent()
        skip = False
        while anc is not None and anc is not p:
            if etree.QName(anc).localname in ("del", "rPr", "pPr", "p"):
                skip = True
                break
            anc = anc.getparent()
        if not skip:
            runs.append(r)
    return runs


def para_text(p, fn_marker=True):
    out = []
    for r in para_runs(p):
        for el, t in run_atoms(r):
            if etree.QName(el).localname == "footnoteReference" and fn_marker:
                out.append("[^%s]" % (el.get(w("id")) if is_auto_mark(el) else "*"))
            else:
                out.append(t)
    return "".join(out)


def fn_ref_positions(p):
    """{footnote id: (char index in the paragraph text, reference element)} for existing footnote marks."""
    out, pos = {}, 0
    for r in para_runs(p):
        for el, t in run_atoms(r):
            if etree.QName(el).localname == "footnoteReference" and is_auto_mark(el):
                out[int(el.get(w("id")))] = (pos, el)
            else:
                pos += len(t)
    return out


def para_style(p):
    ppr = p.find(w("pPr"))
    if ppr is not None:
        ps = ppr.find(w("pStyle"))
        if ps is not None:
            return ps.get(w("val")) or ""
    return ""


# ----------------------------------------------------------------------------
# dump
# ----------------------------------------------------------------------------
def cmd_dump(args):
    parts = load_docx(args.docx)
    doc = etree.fromstring(parts["word/document.xml"])
    paras = body_paragraphs(doc)
    rows, lines = [], ["WARNING: " + m for m in warnings_for(parts)]
    for i, p in enumerate(paras):
        t = para_text(p)
        if t.strip():
            rows.append({"para": i, "style": para_style(p), "text": t})
            lines.append("[P%d|%s] %s" % (i, para_style(p), t))
    if "word/footnotes.xml" in parts:
        lines.append("%s FOOTNOTES %s" % ("=" * 20, "=" * 20))
        notes = [f for f in etree.fromstring(parts["word/footnotes.xml"]).findall(w("footnote")) if is_numbered_note(f)]
        for f in sorted(notes, key=lambda f: int(f.get(w("id")))):
            t = " ".join(para_text(p, False) for p in f.findall(".//" + w("p")))
            lines.append("[^%s] %s" % (f.get(w("id")), t.strip()))
    comments = comments_by_paragraph(parts, paras, para_text)
    if comments:
        lines.append("%s MARGIN COMMENTS %s" % ("=" * 20, "=" * 20))
        lines += ["[%s] %s: %s" % ("P%d" % pi if pi is not None else "?", who, t) for pi, who, t in comments]
    if args.out:
        with open(args.out, "w", encoding="utf-8") as fh:
            fh.write("\n".join(lines) + "\n")
        print("wrote %s: %d paragraphs with text" % (args.out, len(rows)))
    else:
        print("\n".join(lines))
    if args.json:
        with open(args.json, "w", encoding="utf-8") as fh:
            json.dump(rows, fh, ensure_ascii=False, indent=1)


# ----------------------------------------------------------------------------
# markup -> styled chars -> bidi-aware runs
# ----------------------------------------------------------------------------
TAG_RE = re.compile(r"</?(b|i|sc|u|hl|L|R)>")


def parse_markup(text):
    """Return list of (char, frozenset(styles), forced_dir). Tags may not straddle a {n} field."""
    out = []
    stack = []
    pos = 0
    for m in TAG_RE.finditer(text):
        for ch in text[pos:m.start()]:
            out.append((ch, frozenset(s for s in stack if s not in ("L", "R")), _forced(stack)))
        tag = m.group(0)
        name = m.group(1)
        if tag.startswith("</"):
            if stack and stack[-1] == name:
                stack.pop()
            elif name in stack:
                stack.remove(name)
            else:
                raise ValueError("unbalanced closing tag %s in: %s" % (tag, text))
        else:
            stack.append(name)
        pos = m.end()
    for ch in text[pos:]:
        out.append((ch, frozenset(s for s in stack if s not in ("L", "R")), _forced(stack)))
    if stack:
        raise ValueError("unclosed tags %s in: %s" % (stack, text))
    return out


def _forced(stack):
    for s in reversed(stack):
        if s in ("L", "R"):
            return s
    return None


def _is_strong(ch):
    return bool(HEBREW_RE.match(ch) or LATIN_RE.match(ch) or DIGIT_RE.match(ch))


def resolve_directions(chars, para_dir):
    """chars: list of (ch, styles, forced). Returns list of 'L'/'R' per char."""
    n = len(chars)
    strong = [None] * n
    for idx, (ch, _, forced) in enumerate(chars):
        if forced:
            strong[idx] = forced
        elif HEBREW_RE.match(ch):
            strong[idx] = "R"
        elif LATIN_RE.match(ch):
            strong[idx] = "L"
    # digits: strong L when the preceding strong is L (keeps "995, 1000 (2014)" together)
    last = None
    for idx, (ch, _, forced) in enumerate(chars):
        if strong[idx] is not None:
            last = strong[idx]
        elif DIGIT_RE.match(ch) and last == "L":
            strong[idx] = "L"
    def resolve_neutrals(strong_now):
        res = list(strong_now)
        idx = 0
        while idx < n:
            if res[idx] is not None:
                idx += 1
                continue
            j = idx
            while j < n and res[j] is None:
                j += 1
            prev = res[idx - 1] if idx > 0 else None
            nxt = res[j] if j < n else None
            if prev is None and nxt is None:
                d = para_dir
            elif prev is None:
                d = nxt
            elif nxt is None:
                d = para_dir  # rule 35.3: closing punctuation after a foreign citation sits at the paragraph's end
            elif prev == nxt:
                d = prev
            else:
                d = para_dir
            for k in range(idx, j):
                res[k] = d
            idx = j
        return res

    def pair_brackets(res):
        """{index of a closer: direction of its opener} for properly nested (), [], {}."""
        fixed, stack = {}, []
        for idx, (ch, _, forced) in enumerate(chars):
            if forced:
                continue
            if ch in OPENERS:
                stack.append((ch, idx))
            elif ch in CLOSERS:
                if stack and stack[-1][0] == CLOSERS[ch]:
                    _, oidx = stack.pop()
                    fixed[idx] = res[oidx]
        return fixed

    res = resolve_neutrals(strong)
    # A closer belongs with its opener. Treat it as strong and resolve the neutrals again, so that
    # punctuation just inside it ("(Sing.)", "Trib.)") stays with the bracket's content instead of
    # following the Hebrew text that comes after the bracket.
    fixed = pair_brackets(res)
    if fixed:
        strong2 = list(strong)
        for idx, d in fixed.items():
            strong2[idx] = d
        res = resolve_neutrals(strong2)
        for idx, d in pair_brackets(res).items():
            res[idx] = d
    return res


def _rpr(font, size_half_pts, styles=frozenset(), rtl=False):
    rpr = etree.Element(w("rPr"))
    rf = etree.SubElement(rpr, w("rFonts"))
    rf.set(w("ascii"), font); rf.set(w("hAnsi"), font); rf.set(w("cs"), font)
    if "b" in styles:
        etree.SubElement(rpr, w("b")); etree.SubElement(rpr, w("bCs"))
    if "i" in styles:
        etree.SubElement(rpr, w("i")); etree.SubElement(rpr, w("iCs"))
    if "sc" in styles:
        etree.SubElement(rpr, w("smallCaps"))
    etree.SubElement(rpr, w("sz")).set(w("val"), str(size_half_pts))
    etree.SubElement(rpr, w("szCs")).set(w("val"), str(size_half_pts))
    if "hl" in styles:
        etree.SubElement(rpr, w("highlight")).set(w("val"), "yellow")
    if "u" in styles:
        etree.SubElement(rpr, w("u")).set(w("val"), "single")
    if rtl:
        etree.SubElement(rpr, w("rtl"))
    return rpr


def field_runs(number, font, size_half_pts, rtl):
    """Complex field { NOTEREF _RefFN<number> \\h } with cached result <number>."""
    out = []

    def run():
        r = etree.Element(w("r"))
        r.append(_rpr(font, size_half_pts, rtl=rtl))
        return r

    r = run(); etree.SubElement(r, w("fldChar")).set(w("fldCharType"), "begin"); out.append(r)
    r = run(); it = etree.SubElement(r, w("instrText")); it.text = " NOTEREF _RefFN%d \\h " % number
    it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve"); out.append(r)
    r = run(); etree.SubElement(r, w("fldChar")).set(w("fldCharType"), "separate"); out.append(r)
    r = run(); t = etree.SubElement(r, w("t")); t.text = str(number); out.append(r)
    r = run(); etree.SubElement(r, w("fldChar")).set(w("fldCharType"), "end"); out.append(r)
    return out


def build_runs(text, para_dir, font, size_half_pts):
    """Yield w:r elements for markup text, split by style + direction. Field sentinels become NOTEREF fields."""
    pieces = FIELD_RE.split(text)  # [text, num, text, num, text...]
    runs = []
    for i, piece in enumerate(pieces):
        if i % 2 == 1:
            runs.extend(field_runs(int(piece), font, size_half_pts, rtl=(para_dir == "R")))
        elif piece:
            runs.extend(_build_text_runs(piece, para_dir, font, size_half_pts))
    return runs


def _build_text_runs(text, para_dir, font, size_half_pts):
    chars = parse_markup(text)
    dirs = resolve_directions(chars, para_dir)
    groups = []
    for (ch, styles, _), d in zip(chars, dirs):
        if groups and groups[-1][0] == styles and groups[-1][1] == d:
            groups[-1][2].append(ch)
        else:
            groups.append((styles, d, [ch]))
    runs = []
    for styles, d, chs in groups:
        mark = LRM if d == "L" else RLM
        if not _is_strong(chs[0]):
            chs = [mark] + chs
        if not _is_strong(chs[-1]):
            chs = chs + [mark]
        r = etree.Element(w("r"))
        r.append(_rpr(font, size_half_pts, styles, rtl=(d == "R")))
        t = etree.SubElement(r, w("t"))
        t.text = "".join(chs)
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        runs.append(r)
    return runs


LTR_MAX_HEBREW_SHARE = 0.2
# "rtl" = rule 35.3 (every footnote is a right-to-left paragraph, a foreign citation is a left-to-right island);
# "ltr" = a footnote that is foreign throughout is set left-to-right
FOREIGN_NOTES = {"ltr": False}
FIRST_LETTER_RE = re.compile(r"[\u0590-\u05FFA-Za-z\u00C0-\u024F]")


def footnote_dir(markup, override=None):
    """Direction of a footnote paragraph: 'L' or 'R'.

    By default every footnote is right-to-left (rule 35.3). With "foreign_notes": "ltr", a footnote that
    opens with a foreign citation and is foreign throughout (Hebrew only in a short "(להלן: …)" or a
    connective) is set left-to-right, so that it starts at the left margin. A footnote that opens in Hebrew,
    or carries Hebrew prose, is right-to-left either way. A site may force one with "dir": "ltr" | "rtl".
    """
    if override:
        o = str(override).lower()
        if o in ("ltr", "l"):
            return "L"
        if o in ("rtl", "r"):
            return "R"
        raise ValueError("dir must be 'ltr' or 'rtl', not %r" % (override,))
    if not FOREIGN_NOTES["ltr"]:
        return "R"
    plain = TAG_RE.sub("", FIELD_RE.sub("0", markup))
    heb = len(HEBREW_RE.findall(plain))
    if not heb:
        return "L"
    lat = len(LATIN_RE.findall(plain))
    m = FIRST_LETTER_RE.search(plain)
    if m and LATIN_RE.match(m.group(0)) and heb <= LTR_MAX_HEBREW_SHARE * (heb + lat):
        return "L"
    return "R"


def opens_in_latin(markup):
    m = FIRST_LETTER_RE.search(TAG_RE.sub("", FIELD_RE.sub("0", markup)))
    return bool(m and LATIN_RE.match(m.group(0)))


def footnote_element(fid, paragraphs_markup, font, size_half_pts, direction=None):
    fn = etree.Element(w("footnote"))
    fn.set(w("id"), str(fid))
    for pi, ptext in enumerate(paragraphs_markup):
        para_dir = footnote_dir(ptext, direction)
        p = etree.SubElement(fn, w("p"))
        ppr = etree.SubElement(p, w("pPr"))
        etree.SubElement(ppr, w("pStyle")).set(w("val"), STYLE_IDS["FootnoteText"])
        if para_dir == "R":
            etree.SubElement(ppr, w("bidi"))
            etree.SubElement(ppr, w("jc")).set(w("val"), "both")
        else:
            etree.SubElement(ppr, w("bidi")).set(w("val"), "0")
            etree.SubElement(ppr, w("jc")).set(w("val"), "left")
        if pi == 0:
            r = etree.SubElement(p, w("r"))
            rpr = etree.SubElement(r, w("rPr"))
            etree.SubElement(rpr, w("rStyle")).set(w("val"), STYLE_IDS["FootnoteReference"])
            rf = etree.SubElement(rpr, w("rFonts"))
            rf.set(w("ascii"), font); rf.set(w("hAnsi"), font); rf.set(w("cs"), font)
            etree.SubElement(r, w("footnoteRef"))
            sp = etree.SubElement(p, w("r"))
            sprpr = etree.SubElement(sp, w("rPr"))
            rf2 = etree.SubElement(sprpr, w("rFonts"))
            rf2.set(w("ascii"), font); rf2.set(w("hAnsi"), font); rf2.set(w("cs"), font)
            if para_dir == "R":
                etree.SubElement(sprpr, w("rtl"))
            t = etree.SubElement(sp, w("t"))
            t.text = " "
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        for r in build_runs(ptext, para_dir, font, size_half_pts):
            p.append(r)
    return fn


# ----------------------------------------------------------------------------
# citation templates
# ----------------------------------------------------------------------------
OPT_BLOCK_RE = re.compile(r"\[\[(.*?)\]\]", re.S)
# {¶} in a template: the ¶ / ¶¶ glyph ("para_style": "symbol") or "para." / "paras." ("word")
PARA_STYLE = {"word": False}
PLACEHOLDER_RE = re.compile(r"\{(page|para|section|raw|n)\}")


def render_template(tpl, values, src_key):
    """Expand optional blocks and placeholders. Raises if a provided pin has no slot in the template."""
    used = set()
    if "{¶}" in tpl:
        para = str(values.get("para") or "")
        several = bool(re.search(r"[–,\-]", para))
        if PARA_STYLE["word"]:
            tpl = tpl.replace("{¶}", "paras." if several else "para.")
        else:
            tpl = tpl.replace("{¶}", "¶¶" if several else "¶")

    def block(m):
        inner = m.group(1)
        names = PLACEHOLDER_RE.findall(inner)
        if all(values.get(nm) not in (None, "") for nm in names):
            used.update(names)
            return PLACEHOLDER_RE.sub(lambda mm: str(values[mm.group(1)]), inner)
        return ""

    out = OPT_BLOCK_RE.sub(block, tpl)
    for nm in PLACEHOLDER_RE.findall(out):
        if values.get(nm) in (None, ""):
            raise ValueError("source %r: template needs {%s} but site gave none: %s" % (src_key, nm, tpl))
        used.add(nm)
    out = PLACEHOLDER_RE.sub(lambda mm: str(values[mm.group(1)]), out)
    for nm in ("page", "para", "section", "raw"):
        if values.get(nm) not in (None, "") and nm not in used:
            raise ValueError("source %r: site gives %s=%r but template has no slot for it: %s"
                             % (src_key, nm, values[nm], tpl))
    return out


DEFAULT_IBID = "שם[[, בעמ' {page}]][[, בפס' {para}]][[, בס' {section}]][[, {raw}]]"
SUPRA = 'לעיל ה"ש {n}'
FWD_RE = re.compile(r"\{fn:([A-Za-z0-9_\-]+)\}")
RANGE_RE = re.compile(r"(\d+)([–-])(\d+)")


def expand_ranges(pin):
    """Rule 1.10: a Hebrew repeat citation spells page ranges out (2364–72 -> 2364–2372)."""
    if not pin:
        return pin

    def fix(m):
        a, dash, b = m.groups()
        if len(b) < len(a):
            b = a[:len(a) - len(b)] + b
        return a + dash + b
    return RANGE_RE.sub(fix, str(pin))
FIELD_START, FIELD_END = "\u0001", "\u0002"
FIELD_RE = re.compile(FIELD_START + r"(\d+)" + FIELD_END)
USE_FIELDS = {"on": True}


def display_text(markup):
    """Markup with field sentinels replaced by their cached numbers (for reports)."""
    return FIELD_RE.sub(lambda m: m.group(1), markup)


def resolve_cites(sites_in_order, sources, strict):
    """
    sites_in_order: list of site dicts already sorted in document order; each gets .number (1-based).
    Mutates each site: site['rendered'] = list of paragraph markup strings.
    Returns list of warnings.
    """
    warnings = []
    first_number = {}
    last_pins = {}
    prev_cites = None  # list of src keys cited in the previous footnote
    # where each source is first cited: lets text point forward, "להלן ה"ש {fn:key}" (rule 37.7)
    where_first = {}
    for site in sites_in_order:
        for part in site.get("parts", []):
            if isinstance(part, dict):
                where_first.setdefault(part["src"], site["number"])

    def forward(m, site):
        key = m.group(1)
        if key not in where_first:
            raise KeyError("site %s: {fn:%s} refers to a source that is never cited" % (site.get("id"), key))
        num = str(where_first[key])
        return FIELD_START + num + FIELD_END if USE_FIELDS["on"] else num

    for site in sites_in_order:
        n = site["number"]
        parts = site.get("parts", [])
        rendered = []
        cites_here = []
        for part in parts:
            if isinstance(part, str):
                part = FWD_RE.sub(lambda m: forward(m, site), part)
                # avoid ".." when a citation already ends with a period (e.g. "cmt." + ".")
                if part.startswith(".") and rendered and TAG_RE.sub("", rendered[-1]).rstrip().endswith("."):
                    part = part[1:]
                rendered.append(part)
                continue
            src_key = part["src"]
            if src_key not in sources:
                raise KeyError("site %s: unknown source key %r" % (site.get("id"), src_key))
            src = sources[src_key]
            values = {k: part.get(k) for k in ("page", "para", "section", "raw")}
            force = part.get("force")
            is_first = src_key not in first_number
            prev_last_same = (not cites_here and bool(prev_cites) and prev_cites[-1] == src_key)
            same_fn_again = bool(cites_here) and cites_here[-1] == src_key
            if force == "full" or (force is None and is_first):
                mode = "full"
            elif force == "ibid" or (force is None and (prev_last_same or same_fn_again)
                                     and src.get("ibid", DEFAULT_IBID) is not None):
                mode = "ibid"
            elif force is None and src_key in cites_here and SUPRA in src.get("short", ""):
                mode = "named"  # rule 37.7(2): cited earlier in this footnote, another source in between
            else:
                mode = "short"
            if mode != "full":
                values["page"] = expand_ranges(values.get("page"))
            if mode == "full":
                tpl = src["full"]
                if not is_first:
                    warnings.append("site %s: forced full citation of %r although already cited in fn %d"
                                    % (site.get("id"), src_key, first_number[src_key]))
                else:
                    first_number[src_key] = n
            elif mode == "ibid":
                tpl = src.get("ibid", DEFAULT_IBID) or DEFAULT_IBID
                pins_now = {k: values.get(k) for k in ("page", "para", "section", "raw")}
                if pins_now == last_pins.get(src_key) and any(pins_now.values()):
                    values = {k: None for k in pins_now}  # same pinpoint as before -> bare "שם" (rule 37.8)
            elif mode == "named":
                tpl = src["short"].replace(SUPRA, "שם")  # "עניין אטינגר, שם, בעמ' 515–516"
            else:
                if is_first:
                    raise ValueError("site %s: short form of %r requested before any full citation"
                                     % (site.get("id"), src_key))
                tpl = src["short"]
                values["n"] = first_number[src_key]
            if "{n}" in tpl and values.get("n") is None:
                values["n"] = first_number.get(src_key, n)
            if values.get("n") is not None and USE_FIELDS["on"]:
                values["n"] = FIELD_START + str(values["n"]) + FIELD_END
            text = render_template(tpl, values, src_key)
            if part.get("prefix"):
                text = part["prefix"] + text
            if part.get("suffix"):
                text = text + part["suffix"]
            rendered.append(text)
            cites_here.append(src_key)
            last_pins[src_key] = {k: part.get(k) for k in ("page", "para", "section", "raw")}
            part["_mode"] = mode
        joined = "".join(rendered)
        if strict and not joined.strip():
            raise ValueError("site %s renders to empty footnote" % site.get("id"))
        site["rendered"] = joined.split("\n")
        prev_cites = cites_here if cites_here else ([] if joined.strip() else prev_cites)
    return warnings


# ----------------------------------------------------------------------------
# locating & editing paragraphs
# ----------------------------------------------------------------------------
class ParaEditor:
    def __init__(self, p):
        self.p = p
        self.refresh()

    def refresh(self):
        self.runs = para_runs(self.p)
        self.map = []  # (run, atom_el, atom_index_in_run, char_index_in_atom) per char
        text = []
        for r in self.runs:
            for ai, (el, t) in enumerate(run_atoms(r)):
                for ci, ch in enumerate(t):
                    self.map.append((r, el, ai, ci))
                    text.append(ch)
        self.text = "".join(text)

    def find(self, needle, occurrence=1):
        idx = -1
        start = 0
        for _ in range(occurrence):
            idx = self.text.find(needle, start)
            if idx < 0:
                return -1
            start = idx + 1
        return idx

    def count(self, needle):
        return self.text.count(needle)

    def delete(self, start, end):
        """Delete chars [start, end). Operates per atom."""
        if start >= end:
            return
        # group by atom element
        by_atom = {}
        for pos in range(start, end):
            r, el, ai, ci = self.map[pos]
            by_atom.setdefault(id(el), [el, set()])[1].add(ci)
        for _, (el, cis) in by_atom.items():
            tag = etree.QName(el).localname
            if tag == "t":
                t = el.text or ""
                el.text = "".join(ch for i, ch in enumerate(t) if i not in cis)
                el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            else:
                el.getparent().remove(el)
        # a run emptied by the deletion (e.g. a highlighted marker glyph) leaves no trace
        for r in {self.map[pos][0] for pos in range(start, end)}:
            kids = [c for c in r if etree.QName(c).localname != "rPr"]
            if kids and all(etree.QName(c).localname == "t" and not (c.text or "") for c in kids) \
                    and r.getparent() is not None:
                r.getparent().remove(r)
        self.refresh()

    def insert_run_at(self, pos, new_run):
        """Insert new_run so that it appears exactly before char index pos (pos may equal len(text))."""
        if pos >= len(self.text):
            if not self.runs:
                self.p.append(new_run)
            else:
                # after the last run that carries text, i.e. before marks already placed at the end
                last = self.map[-1][0] if self.map else self.runs[-1]
                while last.getparent() is not self.p:
                    last = last.getparent()
                last.addnext(new_run)
            self.refresh()
            return
        r, el, ai, ci = self.map[pos]
        if ci == 0 and ai == 0:
            anchor = r
            while anchor.getparent() is not self.p and anchor.getprevious() is None:
                anchor = anchor.getparent()
            prev = anchor.getprevious()
            while prev is not None and (
                    etree.QName(prev).localname in ("bookmarkStart", "bookmarkEnd")
                    or (etree.QName(prev).localname == "r" and prev.find(w("footnoteReference")) is not None)):
                anchor = prev
                prev = anchor.getprevious()
            anchor.addprevious(new_run)
        else:
            # split run r before (ai, ci)
            atoms = run_atoms(r)
            tail = copy.deepcopy(r)
            for child in list(tail):
                if etree.QName(child).localname != "rPr":
                    tail.remove(child)
            # move atoms after the split point into tail; split the text atom at ci
            for j, (el2, t2) in enumerate(atoms):
                if j < ai:
                    continue
                if j == ai:
                    if etree.QName(el2).localname == "t":
                        head_text, tail_text = t2[:ci], t2[ci:]
                        el2.text = head_text
                        el2.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                        nt = etree.SubElement(tail, w("t"))
                        nt.text = tail_text
                        nt.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    else:
                        if ci == 0:
                            r.remove(el2)
                            tail.append(el2)
                        # ci>0 for a 1-char atom cannot happen
                else:
                    r.remove(el2)
                    tail.append(el2)
            split_el = atoms[ai][0]
            for sib in list(split_el.itersiblings()):
                if etree.QName(sib).localname != "rPr":
                    r.remove(sib)
                    tail.append(sib)
            r.addnext(tail)
            tail.addprevious(new_run)
        self.refresh()


def wrap_bookmark(ref_run, number, bm_id):
    bs = etree.Element(w("bookmarkStart")); bs.set(w("id"), str(bm_id)); bs.set(w("name"), "_RefFN%d" % number)
    be = etree.Element(w("bookmarkEnd")); be.set(w("id"), str(bm_id))
    ref_run.addprevious(bs)
    ref_run.addnext(be)


def space_after_marks(p):
    """The next sentence starts after a space: add one where a footnote mark is glued to the following word."""
    for ref in p.iter(w("footnoteReference")):
        run = ref.getparent()
        nxt = run.getnext()
        while nxt is not None and etree.QName(nxt).localname != "r":
            nxt = nxt.getnext()  # bookmarkEnd, commentRangeEnd, proofErr …
        if nxt is None or nxt.find(w("footnoteReference")) is not None:
            continue
        t = nxt.find(w("t"))
        if t is None or not t.text or nxt[0 if nxt.find(w("rPr")) is None else 1] is not t:
            continue
        if _is_strong(t.text[0]) or t.text[0] in "\"'״“(":
            t.text = " " + t.text
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def make_reference_run(fid, font):
    r = etree.Element(w("r"))
    rpr = etree.SubElement(r, w("rPr"))
    etree.SubElement(rpr, w("rStyle")).set(w("val"), STYLE_IDS["FootnoteReference"])
    rf = etree.SubElement(rpr, w("rFonts"))
    rf.set(w("ascii"), font); rf.set(w("hAnsi"), font); rf.set(w("cs"), font)
    etree.SubElement(rpr, w("rtl"))
    etree.SubElement(r, w("footnoteReference")).set(w("id"), str(fid))
    return r


def locate_site(editor, site):
    """Return (deletion_range or None, insertion_pos_in_original_text). Does not edit."""
    occ = site.get("occurrence", 1)
    if site.get("fn") is not None:
        refs = fn_ref_positions(editor.p)
        fid = int(site["fn"])
        if fid not in refs:
            raise ValueError("site %s: existing footnote %d is not in P%d" % (site.get("id"), fid, site["para"]))
        pos = refs[fid][0]
        # drafts flag each footnote with a highlighted marker glyph right before the mark; it goes too
        k = pos
        while k > 0 and editor.text[k - 1] in FN_MARKER_GLYPHS:
            k -= 1
        return ((k, pos) if k < pos else None), pos
    if site.get("remove"):
        needle = site["remove"]
        cnt = editor.count(needle)
        if cnt == 0:
            raise ValueError("site %s: remove-text not found in P%d:\n  %r\n  paragraph: %r"
                             % (site.get("id"), site["para"], needle, editor.text[:300]))
        if cnt > 1 and "occurrence" not in site:
            raise ValueError("site %s: remove-text occurs %d times in P%d; add 'occurrence'"
                             % (site.get("id"), cnt, site["para"]))
        s = editor.find(needle, occ)
        if s < 0 or occ < 1:
            raise ValueError("site %s: occurrence %s requested but %r occurs %d times in P%d"
                             % (site.get("id"), occ, needle, cnt, site["para"]))
        return (s, s + len(needle)), s
    if site.get("after"):
        needle = site["after"]
        cnt = editor.count(needle)
        if cnt == 0:
            raise ValueError("site %s: after-text not found in P%d:\n  %r\n  paragraph: %r"
                             % (site.get("id"), site["para"], needle, editor.text[:300]))
        if cnt > 1 and "occurrence" not in site:
            raise ValueError("site %s: after-text occurs %d times in P%d; add 'occurrence'"
                             % (site.get("id"), cnt, site["para"]))
        s = editor.find(needle, occ)
        if s < 0 or occ < 1:
            raise ValueError("site %s: occurrence %s requested but %r occurs %d times in P%d"
                             % (site.get("id"), occ, needle, cnt, site["para"]))
        return None, s + len(needle)
    if site.get("at_end"):
        return None, len(editor.text)
    raise ValueError("site %s: needs 'fn', 'remove', 'after' or 'at_end'" % site.get("id"))


FN_MARKER_GLYPHS = "\u25aa\u25a0\u25cf\u2022"  # ▪ ■ ● • used by drafts to flag a footnote mark


def removal_mask(n, ranges):
    mask = [False] * n
    for s_, e_ in ranges:
        for k in range(s_, e_):
            mask[k] = True
    return mask


def with_own_period(text, mask, rng):
    """"Sentence. (cite). Next": the citation stood as a sentence of its own, so its period goes with it."""
    if not rng or text[rng[1]:rng[1] + 1] != "." or text[rng[1] + 1:rng[1] + 2] == ".":
        return rng
    j = rng[0] - 1
    while j >= 0 and (mask[j] or text[j].isspace() or text[j] in TRAILING_CLOSERS):
        j -= 1
    return (rng[0], rng[1] + 1) if j >= 0 and is_terminator(text, mask, j, {j + 1}) else rng


def target_index(text, mask, anchor_start, start, mode, boundaries=()):
    """Index in ORIGINAL paragraph coordinates before which the footnote mark is inserted.

    here        : exactly at `start`
    after_punct : after closing punctuation that follows the citation (old inline behaviour)
    sentence    : after the punctuation that ends the sentence containing the citation (default)
    """
    n = len(text)
    if mode == "here":
        return start

    def skip_removed(i):
        while i < n:
            if mask[i]:
                i += 1
            elif text[i] == " " and i + 1 < n and mask[i + 1]:
                i += 1
            else:
                break
        return i

    if mode == "after_punct":
        i = skip_removed(start)
        while i < n and text[i] in CLOSING_PUNCT and not mask[i]:
            i = skip_removed(i + 1)
        return i
    if mode != "sentence":
        raise ValueError("unknown placement %r (use sentence | after_punct | here)" % mode)
    # the citation directly follows a finished sentence -> stay right after that sentence
    j = anchor_start - 1
    while j >= 0 and (mask[j] or text[j] == " " or text[j] in TRAILING_CLOSERS):
        j -= 1
    boundaries = set(boundaries) | {anchor_start, start}
    if j >= 0 and is_terminator(text, mask, j, boundaries):
        k = j + 1
        while k < n and text[k] in TRAILING_CLOSERS and not mask[k]:
            k += 1
        return k
    i = start
    while i < n:
        if is_terminator(text, mask, i, boundaries):
            k = i + 1
            while k < n and text[k] in TRAILING_CLOSERS and not mask[k]:
                k += 1
            return k
        i += 1
    return n


def merge_parts(members):
    """Join the parts of several sites that share one sentence into one footnote (rule 38.3: ';')."""
    out = []
    for k, site in enumerate(members):
        parts = copy.deepcopy(site.get("parts", []))
        if not parts:
            continue  # a site that only removes text (e.g. the author's "(להוסיף ה"ש)" note)
        if k > 0 and out:
            first_is_cite = bool(parts) and isinstance(parts[0], dict)
            last = out[-1]
            # two plain cites of the same source in one sentence: "בפס' 110" + "בפס' 111" -> "בפס' 110, 111"
            if (len(out) >= 2 and isinstance(out[-2], dict) and last == "." and len(parts) == 2 and first_is_cite
                    and parts[1] == "." and parts[0]["src"] == out[-2]["src"]):
                a_pins = {x: out[-2][x] for x in ("page", "para", "section", "raw") if out[-2].get(x)}
                b_pins = {x: parts[0][x] for x in ("page", "para", "section", "raw") if parts[0].get(x)}
                extra = set(out[-2]) | set(parts[0])
                if (len(a_pins) == 1 and a_pins.keys() == b_pins.keys() and "raw" not in a_pins
                        and not extra & {"prefix", "suffix", "force"}):
                    kind = next(iter(a_pins))
                    out[-2][kind] = "%s, %s" % (a_pins[kind], b_pins[kind])
                    continue
            if isinstance(last, str) and last.strip() == ".":
                out.pop()
                out.append("; " if first_is_cite else ". ")
            elif isinstance(last, dict):
                out.append("; ")
            else:
                out.append(" ")
        out.extend(parts)
    return out


def check_no_field_overlap(editor, site, s_, e_):
    for k in range(s_, e_):
        run = editor.map[k][0]
        if run.find(w("fldChar")) is not None or run.find(w("instrText")) is not None \
                or any(etree.QName(a).localname == "fldSimple" for a in run.iterancestors()):
            raise ValueError("site %s: remove-text overlaps a Word field in P%d; edit that field manually"
                             % (site.get("id"), site["para"]))


def delete_site_text(editor, site, rng):
    """Remove the inline parenthetical of one site (and the space before it when that leaves 'word .')."""
    s_, e_ = rng
    check_no_field_overlap(editor, site, s_, e_)
    if (not site.get("replace_with") and s_ > 0 and editor.text[s_ - 1] == " "
            and (e_ >= len(editor.text) or editor.text[e_] in " " + CLOSING_PUNCT)):
        s_ -= 1  # "word (cite)." -> "word."; a replacement keeps the space before it
    editor.delete(s_, e_)
    if site.get("replace_with"):
        rep = site["replace_with"]
        if not editor.map:
            raise ValueError("site %s: paragraph P%d is empty after removal; cannot apply replace_with"
                             % (site.get("id"), site["para"]))
        r = (editor.map[s_] if s_ < len(editor.text) else editor.map[-1])[0]
        nr = copy.deepcopy(r)
        for child in list(nr):
            if etree.QName(child).localname != "rPr":
                nr.remove(child)
        t = etree.SubElement(nr, w("t"))
        t.text = rep
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        editor.insert_run_at(s_, nr)


# ----------------------------------------------------------------------------
# package plumbing: footnotes part, rels, content types, styles, settings
# ----------------------------------------------------------------------------
def ensure_footnotes_part(parts):
    if "word/footnotes.xml" in parts:
        root = etree.fromstring(parts["word/footnotes.xml"])
        return root, True
    root = etree.Element(w("footnotes"), nsmap={"w": W_NS, "r": R_NS})
    for fid, kind in (("-1", "separator"), ("0", "continuationSeparator")):
        fn = etree.SubElement(root, w("footnote"))
        fn.set(w("type"), kind)
        fn.set(w("id"), fid)
        p = etree.SubElement(fn, w("p"))
        ppr = etree.SubElement(p, w("pPr"))
        sp = etree.SubElement(ppr, w("spacing"))
        sp.set(w("after"), "0"); sp.set(w("line"), "240"); sp.set(w("lineRule"), "auto")
        r = etree.SubElement(p, w("r"))
        etree.SubElement(r, w(kind))
    # rels
    rels = etree.fromstring(parts["word/_rels/document.xml.rels"])
    ids = [e.get("Id") for e in rels]
    k = 1
    while "rId%d" % k in ids:
        k += 1
    rel = etree.SubElement(rels, "{%s}Relationship" % PKG_REL_NS)
    rel.set("Id", "rId%d" % k)
    rel.set("Type", FOOTNOTES_REL_TYPE)
    rel.set("Target", "footnotes.xml")
    parts["word/_rels/document.xml.rels"] = etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True)
    # content types
    ct = etree.fromstring(parts["[Content_Types].xml"])
    if not any(e.get("PartName") == "/word/footnotes.xml" for e in ct):
        ov = etree.SubElement(ct, "{%s}Override" % CT_NS)
        ov.set("PartName", "/word/footnotes.xml")
        ov.set("ContentType", FOOTNOTES_CT)
    parts["[Content_Types].xml"] = etree.tostring(ct, xml_declaration=True, encoding="UTF-8", standalone=True)
    # settings: footnotePr with separator ids
    if "word/settings.xml" in parts:
        st = etree.fromstring(parts["word/settings.xml"])
        if st.find(w("footnotePr")) is None:
            fp = etree.Element(w("footnotePr"))
            etree.SubElement(fp, w("footnote")).set(w("id"), "-1")
            etree.SubElement(fp, w("footnote")).set(w("id"), "0")
            successors = {"endnotePr", "compat", "docVars", "rsids", "mathPr", "attachedSchema", "themeFontLang",
                          "clrSchemeMapping", "doNotIncludeSubdocsInStats", "doNotAutoCompressPictures",
                          "forceUpgrade", "captions", "readModeInkLockDown", "smartTagType", "schemaLibrary",
                          "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol", "listSeparator"}
            nxt = next((c for c in st if etree.QName(c).localname in successors), None)
            if nxt is not None:
                nxt.addprevious(fp)
            else:
                st.append(fp)
            parts["word/settings.xml"] = etree.tostring(st, xml_declaration=True, encoding="UTF-8", standalone=True)
    return root, False


STYLE_IDS = {"FootnoteText": "FootnoteText", "FootnoteReference": "FootnoteReference"}


def _style_lookup(st):
    """Map lower-cased style names to styleIds, plus default paragraph/character style ids."""
    by_name, defaults = {}, {"paragraph": "Normal", "character": "DefaultParagraphFont"}
    for s_ in st.findall(w("style")):
        nm = s_.find(w("name"))
        if nm is not None and nm.get(w("val")):
            by_name[nm.get(w("val")).lower()] = s_.get(w("styleId"))
        if s_.get(w("default")) == "1" and s_.get(w("type")) in defaults:
            defaults[s_.get(w("type"))] = s_.get(w("styleId"))
    return by_name, defaults


def ensure_styles(parts, font, size_half_pts):
    st = etree.fromstring(parts["word/styles.xml"])
    by_name, defaults = _style_lookup(st)
    ids = {s.get(w("styleId")) for s in st.findall(w("style"))}
    STYLE_IDS["FootnoteText"] = by_name.get("footnote text", "FootnoteText")
    STYLE_IDS["FootnoteReference"] = by_name.get("footnote reference", "FootnoteReference")
    changed = False
    if "footnote text" not in by_name and "FootnoteText" not in ids:
        s = etree.SubElement(st, w("style"))
        s.set(w("type"), "paragraph"); s.set(w("styleId"), "FootnoteText")
        etree.SubElement(s, w("name")).set(w("val"), "footnote text")
        etree.SubElement(s, w("basedOn")).set(w("val"), defaults["paragraph"])
        etree.SubElement(s, w("link")).set(w("val"), "FootnoteTextChar")
        etree.SubElement(s, w("uiPriority")).set(w("val"), "99")
        etree.SubElement(s, w("unhideWhenUsed"))
        ppr = etree.SubElement(s, w("pPr"))
        etree.SubElement(ppr, w("bidi"))
        sp = etree.SubElement(ppr, w("spacing")); sp.set(w("after"), "0"); sp.set(w("line"), "240"); sp.set(w("lineRule"), "auto")
        rpr = etree.SubElement(s, w("rPr"))
        rf = etree.SubElement(rpr, w("rFonts")); rf.set(w("ascii"), font); rf.set(w("hAnsi"), font); rf.set(w("cs"), font)
        etree.SubElement(rpr, w("sz")).set(w("val"), str(size_half_pts))
        etree.SubElement(rpr, w("szCs")).set(w("val"), str(size_half_pts))
        changed = True
    if "footnote text char" not in by_name and "FootnoteTextChar" not in ids:
        s = etree.SubElement(st, w("style"))
        s.set(w("type"), "character"); s.set(w("styleId"), "FootnoteTextChar"); s.set(w("customStyle"), "1")
        etree.SubElement(s, w("name")).set(w("val"), "Footnote Text Char")
        etree.SubElement(s, w("basedOn")).set(w("val"), defaults["character"])
        etree.SubElement(s, w("link")).set(w("val"), "FootnoteText")
        rpr = etree.SubElement(s, w("rPr"))
        etree.SubElement(rpr, w("sz")).set(w("val"), str(size_half_pts))
        etree.SubElement(rpr, w("szCs")).set(w("val"), str(size_half_pts))
        changed = True
    if "footnote reference" not in by_name and "FootnoteReference" not in ids:
        s = etree.SubElement(st, w("style"))
        s.set(w("type"), "character"); s.set(w("styleId"), "FootnoteReference")
        etree.SubElement(s, w("name")).set(w("val"), "footnote reference")
        etree.SubElement(s, w("basedOn")).set(w("val"), defaults["character"])
        etree.SubElement(s, w("uiPriority")).set(w("val"), "99")
        etree.SubElement(s, w("semiHidden"))
        etree.SubElement(s, w("unhideWhenUsed"))
        rpr = etree.SubElement(s, w("rPr"))
        etree.SubElement(rpr, w("vertAlign")).set(w("val"), "superscript")
        changed = True
    if changed:
        parts["word/styles.xml"] = etree.tostring(st, xml_declaration=True, encoding="UTF-8", standalone=True)


# ----------------------------------------------------------------------------
# check / apply
# ----------------------------------------------------------------------------
PLAN_OPTIONS = ("placement", "merge_same_sentence", "para_style", "foreign_notes")
DEFAULTS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "defaults.json")


def load_defaults():
    """House style of this copy of the skill; a plan file or a command-line flag overrides it."""
    with open(DEFAULTS_FILE, encoding="utf-8") as fh:
        return json.load(fh)


def load_plan(args):
    with open(args.sources, encoding="utf-8") as fh:
        sources = json.load(fh)
    with open(args.sites, encoding="utf-8") as fh:
        plan = json.load(fh)
    sites = plan["sites"] if isinstance(plan, dict) else plan
    opts = {k: v for k, v in load_defaults().items() if k in PLAN_OPTIONS}
    opts["not_done"] = []
    if isinstance(plan, dict):
        opts.update({k: plan[k] for k in PLAN_OPTIONS + ("not_done",) if k in plan})
    certainty.check_sources(sources)
    for site in sites:
        for part in site.get("parts", []):
            if isinstance(part, dict):
                certainty.check_basis("site %s" % site.get("id"), part)
    if opts["foreign_notes"] not in ("rtl", "ltr"):
        raise ValueError("foreign_notes must be 'rtl' (rule 35.3) or 'ltr' (start at the left margin)")
    FOREIGN_NOTES["ltr"] = opts["foreign_notes"] == "ltr"
    if opts["para_style"] not in ("word", "symbol"):
        raise ValueError("para_style must be 'word' (para. / paras.) or 'symbol' (¶ / ¶¶)")
    PARA_STYLE["word"] = opts["para_style"] == "word"
    cli = getattr(args, "placement", None)
    if cli:
        opts["placement"] = cli
    ids = [s.get("id") for s in sites]
    dup = {i for i in ids if ids.count(i) > 1 and i is not None}
    if dup:
        raise ValueError("duplicate site ids: %s" % sorted(dup))
    return sources, sites, opts


def order_sites(doc, sites, opts):
    """Locate every site, decide where its footnote mark goes, merge sites that share a sentence,
    and number the resulting footnotes in document order. Returns (groups, paragraphs)."""
    paras = body_paragraphs(doc)
    fn_para = {}
    for i, p in enumerate(paras):
        for el in auto_marks(p):
            fn_para.setdefault(int(el.get(w("id"))), i)
    seen_fn = {}
    by_para = {}
    for site in sites:
        if site.get("fn") is not None:
            fid = int(site["fn"])
            if fid not in fn_para:
                raise ValueError("site %s: the document has no footnote mark with id %d" % (site.get("id"), fid))
            if fid in seen_fn:
                raise ValueError("existing footnote %d is claimed by two sites: %s and %s"
                                 % (fid, seen_fn[fid], site.get("id")))
            seen_fn[fid] = site.get("id")
            if "para" in site and site["para"] != fn_para[fid]:
                raise ValueError("site %s: footnote %d is in P%d, not P%d"
                                 % (site.get("id"), fid, fn_para[fid], site["para"]))
            site["para"] = fn_para[fid]
        pi = site["para"]
        if pi < 0 or pi >= len(paras):
            raise ValueError("site %s: paragraph index %d out of range (0..%d)" % (site.get("id"), pi, len(paras) - 1))
        by_para.setdefault(pi, []).append(site)
    groups = []
    for pi, plist in by_para.items():
        ed = ParaEditor(paras[pi])
        located = [(site,) + locate_site(ed, site) for site in plist]  # (site, rng, pos)
        mask = removal_mask(len(ed.text), [rng for _, rng, _ in located if rng])
        located = [(site, with_own_period(ed.text, mask, rng), pos) for site, rng, pos in located]
        mask = removal_mask(len(ed.text), [rng for _, rng, _ in located if rng])
        marks = {pos for pos, _el in fn_ref_positions(ed.p).values()}
        keyed = {}
        for site, rng, pos in located:
            mode = site.get("place", opts["placement"])
            anchor_start = rng[0] if rng else pos
            start = rng[1] if rng else pos
            tgt = target_index(ed.text, mask, anchor_start, start, mode, marks)
            mergeable = (mode == "sentence" and opts["merge_same_sentence"])
            key = (tgt, "merged") if mergeable else (tgt, site.get("id") or id(site))
            keyed.setdefault(key, []).append((anchor_start, site, rng, pos))
        for (tgt, _), members in keyed.items():
            members.sort(key=lambda m: m[0])
            member_sites = [m[1] for m in members]
            groups.append({
                "id": "+".join(str(m.get("id")) for m in member_sites),
                "para": pi, "target": tgt, "first_pos": members[0][0],
                "members": [(m[1], m[2], m[3]) for m in members],
                "parts": merge_parts(member_sites) if len(member_sites) > 1 else copy.deepcopy(member_sites[0].get("parts", [])),
                "dir": next((m.get("dir") for m in member_sites if m.get("dir")), None),
            })
    groups.sort(key=lambda g: (g["para"], g["target"], g["first_pos"]))
    # a group whose sites carry no content only removes text / an old footnote: it gets no footnote
    opts["_removal_only"] = [g for g in groups if not g["parts"]]
    groups = [g for g in groups if g["parts"]]
    for k, g in enumerate(groups, 1):
        g["number"] = k
    return groups, paras


def existing_footnote_ids(parts):
    if "word/footnotes.xml" not in parts:
        return []
    root = etree.fromstring(parts["word/footnotes.xml"])
    return sorted(int(f.get(w("id"))) for f in root.findall(w("footnote")) if is_numbered_note(f))


def footnote_texts(parts):
    if "word/footnotes.xml" not in parts:
        return {}
    root = etree.fromstring(parts["word/footnotes.xml"])
    return {int(f.get(w("id"))): " ".join(para_text(p, False) for p in f.iter(w("p"))).strip()
            for f in root.findall(w("footnote")) if is_numbered_note(f)}


def take_not_done(parts, doc, sites, opts):
    """Validate the plan's "not_done" list. A footnote on it stays as the author wrote it, in yellow.
    Returns (all sites, [certainty.Undone], the paragraphs' texts)."""
    texts = [ParaEditor(p).text for p in body_paragraphs(doc)]
    notes = footnote_texts(parts)
    claimed = {int(s["fn"]) for s in sites if s.get("fn") is not None}
    undone = certainty.check_not_done(opts["not_done"], texts, notes, claimed)
    kept = [{"id": "not-done-%d" % int(x["fn"]), "fn": int(x["fn"]), "_kept": True,
             "parts": ["<hl>%s</hl>" % (notes[int(x["fn"])] or "[הערה ריקה]")]}
            for x in opts["not_done"] if x.get("fn") is not None]
    return sites + kept, undone, texts


def marks_left(ordered, opts, texts):
    """Warnings for what the author marked and no site removes and "not_done" does not list:
    to-do marks, and parentheses that close a sentence (the other way to give a source)."""
    handled = {}
    for g in ordered + opts["_removal_only"]:
        for _site, rng, _pos in g["members"]:
            if rng:
                handled.setdefault(g["para"], []).append(rng)
    for x in opts["not_done"]:
        if x.get("fn") is None:
            s = texts[x["para"]].index(x["text"])
            handled.setdefault(x["para"], []).append((s, s + len(x["text"])))
    return ["NOT HANDLED in P%d: %s (give it a site, or list it under \"not_done\")" % m
            for m in certainty.unhandled_marks(texts, handled)] + [
        "LEFT IN PARENTHESES in P%d: %s (a source? give it a site; if it is part of the text, leave it)" % m
        for m in certainty.unhandled_parentheses(texts, handled)]


def note_places(doc):
    """{footnote number: the sentence its mark closes}, read from the finished text."""
    out = {}
    for p in body_paragraphs(doc):
        text = para_text(p)
        for m in re.finditer(r"\[\^(\d+)\]", text):
            before = re.sub(r"(?:\[\^\d+\]\s*)+$", "", text[:m.start()]).rstrip()
            out[int(m.group(1))] = sentence_around(text, max(0, len(before) - 1), len(before))
    return out


def check_replacement(parts, sites):
    """When the draft already has footnotes, every one of them must be taken over by a site ("fn": id)."""
    have = existing_footnote_ids(parts)
    claimed = {int(s["fn"]) for s in sites if s.get("fn") is not None}
    if not have:
        return False
    missing = [i for i in have if i not in claimed]
    if missing:
        raise DocxError("the document already has footnotes; these are not taken over by any site "
                         "(add a site with \"fn\": id for each, or \"parts\": [] to drop it): %s" % missing)
    return True


def cmd_check(args):
    parts = load_docx(args.docx)
    doc = etree.fromstring(parts["word/document.xml"])
    sources, sites, opts = load_plan(args)
    sites, undone, texts = take_not_done(parts, doc, sites, opts)
    replacing = check_replacement(parts, sites)
    ordered, _ = order_sites(doc, sites, opts)
    USE_FIELDS["on"] = True
    warns = resolve_cites(ordered, sources, strict=True)
    latin_rtl = []
    for s in ordered:
        for ptxt in s["rendered"]:
            d = footnote_dir(ptxt, s.get("dir"))
            build_runs(ptxt, d, "David", 20)  # raises on unbalanced markup, exactly like apply
            if FOREIGN_NOTES["ltr"] and d == "R" and opens_in_latin(ptxt) and not re.match(r"\s*(<[a-z]+>)*[^,]{1,60}, (לעיל|שם)", display_text(ptxt)):
                latin_rtl.append(s["number"])
    for s in ordered:
        d = footnote_dir(s["rendered"][0], s.get("dir"))
        print("[%d] P%d %s %s-> %s" % (s["number"], s["para"], s.get("id"), "[LTR] " if d == "L" else "",
                                       display_text(" / ".join(s["rendered"]))))
    if latin_rtl:
        print("NOTE: these footnotes open with a foreign full citation but carry Hebrew prose, so they stay "
              "right-to-left; open them with a Hebrew lead-in (ראו …) or set \"dir\": \"ltr\": %s" % latin_rtl)
    for wmsg in warnings_for(parts) + warns + marks_left(ordered, opts, texts):
        print("WARNING:", wmsg)
    no_basis = sorted(k for k, s in sources.items() if isinstance(s, dict) and not s.get("basis"))
    if no_basis:
        print("NOTE: sources with no \"basis\" count as unchecked (medium at most):", no_basis)
    rows = certainty.grade(ordered, sources, {})
    for row in rows:
        if row.level == certainty.LOW:
            print("LOW [%d]: %s" % (row.number, "; ".join(row.reasons)))
    unused = {k for k in sources if not k.startswith("_")} - {p["src"] for s in sites for p in s.get("parts", []) if isinstance(p, dict)}
    if unused:
        print("NOTE: sources never cited:", sorted(unused))
    merged = sum(1 for g in ordered if len(g["members"]) > 1)
    print("OK: %d footnotes from %d sites (placement=%s; %d footnotes merge several sites of one sentence)"
          % (len(ordered), len(sites), opts["placement"], merged))
    print(certainty.summary(rows, undone))
    if replacing:
        print("REPLACING: the %d footnotes already in the document are rewritten by this plan"
              % len(existing_footnote_ids(parts)))


def cmd_apply(args):
    if os.path.realpath(args.out) == os.path.realpath(args.docx):
        raise DocxError("--out must differ from the input file; the original is never modified")
    parts = load_docx(args.docx)
    doc = etree.fromstring(parts["word/document.xml"])
    sources, sites, opts = load_plan(args)
    sites, undone, texts = take_not_done(parts, doc, sites, opts)
    replacing = check_replacement(parts, sites)
    old_bm = [b for b in doc.iter(w("bookmarkStart")) if (b.get(w("name")) or "").startswith("_RefFN")]
    if old_bm and not replacing:
        raise DocxError("this document was already processed by docx_cite (found _RefFN bookmarks) and has no "
                         "footnotes left to take over; re-run on the original file with the complete plan instead")
    if old_bm:
        # a later round on our own output: the old marks' bookmarks go, new ones are written below
        ids = {b.get(w("id")) for b in old_bm}
        for el in list(doc.iter(w("bookmarkStart"), w("bookmarkEnd"))):
            if el.get(w("id")) in ids:
                el.getparent().remove(el)
    ordered, paras = order_sites(doc, sites, opts)
    USE_FIELDS["on"] = not args.static_refs
    warns = resolve_cites(ordered, sources, strict=args.strict)
    defaults = load_defaults()
    font = args.font or body_font(parts) or defaults["font"]
    size_half = int(round(float(args.size or defaults["size"]) * 2))
    ensure_styles(parts, font, size_half)
    fn_root, existed = ensure_footnotes_part(parts)
    if replacing:
        # the old footnotes are rewritten: drop their marks (zero-width, coordinates stay valid) and bodies
        for el in auto_marks(doc):
            run = el.getparent()
            run.remove(el)
            if all(etree.QName(c).localname == "rPr" for c in run):
                run.getparent().remove(run)
        for f in list(fn_root.findall(w("footnote"))):
            if is_numbered_note(f):
                fn_root.remove(f)
    base = 0
    next_bm = max([0] + [int(b.get(w("id"))) for b in doc.iter(w("bookmarkStart"))]) + 1
    for g in ordered:
        g["_bm_id"] = next_bm
        next_bm += 1
    by_para = {}
    for g in ordered:
        by_para.setdefault(g["para"], []).append(g)
    for g in opts["_removal_only"]:
        by_para.setdefault(g["para"], [])
    for pi, glist in by_para.items():
        ed = ParaEditor(paras[pi])
        # phase 1: footnote marks (zero-width, so original coordinates stay valid). Descending position;
        # at equal positions the higher number goes first and later insertions land before it.
        for g in sorted(glist, key=lambda g: (g["target"], g["number"]), reverse=True):
            ref_run = make_reference_run(base + g["number"], font)
            ed.insert_run_at(g["target"], ref_run)
            if USE_FIELDS["on"]:
                wrap_bookmark(ref_run, g["number"], g["_bm_id"])
        # phase 2: remove the inline parentheticals, last one first
        removals = [(rng, site) for g in glist + [x for x in opts["_removal_only"] if x["para"] == pi]
                    for (site, rng, _pos) in g["members"] if rng]
        for rng, site in sorted(removals, key=lambda t: t[0][0], reverse=True):
            delete_site_text(ed, site, rng)
        space_after_marks(paras[pi])
    for g in ordered:
        fn_root.append(footnote_element(base + g["number"], g["rendered"], font, size_half, g.get("dir")))
    parts["word/footnotes.xml"] = etree.tostring(fn_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    parts["word/document.xml"] = etree.tostring(doc, xml_declaration=True, encoding="UTF-8", standalone=True)
    save_docx(parts, args.out)
    for wmsg in warnings_for(parts) + warns + marks_left(ordered, opts, texts):
        print("WARNING:", wmsg)
    print("wrote %s with %d footnotes (from %d sites, placement=%s, font=%s)" % (
        args.out, len(ordered), len(sites), opts["placement"], font))
    rows = [r._replace(markup=display_text(r.markup)) for r in certainty.grade(ordered, sources, note_places(doc))]
    stem = os.path.splitext(args.out)[0]
    certainty.write_report(stem + certainty.REPORT_SUFFIX, os.path.basename(stem), rows, undone, build_runs)
    print("%s -> %s" % (certainty.summary(rows, undone), stem + certainty.REPORT_SUFFIX))
    if args.report:
        with open(args.report, "w", encoding="utf-8") as fh:
            for g in ordered:
                modes = ",".join(p.get("_mode", "-") for p in g.get("parts", []) if isinstance(p, dict))
                d = footnote_dir(g["rendered"][0], g.get("dir"))
                fh.write("[%d] P%d %s (%s)%s\n    %s\n" % (g["number"], g["para"], g.get("id"), modes,
                                                         " LTR" if d == "L" else "", display_text(" / ".join(g["rendered"]))))


def align_paragraphs(old_rows, new_texts):
    """Map old paragraph indices to new ones after the draft was edited (exact matches, then fuzzy)."""
    import difflib
    old_idx = [r["para"] for r in old_rows]
    old_txt = [r["text"] for r in old_rows]
    new_idx = [i for i, t in enumerate(new_texts) if t.strip()]
    new_txt = [new_texts[i] for i in new_idx]
    mapping = {}
    sm = difflib.SequenceMatcher(a=old_txt, b=new_txt, autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for k in range(i2 - i1):
                mapping[old_idx[i1 + k]] = new_idx[j1 + k]
        elif tag == "replace":
            used = set()
            for i in range(i1, i2):
                best, best_r = None, 0.6
                for j in range(j1, j2):
                    if j in used:
                        continue
                    r = difflib.SequenceMatcher(a=old_txt[i], b=new_txt[j], autojunk=False).ratio()
                    if r > best_r:
                        best, best_r = j, r
                if best is not None:
                    used.add(best)
                    mapping[old_idx[i]] = new_idx[best]
    return mapping


def cmd_relocate(args):
    """Re-anchor a plan onto an edited draft: update each site's paragraph index, list what needs manual care."""
    parts = load_docx(args.docx)
    doc = etree.fromstring(parts["word/document.xml"])
    texts = [para_text(p) for p in body_paragraphs(doc)]
    with open(args.sites, encoding="utf-8") as fh:
        plan = json.load(fh)
    sites = plan["sites"] if isinstance(plan, dict) else plan
    import difflib
    mapping, old_text = {}, {}
    if args.old_dump:
        with open(args.old_dump, encoding="utf-8") as fh:
            old_rows = json.load(fh)
        mapping = align_paragraphs(old_rows, texts)
        old_text = {r["para"]: r["text"] for r in old_rows}
    moved, unresolved = 0, []
    for site in sites:
        needle = site.get("remove") or site.get("after")
        if not needle:
            continue
        guess = mapping.get(site["para"])
        if guess is not None and needle in texts[guess]:
            new_para = guess
        else:
            hits = [i for i, t in enumerate(texts) if needle in t]
            new_para = hits[0] if len(hits) == 1 else None
            if new_para is None and hits and site["para"] in old_text:
                # several paragraphs carry this anchor (e.g. "(לאמת לשון הסעיף)"): pick the one most similar
                # to the paragraph the plan was written for
                scored = sorted(((difflib.SequenceMatcher(a=old_text[site["para"]], b=texts[i], autojunk=False).ratio(), i)
                                 for i in hits), reverse=True)
                if scored[0][0] > 0.6 and (len(scored) == 1 or scored[0][0] - scored[1][0] > 0.1):
                    new_para = scored[0][1]
        if new_para is None:
            unresolved.append((site.get("id"), site["para"], guess, needle))
            continue
        if new_para != site["para"]:
            moved += 1
            site["para"] = new_para
    out = args.out or args.sites
    with open(out, "w", encoding="utf-8") as fh:
        json.dump(plan, fh, ensure_ascii=False, indent=1)
    print("relocated %d sites; %d unchanged; %d need manual attention -> %s"
          % (moved, len(sites) - moved - len(unresolved), len(unresolved), out))
    for sid, old, guess, needle in unresolved:
        print("UNRESOLVED %s (was P%s%s): %s" % (sid, old, ", now probably P%s" % guess if guess is not None else "", needle[:110]))
        if guess is not None:
            print("    paragraph now reads: %s" % texts[guess][:400])


def main():
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)
    d = sub.add_parser("dump"); d.add_argument("docx"); d.add_argument("--json"); d.add_argument("--out", help="write the text to a UTF-8 file instead of the screen")
    c = sub.add_parser("check"); c.add_argument("docx"); c.add_argument("--sources", required=True); c.add_argument("--sites", required=True)
    a = sub.add_parser("apply"); a.add_argument("docx"); a.add_argument("--sources", required=True); a.add_argument("--sites", required=True)
    a.add_argument("--out", required=True); a.add_argument("--font", help="default: the font of the paper's own text")
    a.add_argument("--size", help="default: 10")
    a.add_argument("--strict", action="store_true"); a.add_argument("--report")
    a.add_argument("--static-refs", action="store_true", help="write plain numbers instead of NOTEREF fields")
    for sp in (c, a):
        sp.add_argument("--placement", choices=["sentence", "after_punct", "here"],
                        help="where the footnote mark goes (default: sentence = after the sentence-ending punctuation)")
    r = sub.add_parser("relocate", help="re-anchor sites.json after the draft was edited")
    r.add_argument("docx"); r.add_argument("--sites", required=True)
    r.add_argument("--old-dump", help="dump --json of the draft version the plan was written for")
    r.add_argument("--out", help="where to write the updated plan (default: overwrite --sites)")
    args = ap.parse_args()
    {"dump": cmd_dump, "check": cmd_check, "apply": cmd_apply, "relocate": cmd_relocate}[args.cmd](args)


def run_cli(entry):
    """Run a command-line entry point: UTF-8 output on every system, one clear line instead of a traceback."""
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")  # Windows consoles default to a legacy code page
    try:
        entry()
    except json.JSONDecodeError as e:
        sys.exit("ERROR: a plan file is not valid JSON: %s" % e)
    except (ValueError, KeyError, OSError) as e:
        sys.exit("ERROR: %s" % (e.args[0] if isinstance(e, KeyError) and e.args else e))


if __name__ == "__main__":
    run_cli(main)
