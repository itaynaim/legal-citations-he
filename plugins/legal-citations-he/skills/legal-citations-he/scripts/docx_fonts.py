"""docx_fonts.py — which Hebrew typeface a paper is written in, so that its footnotes match."""
import collections

import minixml as etree
from docx_package import w

MAX_STYLE_DEPTH = 12  # guards against a style that is based on itself


def _cs_font(holder):
    """The Hebrew (complex-script) font named in an element's own w:rPr, if any. Theme fonts have no name here."""
    rpr = holder.find(w("rPr")) if holder is not None else None
    fonts = rpr.find(w("rFonts")) if rpr is not None else None
    return fonts.get(w("cs")) if fonts is not None else None


def _style_fonts(parts):
    """(function: style id -> font or None, id of the default paragraph style)."""
    if "word/styles.xml" not in parts:
        return (lambda style_id: None), None
    root = etree.fromstring(parts["word/styles.xml"])
    styles = {s.get(w("styleId")): s for s in root.findall(w("style"))}
    default = next((i for i, s in styles.items()
                    if s.get(w("type")) == "paragraph" and s.get(w("default")) in ("1", "true")), None)
    doc_default = _cs_font(next(root.iter(w("rPrDefault")), None))

    def font_of(style_id):
        for _ in range(MAX_STYLE_DEPTH):
            style = styles.get(style_id)
            if style is None:
                break
            if _cs_font(style):
                return _cs_font(style)
            parent = style.find(w("basedOn"))
            style_id = parent.get(w("val")) if parent is not None else None
        return doc_default
    return font_of, default


def body_font(parts):
    """Typeface of most of the body text, or None when the file does not name one."""
    font_of, default_style = _style_fonts(parts)
    counts = collections.Counter()
    for p in etree.fromstring(parts["word/document.xml"]).iter(w("p")):
        style = next((s.get(w("val")) for s in p.iter(w("pStyle"))), default_style)
        inherited = font_of(style)
        for run in p.iter(w("r")):
            length = sum(len(t.text or "") for t in run.findall(w("t")))
            counts[_cs_font(run) or inherited] += length
    named = [(n, font) for font, n in counts.items() if font]
    return max(named)[1] if named else None
