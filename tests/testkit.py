"""Builds small .docx files for the tests with the standard library only."""
import zipfile
from xml.sax.saxutils import escape

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006"
CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.%s+xml"
STYLES = ('<w:styles xmlns:w="%s"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>'
          '</w:style></w:styles>' % W_NS)


def mark(note_id, extra=""):
    """A run that holds a footnote mark; use it as an item of a paragraph given as a list."""
    return {"xml": '<w:r><w:footnoteReference w:id="%s"%s/></w:r>' % (note_id, extra)}


def raw(xml):
    return {"xml": xml}


def _run(item):
    if isinstance(item, dict):
        return item["xml"]
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % escape(item)


def note(note_id, text, kind=None):
    return '<w:footnote%s w:id="%s"><w:p>%s</w:p></w:footnote>' % (' w:type="%s"' % kind if kind else "", note_id, _run(text))


def make_docx(path, paragraphs, notes=None, settings=None, styles=True, main="document.xml", comments=None):
    """paragraphs: str or list of runs (str, mark(), raw()); notes: list of note(); settings/comments/styles: inner XML."""
    body = "".join("<w:p>%s</w:p>" % "".join(_run(i) for i in (p if isinstance(p, list) else [p])) for p in paragraphs)
    parts = {"word/" + main: ("main", '<w:document xmlns:w="%s"><w:body>%s<w:sectPr/></w:body></w:document>' % (W_NS, body))}
    for name, kind, inner, root in (
            ("footnotes", "footnotes", "".join(notes) if notes is not None else None, "footnotes"),
            ("settings", "settings", settings, "settings"), ("comments", "comments", comments, "comments")):
        if inner is not None:
            parts["word/%s.xml" % name] = (kind, '<w:%s xmlns:w="%s">%s</w:%s>' % (root, W_NS, inner, root))
    if styles:
        parts["word/styles.xml"] = ("styles", STYLES if styles is True else '<w:styles xmlns:w="%s">%s</w:styles>' % (W_NS, styles))
    rels = "".join('<Relationship Id="rId%d" Type="%s/%s" Target="%s"/>' % (i, REL, kind, n[len("word/"):])
                   for i, (n, (kind, _)) in enumerate(parts.items(), 1) if kind != "main")
    types = "".join('<Override PartName="/%s" ContentType="%s"/>' % (n, CT % ("document.main" if k == "main" else k))
                    for n, (k, _) in parts.items())
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", '<Types xmlns="%s/content-types"><Default Extension="rels" ContentType='
                   '"application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" '
                   'ContentType="application/xml"/>%s</Types>' % (PKG, types))
        z.writestr("_rels/.rels", '<Relationships xmlns="%s/relationships"><Relationship Id="rId1" Type="%s/officeDocument" '
                   'Target="word/%s"/></Relationships>' % (PKG, REL, main))
        z.writestr("word/_rels/%s.rels" % main, '<Relationships xmlns="%s/relationships">%s</Relationships>' % (PKG, rels))
        for n, (_, xml) in parts.items():
            z.writestr(n, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + xml)
