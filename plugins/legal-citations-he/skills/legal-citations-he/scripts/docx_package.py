"""docx_package.py — open and save .docx files written by any program.

Word, LibreOffice, Google Docs and Pages disagree about details the engine relies on: the name of the
main part, the ids of the separator notes, whether footnote ids follow the order on the page.
load_docx() returns {part name: bytes} with those details settled:

  * the main part is word/document.xml and its notes, styles and settings have their usual names
  * footnotes are numbered 1..N in the order of their marks, i.e. the numbers the reader sees
  * separator notes have ids -1 and 0; notes outside the automatic numbering (a custom mark such as
    "*" for the author's details, the continuation notice) have ids from FIRST_RESERVED_ID up
"""
import os
import posixpath
import zipfile

import minixml as etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
STRICT_NS = "http://purl.oclc.org/ooxml/wordprocessingml/main"
W = "{%s}" % W_NS
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
CT_PART = "[Content_Types].xml"
CANONICAL = {"footnotes": "word/footnotes.xml", "styles": "word/styles.xml", "settings": "word/settings.xml",
             "comments": "word/comments.xml", "endnotes": "word/endnotes.xml"}
FIRST_RESERVED_ID = 90001
SAVE_AS = "open it in Word (or Google Docs) and save / download it as .docx, then run again"


class DocxError(ValueError):
    """The file cannot be processed; the message says what the user should do."""


def w(tag):
    return W + tag


def localname(el):
    return etree.QName(el).localname


# ----------------------------------------------------------------------------
# read / write
# ----------------------------------------------------------------------------
def read_parts(path):
    if not os.path.isfile(path):
        raise DocxError("file not found: %s" % path)
    with open(path, "rb") as fh:
        head = fh.read(8)
    if head.startswith(b"\xd0\xcf\x11\xe0"):
        raise DocxError("%s is an old .doc file or is password-protected; %s" % (os.path.basename(path), SAVE_AS))
    try:
        with zipfile.ZipFile(path) as z:
            parts = {n: z.read(n) for n in z.namelist() if not n.endswith("/")}
    except zipfile.BadZipFile:
        raise DocxError("%s is not a .docx file; %s" % (os.path.basename(path), SAVE_AS))
    if CT_PART not in parts or "_rels/.rels" not in parts:
        raise DocxError("%s is not a Word document; %s" % (os.path.basename(path), SAVE_AS))
    return parts


def load_docx(path):
    return normalize_footnotes(ensure_styles_part(canonical_names(read_parts(path))))


def save_docx(parts, path):
    """Write beside the target and swap, so a failure never leaves half a file."""
    tmp = path + ".tmp"
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            # [Content_Types].xml must be first for some consumers
            for n in [CT_PART] + [n for n in parts if n != CT_PART]:
                z.writestr(n, parts[n])
        os.replace(tmp, path)
    except PermissionError:
        raise DocxError("cannot write %s; close it in Word and run again" % path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


# ----------------------------------------------------------------------------
# part names
# ----------------------------------------------------------------------------
def _rels_name(part):
    folder, base = posixpath.split(part)
    return posixpath.join(folder, "_rels", base + ".rels")


def _target(rel, folder):
    t = rel.get("Target") or ""
    return t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(folder, t))


def _rename(parts, old, new):
    """New dict in which part `old` (and its rels file, and its content type) is called `new`."""
    names = {old: new, _rels_name(old): _rels_name(new)}
    out = {names.get(n, n): data for n, data in parts.items()}
    ct = etree.fromstring(out[CT_PART])
    for e in ct:
        if e.get("PartName") == "/" + old:
            e.set("PartName", "/" + new)
    out[CT_PART] = etree.tostring(ct)
    return out


def canonical_names(parts):
    rels = etree.fromstring(parts["_rels/.rels"])
    main = next((r for r in rels if (r.get("Type") or "").endswith("/officeDocument")), None)
    doc_part = _target(main, "") if main is not None else ""
    if doc_part not in parts:
        raise DocxError("the file has no main document part; %s" % SAVE_AS)
    if doc_part != "word/document.xml":
        if not doc_part.startswith("word/") or "word/document.xml" in parts:
            raise DocxError("unusual file layout (%s); %s" % (doc_part, SAVE_AS))
        parts = _rename(parts, doc_part, "word/document.xml")
        main.set("Target", "word/document.xml")
        parts["_rels/.rels"] = etree.tostring(rels)
    rels_part = "word/_rels/document.xml.rels"
    if rels_part not in parts:
        parts = dict(parts, **{rels_part: ('<Relationships xmlns="%s"/>' % PKG_REL_NS).encode()})
    drels = etree.fromstring(parts[rels_part])
    changed = False
    for r in drels:
        want = CANONICAL.get((r.get("Type") or "").rsplit("/", 1)[-1])
        have = _target(r, "word")
        if want and have != want and have in parts and want not in parts:
            parts = _rename(parts, have, want)
            r.set("Target", want[len("word/"):])
            changed = True
    if changed:
        parts = dict(parts, **{rels_part: etree.tostring(drels)})
    doc = etree.fromstring(parts["word/document.xml"])
    if STRICT_NS in doc.tag:
        raise DocxError('the file is in "Strict Open XML" format; %s (choose "Word Document (.docx)")' % SAVE_AS)
    return parts


def ensure_styles_part(parts):
    """Files exported by legal databases often have no styles part; footnotes need one."""
    if CANONICAL["styles"] in parts:
        return parts
    styles = ('<w:styles xmlns:w="%s"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>'
              '</w:style><w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont">'
              '<w:name w:val="Default Paragraph Font"/></w:style></w:styles>' % W_NS)
    rels_part = "word/_rels/document.xml.rels"
    rels, ct = etree.fromstring(parts[rels_part]), etree.fromstring(parts[CT_PART])
    rel = etree.SubElement(rels, "{%s}Relationship" % PKG_REL_NS)
    rel.set("Id", "rIdCiteStyles")
    rel.set("Type", OFFICE_REL + "/styles")
    rel.set("Target", "styles.xml")
    override = etree.SubElement(ct, "{%s}Override" % CT_NS)
    override.set("PartName", "/" + CANONICAL["styles"])
    override.set("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml")
    return dict(parts, **{CANONICAL["styles"]: styles.encode(), rels_part: etree.tostring(rels), CT_PART: etree.tostring(ct)})


# ----------------------------------------------------------------------------
# footnote ids
# ----------------------------------------------------------------------------
def is_auto_mark(ref):
    """False for a footnote with a custom mark ("*"), which is outside the automatic numbering."""
    return ref.get(w("customMarkFollows")) not in ("1", "true", "on")


def is_numbered_note(note):
    return 0 < int(note.get(w("id"))) < FIRST_RESERVED_ID


def auto_marks(root):
    return [r for r in root.iter(w("footnoteReference")) if is_auto_mark(r)]


def in_tracked_deletion(el):
    return any(localname(a) in ("del", "moveFrom") for a in el.iterancestors())


def normalize_footnotes(parts):
    if CANONICAL["footnotes"] not in parts:
        return parts
    doc = etree.fromstring(parts["word/document.xml"])
    notes = etree.fromstring(parts[CANONICAL["footnotes"]])
    marks = list(doc.iter(w("footnoteReference")))
    if any(in_tracked_deletion(m) for m in marks):
        raise DocxError("a footnote was deleted with Track Changes on and the change is still pending; "
                        "in Word: Review > Accept All Changes (on a copy), save, then run again")
    new_id, reserved = {}, FIRST_RESERVED_ID
    number = 0
    for m in marks:
        old = m.get(w("id"))
        if old in new_id:
            continue  # the same text box is stored twice (modern + fallback drawing)
        if is_auto_mark(m):
            number += 1
            new_id[old] = str(number)
        else:
            new_id[old], reserved = str(reserved), reserved + 1
    special_ids = {"separator": "-1", "continuationSeparator": "0"}
    for note in notes.findall(w("footnote")):
        old, kind = note.get(w("id")), note.get(w("type")) or "normal"
        if kind != "normal":
            new = special_ids.pop(kind, None)
            if new is None:
                new, reserved = str(reserved), reserved + 1
            new_id[old] = new
        elif old not in new_id:
            notes.remove(note)  # a leftover body with no mark in the text; Word does not show it
            continue
        note.set(w("id"), new_id[old])
    bodies = {n.get(w("id")) for n in notes.findall(w("footnote"))}
    for m in marks:
        m.set(w("id"), new_id[m.get(w("id"))])
        if m.get(w("id")) not in bodies:
            raise DocxError("footnote mark %s has no footnote text; the file is damaged. %s" % (m.get(w("id")), SAVE_AS))
    out = dict(parts)
    out["word/document.xml"] = etree.tostring(doc)
    out[CANONICAL["footnotes"]] = etree.tostring(notes)
    if CANONICAL["settings"] in parts:
        st = etree.fromstring(parts[CANONICAL["settings"]])
        pr = st.find(w("footnotePr"))
        for ref in (pr.findall(w("footnote")) if pr is not None else []):
            ref.set(w("id"), new_id.get(ref.get(w("id")), ref.get(w("id"))))
        out[CANONICAL["settings"]] = etree.tostring(st)
    return out


# ----------------------------------------------------------------------------
# things the user should know about the file
# ----------------------------------------------------------------------------
def warnings_for(parts):
    doc = etree.fromstring(parts["word/document.xml"])
    out = []
    if next(doc.iter(w("ins"), w("del"), w("moveFrom"), w("moveTo")), None) is not None:
        out.append("the document has pending tracked changes; accept or reject them first "
                   "(Word: Review > Accept All Changes) so that the text being cited is final")
    roots = [doc]
    if CANONICAL["settings"] in parts:
        roots.append(etree.fromstring(parts[CANONICAL["settings"]]))
    for pr in (p for root in roots for p in root.iter(w("footnotePr"))):
        restart, start, fmt = (pr.find(w(t)) for t in ("numRestart", "numStart", "numFmt"))
        if ((restart is not None and restart.get(w("val")) != "continuous")
                or (start is not None and start.get(w("val")) != "1")
                or (fmt is not None and fmt.get(w("val")) != "decimal")):
            out.append("footnote numbering in this document restarts, does not start at 1, or is not in digits; "
                       "'לעיל ה\"ש N' will point to the wrong number until numbering is continuous "
                       "(Word: References > Footnotes dialog > Numbering: Continuous)")
            break
    if next(doc.iter(w("endnoteReference")), None) is not None:
        out.append("the document also has endnotes; they are left as they are and are not part of the plan")
    if any("NOTEREF" in (i.text or "") for i in doc.iter(w("instrText"))):
        out.append("the body text has cross-reference fields to footnotes (NOTEREF); when footnotes are rewritten, "
                   "insert those references again in Word")
    if any(not is_auto_mark(m) for m in doc.iter(w("footnoteReference"))):
        out.append("a footnote with a custom mark (such as *) is kept as it is and is not numbered")
    return out


def comments_by_paragraph(parts, paragraphs, text_of):
    """[(paragraph index or None, author, text)] for the margin comments."""
    if CANONICAL["comments"] not in parts:
        return []
    where = {}
    for i, p in enumerate(paragraphs):
        for el in p.iter(w("commentRangeStart"), w("commentReference")):
            where.setdefault(el.get(w("id")), i)
    root = etree.fromstring(parts[CANONICAL["comments"]])
    return [(where.get(c.get(w("id"))), c.get(w("author")) or "",
             " / ".join(t for t in (text_of(p) for p in c.iter(w("p"))) if t.strip()))
            for c in root.findall(w("comment"))]
