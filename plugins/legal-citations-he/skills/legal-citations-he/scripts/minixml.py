"""minixml.py — the small part of an XML tree library that the citation engine needs.

Standard library only (expat), so the skill runs on any Python 3.8+ with nothing to install.
It keeps every namespace prefix and declaration of the original file: Word refuses a document whose
mc:Ignorable attribute names a prefix that is no longer declared, which is what
xml.etree.ElementTree would produce.

The interface follows lxml.etree: Element, SubElement, QName, fromstring, tostring, and elements
with parent links (getparent, getnext, getprevious, addnext, addprevious …).
"""
from xml.parsers import expat

XML_NS = "http://www.w3.org/XML/1998/namespace"
WELL_KNOWN_PREFIXES = {
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main": "w",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships": "r",
}


class XMLError(ValueError):
    """The bytes are not a well-formed XML part."""


def _split(tag):
    """'{uri}local' -> (uri, local); 'local' -> ('', 'local')."""
    if tag and tag[0] == "{":
        uri, _, local = tag[1:].partition("}")
        return uri, local
    return "", tag or ""


class QName:
    def __init__(self, element_or_tag):
        tag = element_or_tag.tag if isinstance(element_or_tag, _Element) else element_or_tag
        self.namespace, self.localname = _split(tag)


class _Element:
    __slots__ = ("tag", "text", "tail", "attrib", "nsdecl", "prefix", "_kids", "_parent", "_raw")

    def __init__(self, tag, nsdecl=None, prefix=None):
        self.tag = tag            # None for comments and processing instructions
        self.text = None
        self.tail = None
        self.attrib = {}
        self.nsdecl = dict(nsdecl or {})
        self.prefix = prefix
        self._kids = []
        self._parent = None
        self._raw = None          # literal source of a comment / processing instruction

    # -- attributes -------------------------------------------------------
    def get(self, key, default=None):
        return self.attrib.get(key, default)

    def set(self, key, value):
        self.attrib[key] = value

    # -- children ---------------------------------------------------------
    def __iter__(self):
        return iter(list(self._kids))

    def __len__(self):
        return len(self._kids)

    def __bool__(self):
        return True

    def __getitem__(self, i):
        return self._kids[i]

    def _index(self, child):
        for i, k in enumerate(self._kids):
            if k is child:
                return i
        raise ValueError("element is not a child of this node")

    def _detach(self):
        if self._parent is not None:
            par = self._parent
            del par._kids[par._index(self)]
            self._parent = None

    def append(self, child):
        child._detach()
        child._parent = self
        self._kids.append(child)

    def remove(self, child):
        if child._parent is not self:
            raise ValueError("element is not a child of this node")
        child._detach()

    def addnext(self, sibling):
        sibling._detach()
        par = self._parent
        par._kids.insert(par._index(self) + 1, sibling)
        sibling._parent = par

    def addprevious(self, sibling):
        sibling._detach()
        par = self._parent
        par._kids.insert(par._index(self), sibling)
        sibling._parent = par

    # -- navigation -------------------------------------------------------
    def getparent(self):
        return self._parent

    def _sibling(self, step):
        par = self._parent
        if par is None:
            return None
        i = par._index(self) + step
        return par._kids[i] if 0 <= i < len(par._kids) else None

    def getnext(self):
        return self._sibling(1)

    def getprevious(self):
        return self._sibling(-1)

    def iterancestors(self):
        node = self._parent
        while node is not None:
            yield node
            node = node._parent

    def itersiblings(self):
        par = self._parent
        return iter(par._kids[par._index(self) + 1:] if par is not None else [])

    def iter(self, *tags):
        """Self and descendants in document order (a snapshot: the tree may be edited while looping)."""
        out, stack = [], [self]
        while stack:
            node = stack.pop()
            if not tags or node.tag in tags:
                out.append(node)
            stack.extend(reversed(node._kids))
        return iter(out)

    def find(self, path):
        found = self.findall(path)
        return found[0] if found else None

    def findall(self, path):
        """Supports 'tag' (children) and './/tag' (descendants), which is all the engine uses."""
        if path.startswith(".//"):
            return [n for n in self.iter(path[3:]) if n is not self]
        if "/" in path.partition("}")[2] or path.startswith("."):
            raise NotImplementedError("path not supported: %s" % path)
        return [k for k in self._kids if k.tag == path]

    # -- copy -------------------------------------------------------------
    def __deepcopy__(self, memo):
        new = _Element(self.tag, self.nsdecl, self.prefix)
        new.text, new.tail, new._raw = self.text, self.tail, self._raw
        new.attrib = dict(self.attrib)
        for k in self._kids:
            kc = k.__deepcopy__(memo)
            kc._parent = new
            new._kids.append(kc)
        return new


def Element(tag, nsmap=None):
    return _Element(tag, {(p or ""): u for p, u in (nsmap or {}).items()})


def SubElement(parent, tag):
    el = _Element(tag)
    parent.append(el)
    return el


# ----------------------------------------------------------------------------
# parse
# ----------------------------------------------------------------------------
def fromstring(data):
    if isinstance(data, str):
        data = data.encode("utf-8")
    parser = expat.ParserCreate()
    parser.ordered_attributes = True
    parser.buffer_text = True
    state = {"root": None, "node": None}
    scopes = [{"xml": XML_NS, "": ""}]

    def resolve(raw, scope, is_attr):
        prefix, colon, local = raw.partition(":")
        if not colon:
            prefix, local = "", raw
            if is_attr:
                return local, ""
        if prefix not in scope:
            raise XMLError("undeclared namespace prefix %r" % prefix)
        uri = scope[prefix]
        return ("{%s}%s" % (uri, local) if uri else local), prefix

    def add(node):
        cur = state["node"]
        if cur is not None:
            node._parent = cur
            cur._kids.append(node)

    def start(raw, attrs):
        pairs = list(zip(attrs[::2], attrs[1::2]))
        decl = {}
        for k, v in pairs:
            if k == "xmlns":
                decl[""] = v
            elif k.startswith("xmlns:"):
                decl[k[6:]] = v
        scope = dict(scopes[-1], **decl) if decl else scopes[-1]
        scopes.append(scope)
        tag, prefix = resolve(raw, scope, False)
        node = _Element(tag, decl, prefix)
        for k, v in pairs:
            if k != "xmlns" and not k.startswith("xmlns:"):
                node.attrib[resolve(k, scope, True)[0]] = v
        add(node)
        if state["root"] is None:
            state["root"] = node
        state["node"] = node

    def end(_raw):
        scopes.pop()
        state["node"] = state["node"]._parent

    def chars(text):
        cur = state["node"]
        if cur is None:
            return
        if cur._kids:
            last = cur._kids[-1]
            last.tail = (last.tail or "") + text
        else:
            cur.text = (cur.text or "") + text

    def literal(raw):
        if state["node"] is not None:
            node = _Element(None)
            node._raw = raw
            add(node)

    def doctype(*_args):
        raise XMLError("a DOCTYPE is not allowed inside a Word file")

    parser.StartElementHandler = start
    parser.EndElementHandler = end
    parser.CharacterDataHandler = chars
    parser.CommentHandler = lambda t: literal("<!--%s-->" % t)
    parser.ProcessingInstructionHandler = lambda t, d: literal("<?%s %s?>" % (t, d))
    parser.StartDoctypeDeclHandler = doctype
    try:
        parser.Parse(data, True)
    except expat.ExpatError as e:
        raise XMLError("not well-formed XML: %s" % e)
    return state["root"]


# ----------------------------------------------------------------------------
# serialize
# ----------------------------------------------------------------------------
def _esc_text(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\r", "&#13;")


def _esc_attr(s):
    return (s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
            .replace("\n", "&#10;").replace("\r", "&#13;").replace("\t", "&#9;"))


def _prefix_for(uri, hint, scope, decl, is_attr):
    """A prefix bound to `uri` here; declares one on this element when none is in scope."""
    if uri == XML_NS:
        return "xml"
    if hint is not None and scope.get(hint) == uri and not (is_attr and hint == ""):
        return hint
    for p, u in scope.items():
        if u == uri and not (is_attr and p == ""):
            return p
    base = WELL_KNOWN_PREFIXES.get(uri, "ns")
    p, k = base, 0
    while p in scope:
        p, k = "%s%d" % (base, k), k + 1
    scope[p] = decl[p] = uri
    return p


def _write(node, scope, out):
    if node.tag is None:
        out.append(node._raw)
    else:
        decl = dict(node.nsdecl)
        scope = dict(scope, **decl)
        uri, local = _split(node.tag)
        if uri:
            p = _prefix_for(uri, node.prefix, scope, decl, False)
            name = "%s:%s" % (p, local) if p else local
        else:
            name = local
            if scope.get(""):
                scope[""] = decl[""] = ""
        attrs = []
        for k, v in node.attrib.items():
            auri, alocal = _split(k)
            aname = "%s:%s" % (_prefix_for(auri, None, scope, decl, True), alocal) if auri else alocal
            attrs.append(' %s="%s"' % (aname, _esc_attr(v)))
        decls = [' xmlns%s="%s"' % (":" + p if p else "", _esc_attr(u)) for p, u in decl.items()]
        head = "<" + name + "".join(decls) + "".join(attrs)
        if not node._kids and not node.text:
            out.append(head + "/>")
        else:
            out.append(head + ">" + _esc_text(node.text or ""))
            for k in node._kids:
                _write(k, scope, out)
                if k.tail:
                    out.append(_esc_text(k.tail))
            out.append("</%s>" % name)


def tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True):
    out = []
    _write(root, {"xml": XML_NS}, out)
    head = ""
    if xml_declaration:
        head = '<?xml version="1.0" encoding="%s"%s?>\n' % (encoding, ' standalone="yes"' if standalone else "")
    return (head + "".join(out)).encode(encoding)
