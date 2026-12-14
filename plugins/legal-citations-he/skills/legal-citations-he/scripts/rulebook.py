#!/usr/bin/env python3
"""rulebook.py — read single rules of כללי האזכור האחיד (3rd ed., 2021) from the official site.

Usage: python3 rulebook.py 24.11          one rule (a chapter number such as 24 prints the whole chapter)
       python3 rulebook.py "נספח ד"       an appendix (lists of abbreviations)
       python3 rulebook.py --find "ספר יובל"   rules whose text contains the words

The book is not part of this skill. It is published by the rules team at Tel Aviv University:
https://law.tau.ac.il/izkur . The page is downloaded once per computer session into the temp folder.
"""
import html
import os
import re
import shutil
import subprocess
import sys
import tempfile
import urllib.request

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # "python -I" hides the folder of the script
from docx_cite import run_cli  # noqa: E402

HOME = "https://law.tau.ac.il/izkur"
PAGE = "https://www.tau.ac.il/law/IZKUR3/izkur2021html-2.htm"
PDF = "https://law.tau.ac.il/sites/law.tau.ac.il/files/media_server/law_heb/izkur/izkur2021pdf.pdf"
CACHE = os.path.join(tempfile.gettempdir(), "izkur2021.htm")
TIMEOUT_SECONDS = 60
MIN_PAGE_BYTES = 300000
MAX_FOUND = 15
RULE_RE = re.compile(r"^(\d{1,2}(?:\.\d{1,2}){0,3}(?=\.\s)|נספח [א-י](?=:))")
# The web page numbers some sub-rules differently from the printed book. Key: a number that exists only while
# the page is misnumbered; value: page number -> book number (two page numbers may belong to one rule).
RENUMBER = {
    "24.13": {"24.13": "24.12.1", "24.14": "24.12.2"},
    "32.13": {"32.2": "32.1.1", "32.3": "32.1.2", "32.4": "32.1.3", "32.5": "32.1.4", "32.6": "32.2", "32.7": "32.2.1",
              "32.8": "32.2.2", "32.9": "32.2.3", "32.10": "32.2.4", "32.11": "32.3", "32.12": "32.4", "32.13": "32.5"},
    "38.7": {"38.5": "38.4.1", "38.5.1": "38.4.2", "38.6": "38.4.2", "38.6.1": "38.4.3", "38.6.2": "38.4.4", "38.7": "38.5"},
}
NO_NETWORK = ("could not reach the official site from here. Read the rule on the web instead:\n  %s\n  %s (PDF)\n"
              "or ask the user to download the PDF and attach it." % (PAGE, PDF))


def _with_urllib():
    req = urllib.request.Request(PAGE, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=TIMEOUT_SECONDS) as r:
        return r.read()


def _with_curl():
    """python.org builds for Mac have no certificates until a setup step is run; curl uses the system's."""
    curl = shutil.which("curl")
    if not curl:
        return b""
    return subprocess.run([curl, "-sSfL", "-m", str(TIMEOUT_SECONDS), "-A", "Mozilla/5.0", PAGE],
                          stdout=subprocess.PIPE, stderr=subprocess.DEVNULL).stdout


def page_bytes():
    if os.path.exists(CACHE) and os.path.getsize(CACHE) > MIN_PAGE_BYTES:
        with open(CACHE, "rb") as fh:
            return fh.read()
    for fetch in (_with_urllib, _with_curl):
        try:
            data = fetch()
        except (OSError, ValueError):
            continue  # try the next way; a failure of both is reported below
        if len(data) > MIN_PAGE_BYTES:
            with open(CACHE, "wb") as fh:
                fh.write(data)
            return data
    raise ValueError(NO_NETWORK)


def markup(fragment):
    """HTML of one paragraph -> text that keeps bold / italic, because the rules are about them."""
    t = re.sub(r"(?i)<(/?)(b|strong)\b[^>]*>", r"⟦\1b⟧", fragment)
    t = re.sub(r"(?i)<(/?)(i|em)\b[^>]*>", r"⟦\1i⟧", t)
    t = re.sub(r"(?is)<span[^>]*text-transform:\s*uppercase[^>]*>(.*?)</span>", r"⟦sc⟧\1⟦/sc⟧", t)  # = small caps
    t = html.unescape(re.sub(r"(?s)<[^>]+>", "", t)).replace("\u00ad", "")
    t = re.sub(r"\s+", " ", t).strip()
    t = re.sub(r"⟦(b|i|sc)⟧(\s*)⟦/\1⟧", r"\2", t)
    return t.replace("⟦", "<").replace("⟧", ">")


def rules(data):
    """[(rule number, [paragraphs])] in the order of the book."""
    text = data.decode("cp1255", "replace")
    out = []
    for frag in re.findall(r"(?is)<(?:p|h[1-6])\b[^>]*>(.*?)</(?:p|h[1-6])>", text):
        t = markup(frag)
        m = RULE_RE.match(re.sub(r"</?(?:b|i|sc)>", "", t) + " ")
        if m:
            out.append((m.group(1), [t]))
        elif t and out:
            out[-1][1].append(t)
    return book_numbers(out)


def book_numbers(entries):
    """The same rules under the numbers of the printed book."""
    on_page = {n for n, _ in entries}
    table = {}
    for sign, numbers in RENUMBER.items():
        table.update(numbers if sign in on_page else {})
    out = []
    for n, paragraphs in entries:
        book = table.get(n, n)
        title = paragraphs[0] if book == n else paragraphs[0].replace(n + ".", book + ".", 1)
        if out and out[-1][0] == book:
            out[-1] = (book, out[-1][1] + [title.replace(book + ". ", "", 1)] + paragraphs[1:])
        else:
            out.append((book, [title] + paragraphs[1:]))
    return out


def main():
    args = sys.argv[1:]
    if not args:
        sys.exit(__doc__)
    book = rules(page_bytes())
    if args[0] == "--find":
        words = " ".join(args[1:])
        hits = [(n, p) for n, ps in book for p in ps if words and words in re.sub(r"</?(?:b|i|sc)>", "", p)]
        for n, p in hits[:MAX_FOUND]:
            print("[%s] %s" % (n, p[:300]))
        print("%d matches for %r" % (len(hits), words))
        return
    want = " ".join(args).strip(" .")
    found = [(n, ps) for n, ps in book if n == want or n.startswith(want + ".")]
    if not found:
        raise ValueError("no rule %s in the book; see %s" % (want, HOME))
    for _n, ps in found:
        print("\n".join(ps) + "\n")
    print("(source: %s)" % PAGE)


if __name__ == "__main__":
    run_cli(main)
