"""sentences.py — where a sentence of a Hebrew legal paper begins and ends.

Shared by the engine (where a footnote mark goes) and by the certainty report (which sentence it shows).
"""
import re

LATIN_RE = re.compile(r"[A-Za-z\u00C0-\u024F]")
MARK_RE = re.compile(r"\[\^[\d*]+\]")
LONGEST_EXCERPT = 160
BLANK_RE = re.compile(r"(?:[\s(]|מקור)$")  # "(page ?)": the author's blank, not a question
SENTENCE_END = ".?!"
TRAILING_CLOSERS = "\"'”״)]"
NOT_SENTENCE_END = {"art", "no", "v", "vs", "ltd", "inc", "co", "cmt", "pt", "para", "paras", "pp", "p", "ed", "eds",
                    "al", "cf", "sec", "ch", "vol", "rev", "eg", "ie", "st", "dr", "mr", "ms"}


def parentheses(text):
    """[(start, end)] of the outermost parentheses, so that "(... פ"ד כג(1) 693)" is one."""
    out, depth, start = [], 0, 0
    for i, c in enumerate(text):
        if c == "(":
            start = i if depth == 0 else start
            depth += 1
        elif c == ")" and depth:
            depth -= 1
            if depth == 0:
                out.append((start, i + 1))
    return out


def is_terminator(text, mask, i, boundaries=()):
    """True when text[i] ends a sentence: . ? ! followed by whitespace / end / a removed range.

    `boundaries` are positions where a footnote mark sits (or is being anchored): a period directly
    followed by a mark ends a sentence even when the author left no space before the next one.
    The same goes for a period that follows a removed citation: "word (cite).Next"."""
    n = len(text)
    if mask[i] or text[i] not in SENTENCE_END:
        return False
    if text[i:i + 2] == "?)" and BLANK_RE.search(text[:i]):
        return False
    k = i + 1
    while k < n and text[k] in TRAILING_CLOSERS and not mask[k]:
        k += 1
    while k < n and mask[k]:
        k += 1
    closes_citation = i > 0 and mask[i - 1] and k < n and not text[k].isdigit() and text[k] not in SENTENCE_END
    if k < n and not text[k].isspace() and k not in boundaries and not closes_citation:
        return False
    if text[i] == ".":
        j = i - 1
        tok = []
        while j >= 0 and LATIN_RE.match(text[j]):
            tok.append(text[j])
            j -= 1
        word = "".join(reversed(tok)).lower()
        if word and (len(word) == 1 or word in NOT_SENTENCE_END):
            return False  # initials and abbreviations such as "art." or "F."
    return True


def sentence_span(text, start, end):
    """(left, right) of the sentence that holds text[start:end]. A period inside parentheses, as in "(82 Geo. Rev.)", ends nothing."""
    inside = parentheses(text)
    mask = [False] * len(text)
    for m in MARK_RE.finditer(text):
        mask[m.start():m.end()] = [True] * (m.end() - m.start())
    ends = []
    for i in range(len(text)):
        if text[i] == "\n":
            ends.append(i + 1)
        elif is_terminator(text, mask, i):
            k = i + 1
            while k < len(text) and text[k] in TRAILING_CLOSERS:
                k += 1
            if not any(s < i and k < e for s, e in inside):
                ends.append(k)
    return max([e for e in ends if e <= start], default=0), min([e for e in ends if e >= end], default=len(text))


def sentence_around(text, start, end, without=()):
    """The sentence that holds text[start:end], cut to a readable length; without footnote marks and the `without` spans."""
    left, right = sentence_span(text, start, end)
    s, at = "", left
    for a, b in sorted(x for x in without if left <= x[0] and x[1] <= right):
        s, at = s + text[at:a].rstrip(), b
    s = MARK_RE.sub("", s + text[at:right]).strip()
    return s if len(s) <= LONGEST_EXCERPT else "…" + s[2 - LONGEST_EXCERPT:]
