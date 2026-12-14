#!/usr/bin/env python3
"""Tests for drafts that give their sources in parentheses — run: python3 tests/test_parentheses.py"""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from workspace import Workspace, dc, etree, source  # noqa: E402
from testkit import make_docx, mark, note  # noqa: E402

A, B = "(לוי, עמ' ?)", "(כהן, 51)"
SOURCES = {"a": source(), "b": source(full="נועה כהן <b>ספר</b>[[ {page}]] (2020)", short="כהן, לעיל ה\"ש {n}[[, בעמ' {page}]]")}


class ParenthesesBecomeFootnotes(Workspace):
    def body(self, text, *removed):
        make_docx(self.draft, [text])
        seen, sites = {}, []
        for i, r in enumerate(removed):
            seen[r] = seen.get(r, 0) + 1
            sites.append({"id": str(i), "para": 0, "remove": r, "occurrence": seen[r],
                          "parts": [{"src": "b" if r == B else "a"}, "."]})
        self.run_cmd("apply", SOURCES, {"sites": sites})
        doc = etree.fromstring(dc.load_docx(self.out)["word/document.xml"])
        return dc.para_text(dc.body_paragraphs(doc)[0])

    def test_every_way_people_close_a_sentence_with_a_source(self):
        one, quoted = "משפט אחד.[^1] משפט שני.", 'נכתב "כך הוא."[^1] משפט שני.'
        for text, want in (
                ("משפט אחד %s. משפט שני.", one),
                ("משפט אחד. %s משפט שני.", one),
                ("משפט אחד. %s. משפט שני.", one),  # the parentheses got a period of their own
                ("משפט אחד%s. משפט שני.", one),
                ("משפט אחד %s.משפט שני.", one),  # no space before the next sentence
                ("משפט אחד %s", "משפט אחד[^1]"),
                ("משפט אחד. %s", "משפט אחד.[^1]"),
                ("משפט אחד. %s.", "משפט אחד.[^1]"),
                ("האם כך %s? משפט שני.", "האם כך?[^1] משפט שני."),
                ('נכתב "כך הוא" %s. משפט שני.', 'נכתב "כך הוא".[^1] משפט שני.'),
                ('נכתב "כך הוא." %s משפט שני.', quoted),
                ('נכתב "כך הוא." %s. משפט שני.', quoted)):
            with self.subTest(text=text):
                self.assertEqual(self.body(text % A, A), want)

    def test_two_sources_after_one_sentence_make_one_footnote(self):
        for text in ("משפט אחד %s %s. משפט שני.", "משפט אחד. %s %s. משפט שני.", "משפט אחד %s%s. משפט שני."):
            with self.subTest(text=text):
                self.assertEqual(self.body(text % (A, B), A, B), "משפט אחד.[^1] משפט שני.")
                self.assertIn(";", self.notes()[1])

    def test_same_parentheses_twice_in_a_paragraph(self):
        self.assertEqual(self.body("משפט אחד %s. משפט שני %s." % (A, A), A, A), "משפט אחד.[^1] משפט שני.[^2]")

    def test_ellipsis_and_decimal_numbers_are_left_alone(self):
        self.assertEqual(self.body("משפט אחד. %s... ועוד 2.5 דברים." % A, A)[-19:], "... ועוד 2.5 דברים.")

    def test_parentheses_and_word_footnotes_in_the_same_draft(self):
        make_docx(self.draft, [["משפט אחד.", mark(1), " משפט שני %s. משפט שלישי." % A, mark(2)]],
                  notes=[note(1, "כהן"), note(2, "לוי 50")])
        self.run_cmd("apply", SOURCES, {"sites": [
            {"id": "x", "fn": 1, "parts": [{"src": "b"}, "."]},
            {"id": "y", "para": 0, "remove": A, "parts": [{"src": "a"}, "."]},
            {"id": "z", "fn": 2, "parts": [{"src": "a", "page": "50"}, "."]}]})
        doc = etree.fromstring(dc.load_docx(self.out)["word/document.xml"])
        self.assertEqual(dc.para_text(dc.body_paragraphs(doc)[0]), "משפט אחד.[^1] משפט שני.[^2] משפט שלישי.[^3]")
        self.assertTrue(self.notes()[3].startswith("שם"))


class ForgottenParentheses(Workspace):
    def check(self, text, **plan):
        make_docx(self.draft, ["משפט אחד. " + text])
        return self.run_cmd("check", SOURCES, dict({"sites": [
            {"id": "a", "para": 0, "after": "משפט אחד", "parts": [{"src": "a"}, "."]}]}, **plan))

    def test_source_left_in_parentheses_at_the_end_of_a_sentence_is_pointed_out(self):
        for t in ("עוד משפט (ברק, פרשנות, 143).", "עוד משפט. (ברק, פרשנות, 143) והלאה.",
                  'עוד משפט (בג"ץ 98/69 ברגמן, פ"ד כג(1) 693).', "עוד משפט (חוק החוזים)"):
            with self.subTest(text=t):
                self.assertIn("LEFT IN PARENTHESES in P0: (", self.check(t))

    def test_nested_parentheses_are_shown_whole(self):
        self.assertIn('(בג"ץ 98/69 ברגמן, פ"ד כג(1) 693)', self.check('עוד משפט (בג"ץ 98/69 ברגמן, פ"ד כג(1) 693).'))

    def test_ordinary_parentheses_are_not_pointed_out(self):
        for t in ("עוד משפט (להלן: החוק).", "עוד משפט (ראו פרק ב).", "הוא (כך נטען) צודק.", "עוד משפט (ההדגשה שלי).",
                  "לפי סעיף 12(א).", "כך כתב ברק (1993)."):
            with self.subTest(text=t):
                self.assertNotIn("LEFT IN PARENTHESES", self.check(t))

    def test_listed_as_not_done_is_not_pointed_out_again(self):
        t = "(הפסק דין ההוא)"
        self.assertNotIn("LEFT IN PARENTHESES", self.check("עוד משפט %s." % t, not_done=[
            {"para": 0, "text": t, "why": "לא ברור", "need": "איזה פסק דין?"}]))

    def test_empty_parentheses_are_a_mark_for_a_missing_source(self):
        for m in ("()", "( )", "(?)", "(הערה)", "(הערת שוליים)", '(ה"ש)', "(מקור)", "(מקור?)"):
            with self.subTest(mark=m):
                self.assertIn("NOT HANDLED in P0: %s" % m, self.check("עוד משפט %s." % m))


if __name__ == "__main__":
    unittest.main()
