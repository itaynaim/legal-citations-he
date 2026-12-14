#!/usr/bin/env python3
"""Tests for the report the author approves before any footnote is written — run: python3 tests/test_review.py"""
import contextlib
import io
import json
import os
import sys
import unittest
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from workspace import Workspace, dc, etree  # noqa: E402
from testkit import make_docx, mark, note  # noqa: E402
import review  # noqa: E402


def found(places):
    return [(p.kind, p.written) for p in places]


class Scan(Workspace):
    def scan(self, paragraphs, notes=None):
        make_docx(self.draft, paragraphs, notes=notes)
        return review.scan(dc.load_docx(self.draft))

    def test_footnotes_parentheses_and_marks_are_listed_in_the_order_of_the_text(self):
        places, _ = self.scan([["משפט אחד (לוי, עמ' ?). משפט שני.", mark(1), " משפט שלישי [חסר מקור]. משפט רביעי ()."]],
                              [note(1, "כהן 51")])
        self.assertEqual(found(places), [("parentheses", "(לוי, עמ' ?)"), ("footnote", "כהן 51"),
                                         ("mark", "[חסר מקור]"), ("mark", "()")])
        self.assertEqual([p.number for p in places], [1, 2, 3, 4])
        self.assertEqual(places[0].sentence, "משפט אחד.")  # the mark itself is shown next to it
        self.assertEqual(places[2].sentence, "משפט שלישי.")
        self.assertEqual((places[1].fn, places[1].para), (1, 0))

    def test_mark_inside_listed_parentheses_is_not_listed_twice(self):
        places, _ = self.scan(["משפט אחד (לוי, עמ' ?)."])
        self.assertEqual(len(places), 1)

    def test_period_inside_parentheses_does_not_cut_the_sentence(self):
        places, _ = self.scan(['משפט אחד. משפט שני (Calo, 82 Geo. Wash. L. Rev. 995 (2014). לאמת פרטים), והמשכו (לוי. לבדוק עמ\' ?). משפט שלישי.'])
        self.assertEqual([p.sentence for p in places], ["משפט שני, והמשכו."] * 2)

    def test_sentence_that_stands_whole_inside_parentheses(self):
        places, _ = self.scan(["משפט אחד. (משפט שני. משפט שלישי.) משפט רביעי (לוי, עמ' ?)."])
        self.assertEqual(places[-1].sentence, "משפט רביעי.")

    def test_source_in_the_middle_of_a_sentence_is_listed(self):
        places, _ = self.scan(["כפי שכתב ברק (פרשנות במשפט, עמ' 143) הדבר ברור. הוא (כך נטען) צודק (להלן: הטענה)."])
        self.assertEqual(found(places), [("parentheses", "(פרשנות במשפט, עמ' 143)")])

    def test_quotation_with_no_source_is_reported_separately(self):
        places, quotes = self.scan(['הוא כתב "הדבר הזה ברור לכל מי שקרא את החוק" והמשיך. אחר כתב "הדבר ברור לכל מי שקרא את פסק הדין" (לוי).',
                                    'לפי פ"ד כרך ז ולפי ע"א אחר אין בכך קושי.'])
        self.assertEqual([p for p, _ in quotes], [0])
        self.assertIn("שקרא את החוק", quotes[0][1])
        self.assertEqual(len(places), 1)

    def test_draft_with_nothing_marked(self):
        places, quotes = self.scan(["משפט אחד."])
        self.assertEqual((places, quotes), ([], []))


class BeforeWork(Workspace):
    PLAN = {"sources": {"levi": {"name": "אלון לוי, זמן ומקום", "file": "לוי.pdf", "missing": "עמוד"},
                        "cohen": {"name": "נועה כהן, ספר"}},
            "places": [{"n": 1, "src": ["levi"], "todo": "אחפש את העמוד בקובץ"}, {"n": 2, "src": ["cohen"]},
                       {"n": 3, "ask": "מי טוען את זה?"}, {"n": 4, "keep": "חלק מהמשפט"}],
            "unmarked": [{"para": 0, "text": "משפט חמישי", "why": "קביעה עובדתית"}]}

    def setUp(self):
        super().setUp()
        self.before = os.path.join(self.dir, "עבודה - לפני עבודה.docx")
        make_docx(self.draft, [["משפט אחד (לוי, עמ' ?). משפט שני.", mark(1),
                                " משפט שלישי [חסר מקור]. משפט רביעי (ברגמן). משפט חמישי."]], notes=[note(1, "כהן 51")])

    def run_report(self, plan):
        path = os.path.join(self.dir, "review.json")
        with open(path, "w", encoding="utf-8") as fh:
            json.dump(plan, fh, ensure_ascii=False)
        screen, old = io.StringIO(), sys.argv
        sys.argv = ["review.py", "report", self.draft, "--review", path, "--out", self.before]
        try:
            with contextlib.redirect_stdout(screen):
                review.main()
        finally:
            sys.argv = old
        return screen.getvalue()

    def text(self):
        with zipfile.ZipFile(self.before) as z:
            doc = etree.fromstring(z.read("word/document.xml"))
        shown = "\n".join(dc.para_text(p) for p in doc.iter(dc.W + "p"))
        return shown.replace("\u200f", "")  # the engine adds invisible direction marks, also inside "לוי.pdf"

    def test_report_holds_places_sources_questions_and_unmarked_sentences(self):
        screen = self.run_report(self.PLAN)
        text = self.text()
        for expected in ("אלון לוי, זמן ומקום", "לוי.pdf", "אחפש את העמוד בקובץ", "מי טוען את זה?", "חלק מהמשפט",
                         "משפט חמישי", "קביעה עובדתית", "כהן 51"):
            self.assertIn(expected, text)
        self.assertIn("REVIEW: 4 places = 2 to write + 1 waiting for an answer + 1 to keep; 1 questions; 2 sources, 1 with a file", screen)

    def test_unmarked_sentences_continue_the_numbers_so_the_author_can_answer_by_number(self):
        screen = self.run_report(self.PLAN)
        self.assertIn("5\nמשפט חמישי\nקביעה עובדתית", self.text())
        self.assertIn("1 sentences with no mark [5]", screen)

    def test_questions_come_before_everything_else(self):
        self.run_report(self.PLAN)
        text = self.text()
        self.assertLess(text.index("מי טוען את זה?"), text.index("אחפש את העמוד בקובץ"))

    def test_forgotten_place_is_an_error(self):
        with self.assertRaisesRegex(ValueError, r"3 .*\[חסר מקור\]"):
            self.run_report(dict(self.PLAN, places=[p for p in self.PLAN["places"] if p["n"] != 3]))

    def test_place_must_say_exactly_one_thing(self):
        for bad in ({"n": 3}, {"n": 3, "src": ["levi"], "keep": "x"}, {"n": 3, "src": []}):
            with self.subTest(place=bad), self.assertRaisesRegex(ValueError, "place 3"):
                self.run_report(dict(self.PLAN, places=[p if p["n"] != 3 else bad for p in self.PLAN["places"]]))

    def test_identified_source_may_still_carry_a_question(self):
        plan = dict(self.PLAN, places=[p if p["n"] != 3 else {"n": 3, "src": ["levi"], "ask": "התכוונתם ללוי?"}
                                       for p in self.PLAN["places"]])
        self.assertIn("4 places = 3 to write + 0 waiting for an answer + 1 to keep; 1 questions", self.run_report(plan))
        self.assertIn("מחכים לתשובה שלכם\n0", self.text())

    def test_unknown_source_or_number_is_an_error(self):
        with self.assertRaisesRegex(ValueError, "nobody"):
            self.run_report(dict(self.PLAN, places=self.PLAN["places"][:3] + [{"n": 4, "src": ["nobody"]}]))
        with self.assertRaisesRegex(ValueError, "9"):
            self.run_report(dict(self.PLAN, places=self.PLAN["places"] + [{"n": 9, "keep": "x"}]))

    def test_unmarked_sentence_must_be_in_the_text(self):
        with self.assertRaisesRegex(ValueError, "unmarked"):
            self.run_report(dict(self.PLAN, unmarked=[{"para": 0, "text": "אין כזה", "why": "x"}]))

    def test_draft_itself_is_never_changed(self):
        with open(self.draft, "rb") as fh:
            before = fh.read()
        self.run_report(self.PLAN)
        with open(self.draft, "rb") as fh:
            self.assertEqual(fh.read(), before)


if __name__ == "__main__":
    unittest.main()
