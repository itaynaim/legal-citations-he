#!/usr/bin/env python3
"""Tests for the certainty report and for marks that must not be skipped — run: python3 tests/test_certainty.py"""
import os
import sys
import unittest
import zipfile
from urllib.parse import unquote

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SCRIPTS = os.path.join(ROOT, "plugins", "legal-citations-he", "skills", "legal-citations-he", "scripts")
sys.path[:0] = [SCRIPTS, os.path.dirname(os.path.abspath(__file__))]
import certainty  # noqa: E402
import docx_cite as dc  # noqa: E402
import minixml as etree  # noqa: E402
import verify_docx as vd  # noqa: E402
from testkit import make_docx, mark, note  # noqa: E402
from workspace import FULL, SHORT, Workspace, source  # noqa: E402

LAW = {"full": "ס' {section} לחוק השמות, התשט\"ז–1956", "short": "ס' {section} לחוק השמות", "ibid": None}
CHECKED = {"basis": "file", "evidence": "לוי.pdf, עמ' 45"}


class LevelIsComputedFromEvidence(Workspace):
    def one(self, src, cite=None, site=None):
        make_docx(self.draft, ["משפט אחד."])
        part = dict({"src": "levi"}, **(cite or {}))
        plan = {"sites": [dict({"id": "a", "para": 0, "after": "משפט אחד", "parts": [part, "."]}, **(site or {}))]}
        return self.levels({"levi": src}, plan)[1]

    def test_source_and_page_read_in_an_attached_file_are_high(self):
        level, why = self.one(source(**CHECKED), {"page": "51", "basis": "file", "evidence": "לוי.pdf, עמ' 51"})
        self.assertEqual(level, "high")
        self.assertIn("לוי.pdf, עמ' 51", why)

    def test_details_that_only_the_draft_gives_are_medium(self):
        self.assertEqual(self.one(source(basis="draft"))[0], "medium")

    def test_source_with_no_declared_basis_is_not_high(self):
        self.assertEqual(self.one(source())[0], "medium")

    def test_checked_source_with_unchecked_page_is_medium(self):
        level, why = self.one(source(**CHECKED), {"page": "51"})
        self.assertEqual(level, "medium")
        self.assertIn("51", why)

    def test_basis_without_evidence_does_not_count(self):
        self.assertEqual(self.one(source(basis="file"))[0], "medium")

    def test_web_basis_needs_an_address(self):
        self.assertEqual(self.one(source(basis="web", evidence="גוגל"))[0], "medium")
        self.assertEqual(self.one(source(basis="web", evidence="https://example.org/levi"))[0], "high")

    def test_yellow_item_is_low_even_when_the_source_was_checked(self):
        level, why = self.one(source(**CHECKED), {"page": "<hl>[לאמת עמוד]</hl>"})
        self.assertEqual(level, "low")
        self.assertIn("להשלים: עמוד", why)

    def test_declared_doubt_is_low(self):
        level, why = self.one(source(**CHECKED), site={"doubt": "יש שני מאמרים של לוי"})
        self.assertEqual(level, "low")
        self.assertIn("שני מאמרים", why)

    def test_search_results_are_low_and_must_be_yellow_in_the_paper(self):
        with self.assertRaisesRegex(ValueError, "<hl>"):
            self.one(source(basis="search"))
        src = dict(source(basis="search"), full=FULL.replace("ד 45", "<hl>ד 45</hl>"))
        self.assertEqual(self.one(src)[0], "low")

    def test_wikipedia_alone_is_not_high(self):
        self.assertEqual(self.one(source(basis="web", evidence="https://he.wikipedia.org/wiki/x"))[0], "medium")

    def test_unknown_basis_is_an_error(self):
        with self.assertRaisesRegex(ValueError, "basis"):
            self.one(source(basis="memory", evidence="זכור לי"))

    def test_section_of_a_checked_law_needs_no_evidence_of_its_own(self):
        make_docx(self.draft, ["משפט אחד."])
        plan = {"sites": [{"id": "a", "para": 0, "after": "משפט אחד", "parts": [{"src": "law", "section": "2"}, "."]}]}
        law = dict(LAW, basis="web", evidence="https://example.org/law")
        self.assertEqual(self.levels({"law": law}, plan)[1][0], "high")

    def test_note_is_as_certain_as_its_weakest_citation(self):
        make_docx(self.draft, ["משפט אחד."])
        plan = {"sites": [{"id": "a", "para": 0, "after": "משפט אחד",
                           "parts": [{"src": "levi"}, "; ", {"src": "law", "section": "2"}, "."]}]}
        self.assertEqual(self.levels({"levi": source(**CHECKED), "law": LAW}, plan)[1][0], "medium")

    def test_doubt_about_one_place_survives_merging(self):
        make_docx(self.draft, ["חלק א וחלק ב."])
        src = source(**CHECKED)
        plan = {"sites": [{"id": "a", "para": 0, "after": "חלק א", "parts": [{"src": "levi"}, "."]},
                          {"id": "b", "para": 0, "after": "חלק ב", "parts": [{"src": "law", "section": "1"}, "."],
                           "doubt": "לא בטוח שזה החוק"}]}
        self.assertEqual(self.levels({"levi": src, "law": dict(LAW, **CHECKED)}, plan)[1][0], "low")


class NotDone(Workspace):
    def test_footnote_that_was_not_understood_stays_as_written_in_yellow(self):
        make_docx(self.draft, [["משפט אחד.", mark(1), " משפט שני.", mark(2)]],
                  notes=[note(1, "לוי 45"), note(2, "לשאול את נועה")])
        plan = {"sites": [{"id": "a", "fn": 1, "parts": [{"src": "levi"}, "."]}],
                "not_done": [{"fn": 2, "why": "זו תזכורת ולא מקור", "need": "איזה מקור התכוונת?"}]}
        rows = self.rows({"levi": source(**CHECKED)}, plan)
        self.assertTrue(self.notes()[2].startswith("לשאול את נועה"))
        with zipfile.ZipFile(self.out) as z:
            self.assertIn(b"highlight", z.read("word/footnotes.xml"))
        text = self.report_text()
        for expected in ("לשאול את נועה", "זו תזכורת ולא מקור", "איזה מקור התכוונת?"):
            self.assertIn(expected, text)
        self.assertEqual([r.number for r in rows], [1])  # not graded, only listed as not done

    def test_verifier_does_not_ask_for_a_period_in_a_note_that_was_left_as_is(self):
        make_docx(self.draft, [["משפט אחד.", mark(1), " משפט שני.", mark(2)]],
                  notes=[note(1, "לוי 45"), note(2, "לשאול את נועה")])
        self.run_cmd("apply", {"levi": source(**CHECKED)}, {
            "sites": [{"id": "a", "fn": 1, "parts": [{"src": "levi"}, "."]}],
            "not_done": [{"fn": 2, "why": "x", "need": "y"}]})
        parts = dc.load_docx(self.out)
        _, warnings = vd.check_notes(etree.fromstring(parts["word/document.xml"]), etree.fromstring(parts["word/footnotes.xml"]))
        self.assertFalse([x for x in warnings if "period" in x])
        self.assertTrue([x for x in warnings if "footnote 2" in x and "yellow" in x])

    def test_place_in_the_text_is_listed_and_the_text_is_untouched(self):
        make_docx(self.draft, ["משפט אחד. יש הטוענים אחרת [חסר מקור]."])
        plan = {"sites": [{"id": "a", "para": 0, "after": "משפט אחד", "parts": [{"src": "levi"}, "."]}],
                "not_done": [{"para": 0, "text": "[חסר מקור]", "why": "אין הפניה", "need": "שם של מקור"}]}
        self.run_cmd("apply", {"levi": source(**CHECKED)}, plan)
        body = etree.fromstring(dc.load_docx(self.out)["word/document.xml"])
        self.assertIn("[חסר מקור]", dc.para_text(dc.body_paragraphs(body)[0]))
        self.assertIn("יש הטוענים אחרת", self.report_text())

    def test_not_done_text_that_is_not_in_the_paragraph_is_an_error(self):
        make_docx(self.draft, ["משפט אחד."])
        with self.assertRaisesRegex(ValueError, "not_done"):
            self.run_cmd("check", {"levi": source()}, {
                "sites": [{"id": "a", "para": 0, "after": "משפט אחד", "parts": [{"src": "levi"}, "."]}],
                "not_done": [{"para": 0, "text": "[חסר מקור]", "why": "x", "need": "y"}]})

    def test_not_done_must_say_why_and_what_is_needed(self):
        make_docx(self.draft, ["משפט אחד [חסר מקור]."])
        with self.assertRaisesRegex(ValueError, "need"):
            self.run_cmd("check", {}, {"sites": [], "not_done": [{"para": 0, "text": "[חסר מקור]", "why": "x"}]})

    def test_footnote_cannot_be_both_done_and_not_done(self):
        make_docx(self.draft, [["משפט אחד.", mark(1)]], notes=[note(1, "לוי 45")])
        with self.assertRaisesRegex(ValueError, "footnote 1"):
            self.run_cmd("check", {"levi": source()}, {
                "sites": [{"id": "a", "fn": 1, "parts": [{"src": "levi"}, "."]}],
                "not_done": [{"fn": 1, "why": "x", "need": "y"}]})


class ForgottenMarks(Workspace):
    MARKS = ["[חסר מקור]", "[לאמת עמוד]", "(לאמת)", "(להוסיף הערה)", "(לוי, עמ' ?)", "(לוי, עמ' ___)", "[מקור?]"]

    def check(self, text, plan_extra=None, site=None):
        make_docx(self.draft, ["משפט אחד. " + text])
        site = site or {"id": "a", "para": 0, "after": "משפט אחד", "parts": [{"src": "levi"}, "."]}
        return self.run_cmd("check", {"levi": source()}, dict({"sites": [site]}, **(plan_extra or {})))

    def test_every_mark_left_in_the_text_is_reported(self):
        for m in self.MARKS:
            with self.subTest(mark=m):
                self.assertIn("NOT HANDLED", self.check("עוד משפט %s." % m))

    def test_mark_that_a_site_removes_is_handled(self):
        site = {"id": "a", "para": 0, "remove": "(לוי, עמ' ?)", "parts": [{"src": "levi"}, "."]}
        self.assertNotIn("NOT HANDLED", self.check("עוד משפט (לוי, עמ' ?).", site=site))

    def test_mark_listed_as_not_done_is_handled(self):
        extra = {"not_done": [{"para": 0, "text": "[חסר מקור]", "why": "x", "need": "y"}]}
        self.assertNotIn("NOT HANDLED", self.check("עוד משפט [חסר מקור].", extra))

    def test_ordinary_text_is_not_a_mark(self):
        for t in ("האם זה נכון (ראו פרק ב)?", "הוא ביקש לאמת את הטענה", "[ההדגשה הוספה]", "בעמ' 12 נאמר?"):
            with self.subTest(text=t):
                self.assertNotIn("NOT HANDLED", self.check(t))


class ReportFile(Workspace):
    def build(self):
        make_docx(self.draft, ["משפט אחד. משפט שני. משפט שלישי [חסר מקור]."])
        plan = {"sites": [
            {"id": "a", "para": 0, "after": "משפט אחד", "parts": [{"src": "levi"}, "."]},
            {"id": "b", "para": 0, "after": "משפט שני", "parts": [{"src": "levi", "page": "<hl>[לאמת עמוד]</hl>"}, "."]}],
            "not_done": [{"para": 0, "text": "[חסר מקור]", "why": "אין הפניה", "need": "שם של מקור"}]}
        return self.run_cmd("apply", {"levi": source(**CHECKED)}, plan)

    def test_report_is_written_next_to_the_output_and_counts_are_printed(self):
        screen = self.build()
        self.assertTrue(os.path.exists(self.report))
        self.assertIn("CERTAINTY: high 1 [1], medium 0, low 1 [2], not done 1", screen)

    def test_what_needs_the_author_comes_first(self):
        self.build()
        text = self.report_text()
        order = [text.rindex(h) for h in ("לא בוצע", "ודאות נמוכה", "ודאות גבוהה")]
        self.assertEqual(order, sorted(order))

    def test_each_row_shows_only_the_sentence_of_its_own_footnote(self):
        make_docx(self.draft, ["משפט אחד. לפי Roe v. Wade נפסק 2.5 אחרת. משפט אחרון."])
        plan = {"sites": [{"id": c, "para": 0, "after": s, "parts": [{"src": "levi"}, "."]}
                          for c, s in (("a", "משפט אחד"), ("b", "נפסק 2.5 אחרת"), ("c", "משפט אחרון"))]}
        places = [r.place for r in self.rows({"levi": source(**CHECKED)}, plan)]
        self.assertEqual(places[0], "משפט אחד.")
        self.assertTrue(places[1].endswith("נפסק 2.5 אחרת."), places[1])
        self.assertEqual(places[2], "משפט אחרון.")

    def test_quotation_that_closes_after_the_period_stays_with_its_sentence(self):
        self.assertEqual(certainty.sentence_around('נאמר "כך הוא." ועוד משפט.', 12, 14), 'נאמר "כך הוא."')

    def test_missing_details_are_listed_once_in_one_line(self):
        make_docx(self.draft, ["משפט אחד."])
        src = {"full": "ברק <b>פרשנות</b> <hl>[לאמת כרך]</hl> <hl>[לאמת עמוד]</hl> (<hl>[לאמת שנה]</hl>)", "short": SHORT}
        rows = self.rows({"barak": src}, {"sites": [{"id": "a", "para": 0, "after": "משפט אחד", "parts": [{"src": "barak"}, "."]}]})
        self.assertIn("להשלים: כרך, עמוד, שנה", rows[0].reasons)

    def test_report_says_what_it_does_not_check(self):
        self.build()
        self.assertIn("לא בודק", self.report_text())

    def test_address_is_shown_as_a_clickable_site_name(self):
        make_docx(self.draft, ["משפט אחד."])
        src = source(basis="web", evidence="https://www.example.org/a/b?x=1&y=2, עמ' 3")
        self.run_cmd("apply", {"levi": src}, {"sites": [{"id": "a", "para": 0, "after": "משפט אחד", "parts": [{"src": "levi"}, "."]}]})
        with zipfile.ZipFile(self.report) as z:
            doc = etree.fromstring(z.read("word/document.xml"))
        links = list(doc.iter(dc.W + "fldSimple"))
        self.assertEqual(len(links), 1)
        self.assertEqual(links[0].get(dc.W + "instr"), 'HYPERLINK "https://www.example.org/a/b?x=1&y=2"')
        shown = "".join(x.text or "" for x in links[0].iter(dc.W + "t"))
        self.assertIn("example.org", shown)
        self.assertNotIn("/a/b", shown)
        self.assertIn("עמ' 3", self.report_text())

    def test_address_with_hebrew_and_quotation_marks_is_not_cut(self):
        make_docx(self.draft, ["משפט אחד."])
        src = source(basis="web", evidence='https://he.example.org/wiki/בג"ץ_קול_העם (תאריך); https://b.example.org/%D7%90.')
        self.run_cmd("apply", {"levi": src}, {"sites": [{"id": "a", "para": 0, "after": "משפט אחד", "parts": [{"src": "levi"}, "."]}]})
        with zipfile.ZipFile(self.report) as z:
            doc = etree.fromstring(z.read("word/document.xml"))
        found = [x.get(dc.W + "instr")[len('HYPERLINK "'):-1] for x in doc.iter(dc.W + "fldSimple")]
        self.assertEqual(unquote(found[0]), 'https://he.example.org/wiki/בג"ץ_קול_העם')
        self.assertTrue(found[0].isascii() and '"' not in found[0], found[0])
        self.assertEqual(found[1], "https://b.example.org/%D7%90")

    def test_address_inside_the_footnote_itself_is_shown_in_full(self):
        make_docx(self.draft, ["משפט אחד."])
        src = {"full": "נועה כהן \"כותרת\" <b>אתר</b> (1.2.2024) <L>https://www.example.org/a/b</L>", "short": "כהן, לעיל ה\"ש {n}"}
        self.run_cmd("apply", {"cohen": src}, {"sites": [{"id": "a", "para": 0, "after": "משפט אחד", "parts": [{"src": "cohen"}, "."]}]})
        self.assertIn("https://www.example.org/a/b", self.report_text())

    def test_report_is_a_right_to_left_word_file(self):
        self.build()
        parts = dc.load_docx(self.report)  # opens with the same strict reader as any draft
        self.assertIn(b"<w:bidiVisual/>", parts["word/document.xml"])
        self.assertIn(b"<w:bidi/>", parts["word/document.xml"])

    def test_paper_itself_is_the_same_with_or_without_evidence(self):
        self.build()
        with_evidence = self.notes()
        self.assertNotIn("לוי.pdf", " ".join(with_evidence.values()))


if __name__ == "__main__":
    unittest.main()
