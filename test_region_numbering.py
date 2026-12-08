"""region_report._renumber_bridge_chapter: each bridge is its own chapter.

Run:  python -m unittest test_region_numbering
"""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "bridge_common"))

from docx import Document  # noqa: E402

import region_report  # noqa: E402


def _chapter(number: int = 1):
    """A bridge chapter as generate_bridge_docx writes it, the opening
    chapters and B heading included."""
    d = Document()
    d.add_heading("1. Πλαίσιο ερμηνείας αποτελεσμάτων και ορίων παρακολούθησης", level=2)
    d.add_heading("2. Συντελεστές", level=2)
    d.add_heading(region_report.B_SECTION_HEADING, level=2)
    d.add_heading(f"{number}.\tΓέφυρα Κόνιτσας (ΗΠΕ_004_ΚΟΝ)", level=3)
    d.add_heading(f"{number}.1 Πρωτογενή δεδομένα (Raw Data)", level=4)
    d.add_heading(f"{number}.1.1 Καταγραφές παραμόρφωσης", level=5)
    d.add_paragraph("Η μέγιστη τιμή ήταν 1.5 με στις 12.05.")
    h = d.add_heading("", level=5)
    h.add_run(f"{number}"); h.add_run(".4.3 Ποιότητα μετρήσεων")   # number split over runs
    return d


class RenumberTests(unittest.TestCase):
    def _texts(self, d):
        return [p.text for p in d.paragraphs]

    def test_app_chapter_becomes_chapter_seq(self):
        d = _chapter(1)
        region_report._strip_through_b_heading(d)
        region_report._renumber_bridge_chapter(d, 7, "ΗΠΕ_004_ΚΟΝ")
        self.assertEqual(self._texts(d), [
            "7.\tΓέφυρα Κόνιτσας (ΗΠΕ_004_ΚΟΝ)",
            "7.1 Πρωτογενή δεδομένα (Raw Data)",
            "7.1.1 Καταγραφές παραμόρφωσης",
            "Η μέγιστη τιμή ήταν 1.5 με στις 12.05.",
            "7.4.3 Ποιότητα μετρήσεων",
        ])
        self.assertEqual(d.paragraphs[0].style.name, "Heading 3")

    def test_chapter_made_with_another_number_is_renumbered(self):
        d = _chapter(12)
        region_report._strip_through_b_heading(d)
        region_report._renumber_bridge_chapter(d, 3, "ΗΠΕ_004_ΚΟΝ")
        self.assertEqual(self._texts(d)[:3], [
            "3.\tΓέφυρα Κόνιτσας (ΗΠΕ_004_ΚΟΝ)",
            "3.1 Πρωτογενή δεδομένα (Raw Data)",
            "3.1.1 Καταγραφές παραμόρφωσης",
        ])

    def test_opening_chapters_are_not_taken_for_the_bridge_heading(self):
        d = _chapter(1)
        region_report._strip_through_b_heading(d)
        region_report._renumber_bridge_chapter(d, 2, "X")
        self.assertNotIn("Πλαίσιο", " ".join(self._texts(d)))

    def test_heading_keeps_its_own_formatting(self):
        from docx.shared import RGBColor
        d = _chapter(1)
        region_report._strip_through_b_heading(d)
        run = d.paragraphs[0].runs[0]
        run.font.color.rgb = RGBColor(0, 0, 0)
        run.font.name = "Arial"
        region_report._renumber_bridge_chapter(d, 4, "X")
        run = d.paragraphs[0].runs[0]
        self.assertEqual(run.text, "4.\tΓέφυρα Κόνιτσας (ΗΠΕ_004_ΚΟΝ)")
        self.assertEqual(run.font.color.rgb, RGBColor(0, 0, 0))
        self.assertEqual(run.font.name, "Arial")

    def test_body_paragraph_is_never_taken_for_the_heading(self):
        d = Document()
        d.add_paragraph("1. Πρώτο σημείο του κειμένου")
        d.add_heading("1.1 Υποενότητα", level=4)
        region_report._renumber_bridge_chapter(d, 5, "X")
        self.assertEqual(d.paragraphs[0].text, "1. Πρώτο σημείο του κειμένου")
        self.assertNotEqual(d.paragraphs[0].style.name, "Heading 3")

    def test_without_the_strip_the_opening_chapters_are_left_alone(self):
        d = _chapter(1)                       # B heading not stripped
        region_report._renumber_bridge_chapter(d, 6, "X")
        texts = self._texts(d)
        self.assertEqual(texts[0], "1. Πλαίσιο ερμηνείας αποτελεσμάτων και ορίων παρακολούθησης")
        self.assertIn("6.\tΓέφυρα Κόνιτσας (ΗΠΕ_004_ΚΟΝ)", texts)

    def test_heading_without_a_name_gets_the_code(self):
        d = Document()
        d.add_heading("1.\t", level=3)
        region_report._renumber_bridge_chapter(d, 2, "ΗΠΕ_004_ΚΟΝ")
        self.assertEqual(d.paragraphs[0].text, "2.\tΗΠΕ_004_ΚΟΝ")


if __name__ == "__main__":
    unittest.main()
