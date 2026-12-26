from datetime import date
from io import BytesIO
import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from pypdf import PdfReader
from examples.demo import demo
from scripts.labels import read_records, make_pdf


class TestLabels(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.file = Path(tmp.name) / "input.xlsx"
        self.book = demo()
        self.sheet = self.book.active

    def records(self, sheet=None):
        self.book.save(self.file)
        return read_records(self.file, sheet)

    def render(self, copies=4):
        data = make_pdf(self.records(), copies, os.getenv("LABEL_FONT"))
        return PdfReader(BytesIO(data)).pages

    def test_a4(self):
        pages = self.render()
        self.assertEqual(len(pages), 1)
        page = pages[0]
        self.assertAlmostEqual(float(page.mediabox.width) * 25.4 / 72, 210, places=3)
        self.assertAlmostEqual(float(page.mediabox.height) * 25.4 / 72, 297, places=3)
        self.assertEqual(page.get_contents().get_data().count(b" l S"), 8)
        text = page.extract_text()
        for i in range(1, 5):
            self.assertEqual(text.count(f"DEMO-{i:03}"), 4)

    def test_continuation(self):
        self.sheet.append([5, "New", "2g", "EXTRA", "01/2026", "01/2027", "3 pcs"])
        pages = self.render()
        self.assertEqual(len(pages), 2)
        self.assertEqual(pages[1].extract_text().count("EXTRA"), 4)
        self.assertNotIn("DEMO-", pages[1].extract_text())

    def test_long_name(self):
        self.sheet["B2"] = "North Orchard Special Edition Fragrance Sample Blend"
        self.assertEqual(self.render(1)[0].extract_text().count("North"), 1)
        self.sheet["B2"] = "X" * 120
        with self.assertRaisesRegex(ValueError, "文字过长"):
            self.render()

    def test_batch_and_date(self):
        self.sheet["D2"] = 17
        self.sheet["D2"].number_format = "000000"
        self.sheet["D3"] = "000039"
        self.sheet["E2"] = date(2025, 8, 20)
        rows = self.records()
        self.assertEqual(rows[0][2:4], ("Batch No.: 000017", "MFG DATE: 08/2025"))
        self.assertEqual(rows[1][2], "Batch No.: 000039")

    def test_missing_or_uncertain(self):
        for value in (None, "=1+1", "18/2025"):
            with self.subTest(value=value):
                self.sheet["E2"] = value
                with self.assertRaisesRegex(ValueError, "E2"):
                    self.records()

    def test_sheet_choice(self):
        self.book.create_sheet("Other")
        with self.assertRaisesRegex(ValueError, "sheet"):
            self.records()
        self.assertEqual(len(self.records("Samples")), 4)


if __name__ == "__main__":
    unittest.main()
