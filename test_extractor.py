import tempfile
import unittest
from pathlib import Path
from docx import Document

from extractor import normalize_number, validate_record, extract_document, extract_table
from narrative import parse_narrative, looks_like_record
from main import run


ROOT = Path(__file__).parent


class ExtractorTests(unittest.TestCase):
    def test_number_formats(self):
        for value in ["1,234.56", "1.234,56"]:
            self.assertEqual(normalize_number(value), "1234.56")
        self.assertEqual(normalize_number("2,5"), "2.5")
        self.assertEqual(normalize_number("1,234,567"), "1234567")

    def test_uncertain_numbers(self):
        for value in ["1,234", "1.234", "1,2,3", "abc", "-2"]:
            with self.assertRaises(ValueError):
                normalize_number(value)

    def test_invalid_record(self):
        values = {"hs_code": "12345", "description": "Demo",
                  "quantity": "1", "value": "5", "currency": "USD"}
        record, review = validate_record(values, "D1")
        self.assertIsNone(record)
        self.assertIn("six digits", review[1])

    def test_missing_field(self):
        record, review = validate_record({"hs_code": "123456"}, "D1")
        self.assertIsNone(record)
        self.assertIn("Missing", review[1])

    def test_docx_header_mapping(self):
        records, reviews = extract_document(ROOT / "samples/sample_b.docx", "D2")
        self.assertEqual(len(records), 2)
        self.assertEqual(len(reviews), 1)
        self.assertEqual(records[0]["hs_code"], "070809")
        self.assertEqual(records[0]["value"], "1234.56")
        self.assertIn("ambiguous", reviews[0][1])

    def test_pdf_label_mapping(self):
        records, reviews = extract_document(ROOT / "samples/sample_c.pdf", "D3")
        self.assertEqual(len(records), 1)
        self.assertEqual(records[0]["hs_code"], "161718")
        self.assertIn("currency", reviews[0][1])

    def test_docx_labeled_paragraphs(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "labeled.docx"
            doc = Document()
            for line in ("Product: Demo", "CCY: EUR", "Qty: 4",
                         "Tariff Code: 012345", "Amount: 5,50"):
                doc.add_paragraph(line)
            doc.save(path)
            records, reviews = extract_document(path, "D1")
            self.assertEqual(len(records), 1)
            self.assertEqual(reviews, [])
            self.assertEqual(records[0]["hs_code"], "012345")
            self.assertEqual(records[0]["value"], "5.50")

    def test_narrative_docx(self):
        records, reviews = extract_document(ROOT / "samples/sample_d.docx", "D4")
        self.assertEqual([r["hs_code"] for r in records], ["222324", "252627"])
        self.assertEqual(records[1]["value"], "350.25")
        self.assertEqual(len(reviews), 1)
        self.assertIn("Unrecognized narrative", reviews[0][1])

    def test_wrapped_pdf_narrative(self):
        records, reviews = extract_document(ROOT / "samples/sample_e.pdf", "D5")
        self.assertEqual(len(records), 1)
        self.assertEqual(records[0]["quantity"], "15")
        self.assertEqual(records[0]["source"], "D5:P1:L3-4")
        self.assertEqual(len(reviews), 1)
        self.assertIn("ambiguous", reviews[0][1])

    def test_rule_reuse(self):
        values = parse_narrative(
            "The supplier imported 9 units of Other Product (HS code 012345) "
            "with a declared value of EUR 45.50."
        )
        self.assertEqual(values["description"], "Other Product")
        self.assertEqual(values["quantity"], "9")

    def test_incomplete_narrative(self):
        self.assertIsNone(parse_narrative(
            "The company exported 20 units of Demo Product without a confirmed value."
        ))

    def test_label_boundaries(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "boundary.docx"
            doc = Document()
            doc.add_paragraph("HS Code: 012345")
            doc.add_paragraph("Product: First item")
            doc.add_paragraph("Another shipment is described below.")
            doc.add_paragraph("Quantity: 4")
            doc.add_paragraph("Amount: 50.00")
            doc.add_paragraph("Currency: USD")
            doc.save(path)
            records, reviews = extract_document(path, "D1")
            self.assertEqual(records, [])
            self.assertGreaterEqual(len(reviews), 2)

    def test_repeated_table_header(self):
        headings = ["Product", "HS Code", "Qty", "Amount", "CCY"]
        rows = [headings, ["Demo", "012345", "2", "25.00", "USD"],
                headings, ["Other", "654321", "5", "30.00", "EUR"]]
        records, reviews = [], []
        extract_table(rows, "D1:T1", records, reviews)
        self.assertEqual(len(records), 2)
        self.assertEqual(reviews, [])

    def test_mixed_pdf(self):
        try:
            from reportlab.pdfgen import canvas
            from reportlab.platypus import Table, TableStyle
            from reportlab.lib import colors
        except ImportError:
            self.skipTest("Install requirements-dev.txt for PDF fixture generation")
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "mixed.pdf"
            pdf = canvas.Canvas(str(path))
            table = Table([
                ["HS Code", "Product", "Quantity", "Value", "Currency"],
                ["012345", "Table Product", "3", "25.00", "USD"],
            ])
            table.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 1, colors.black)]))
            table.wrapOn(pdf, 500, 500)
            table.drawOn(pdf, 72, 650)
            pdf.drawString(72, 600, "The supplier shipped 9 units of Narrative Product (HS code 654321)")
            pdf.drawString(72, 584, "with a declared value of EUR 45.50.")
            pdf.save()
            records, reviews = extract_document(path, "D1")
            self.assertEqual([r["hs_code"] for r in records], ["012345", "654321"])
            self.assertEqual(reviews, [])

    def test_review_signals(self):
        for text in ("Product X: 2 pcs, $50.", "Demo item — 12kg",
                     "Charge: 50 EUR", "Charge: VND 50000",
                     "Total: € 25", "Qty = 5"):
            with self.subTest(text=text):
                self.assertTrue(looks_like_record(text))
        for text in ("Fictional demonstration document. Not real trade data.",
                     "Sample A - goods table", "Report prepared on 2026-12-30"):
            with self.subTest(text=text):
                self.assertFalse(looks_like_record(text))

    def test_unknown_docx_records_are_flagged(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "unknown.docx"
            doc = Document()
            doc.add_paragraph("Fictional demonstration document.")
            doc.add_paragraph(
                "The supplier shipped 9 units of Widget (HS code 123456) "
                "with a declared value of EUR 45.50."
            )
            doc.add_paragraph("Product X: 2 pcs, $50.")
            doc.add_paragraph("Product Y: 350 EUR.")
            doc.save(path)
            records, reviews = extract_document(path, "D1")
            self.assertEqual([r["hs_code"] for r in records], ["123456"])
            self.assertEqual([r[0] for r in reviews], ["D1:L3-3", "D1:L4-4"])
            self.assertTrue(all("Unrecognized narrative" in r[1] for r in reviews))

    def test_unknown_pdf_record_before_known_narrative(self):
        try:
            from reportlab.pdfgen import canvas
        except ImportError:
            self.skipTest("Install requirements-dev.txt for PDF fixture generation")
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "unknown.pdf"
            pdf = canvas.Canvas(str(path))
            lines = [
                "Fictional demonstration document.",
                "Product X: 2 pcs, $50",
                "The supplier shipped 9 units of Widget (HS code 123456)",
                "with a declared value of EUR 45.50.",
                "Product Y: 350 EUR.",
            ]
            for index, line in enumerate(lines):
                pdf.drawString(72, 720 - 16 * index, line)
            pdf.save()
            records, reviews = extract_document(path, "D1")
            self.assertEqual([r["hs_code"] for r in records], ["123456"])
            self.assertEqual([r[0] for r in reviews],
                             ["D1:P1:L2-2", "D1:P1:L5-5"])
            self.assertTrue(all("Unrecognized narrative" in r[1] for r in reviews))

    def test_output_protection(self):
        path = ROOT / "samples/sample_a.docx"
        with self.assertRaises(ValueError):
            run([path], path)

    def test_report(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "report.docx"
            records, reviews = run([ROOT / "samples"], out)
            self.assertEqual(len(records), 8)
            self.assertEqual(len(reviews), 4)
            report = Document(out)
            self.assertEqual(len(report.tables[0].rows), 9)
            self.assertEqual(len(report.tables[1].rows), 5)
            self.assertEqual(len(report.tables[2].rows), 6)


if __name__ == "__main__":
    unittest.main()
