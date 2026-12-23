import os
import subprocess
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

from pdf_tables_to_excel import extract_folder, extract_pdf, write_workbook  # noqa: E402
from pdf_tables_to_excel.extractor import normalise_header, parse_number  # noqa: E402

PDFS = os.path.join(ROOT, "examples", "pdfs")


def ensure_samples():
    if not os.path.exists(os.path.join(PDFS, "INV-2026-0141.pdf")):
        subprocess.check_call([sys.executable, os.path.join(ROOT, "examples", "make_samples.py")])


class NumberParsing(unittest.TestCase):
    def test_formats(self):
        self.assertEqual(parse_number("1,234.50"), 1234.5)
        self.assertEqual(parse_number("1.234,50"), 1234.5)
        self.assertEqual(parse_number("(45.00)"), -45.0)
        self.assertEqual(parse_number("$ 1,000"), 1000.0)
        self.assertEqual(parse_number("12,5 %"), 12.5)
        self.assertEqual(parse_number("-7"), -7.0)
        self.assertIsNone(parse_number("INV-2026-0141"))
        self.assertIsNone(parse_number("Nov 03, 2026"))
        self.assertIsNone(parse_number(""))

    def test_header_normalisation(self):
        self.assertEqual(normalise_header(["unit  price", None, "Qty", "qty"]),
                         ["Unit Price", "Column 2", "Qty", "Qty 2"])


class Extraction(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        ensure_samples()
        cls.result = extract_folder(PDFS)

    def test_invoice_fields(self):
        by_file = {f["file"]: f for f in self.result.fields}
        inv = by_file["INV-2026-0141.pdf"]
        self.assertEqual(inv["invoice_number"], "INV-2026-0141")
        self.assertEqual(inv["date"], "Nov 03, 2026")
        self.assertEqual(inv["due_date"], "Dec 03, 2026")
        self.assertEqual(inv["total"], 885.0)
        self.assertEqual(inv["vendor"], "Ember & Oak Candle Co.")
        self.assertEqual(inv["customer"], "Northwind Gifts LLC")

    def test_tables_grouped_by_signature(self):
        signatures = {t.signature for t in self.result.tables}
        self.assertIn("Description | Qty | Unit Price | Line Total", signatures)
        self.assertIn("Date | Description | Debit | Credit | Balance", signatures)
        items = [t for t in self.result.tables if t.signature.startswith("Description")]
        self.assertEqual(len(items), 2)  # one per invoice, same sheet later
        first = items[0].rows[0]
        self.assertEqual(first[0], "Vanilla Bourbon Soy Candle 8oz")
        self.assertEqual(first[1], 24.0)
        self.assertEqual(first[3], 432.0)

    def test_negative_in_parentheses(self):
        inv2 = [t for t in self.result.tables if t.source == "INV-2026-0142.pdf"][0]
        discount = [r for r in inv2.rows if str(r[0]).startswith("Discount")][0]
        self.assertEqual(discount[3], -30.0)

    def test_total_checks_pass(self):
        checks = [c for c in self.result.checks if c["check"] == "total"]
        self.assertEqual(len(checks), 2)
        self.assertTrue(all(c["status"] == "ok" for c in checks), checks)

    def test_workbook(self):
        with tempfile.TemporaryDirectory() as d:
            out = os.path.join(d, "out.xlsx")
            write_workbook(self.result, out)
            from openpyxl import load_workbook
            wb = load_workbook(out)
            self.assertEqual(wb.sheetnames[0], "Fields")
            self.assertIn("Checks", wb.sheetnames)
            self.assertIn("Log", wb.sheetnames)
            items = [n for n in wb.sheetnames if n.startswith("Description")][0]
            ws = wb[items]
            self.assertEqual(ws["A1"].value, "Source File")
            self.assertEqual(ws.max_row, 1 + 5 + 5)  # header + 2 invoices x (4 lines + total row)

    def test_single_file_and_page_filter(self):
        r = extract_pdf(os.path.join(PDFS, "statement-2026-11.pdf"), pages=[1])
        self.assertEqual(len(r.tables), 1)
        self.assertEqual(r.tables[0].rows[-1][4], 2854.51)
        r2 = extract_pdf(os.path.join(PDFS, "statement-2026-11.pdf"), pages=[2])
        self.assertEqual(r2.tables, [])


class Scans(unittest.TestCase):
    def test_pdf_without_text_is_reported(self):
        from reportlab.pdfgen import canvas
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "scan.pdf")
            c = canvas.Canvas(path)
            c.rect(100, 100, 200, 200)  # a drawing, no text
            c.save()
            r = extract_pdf(path)
            self.assertEqual(r.checks[0]["status"], "needs OCR")


class Cli(unittest.TestCase):
    def test_cli_runs(self):
        ensure_samples()
        with tempfile.TemporaryDirectory() as d:
            out = os.path.join(d, "cli.xlsx")
            res = subprocess.run([sys.executable, os.path.join(ROOT, "extract.py"), "--in", PDFS, "--out", out],
                                 capture_output=True, text=True)
            self.assertEqual(res.returncode, 0, res.stderr)
            self.assertIn("3 file(s), 3 table(s)", res.stdout)
            self.assertTrue(os.path.exists(out))


if __name__ == "__main__":
    unittest.main()
