"""Tests generate their own accounting fixtures. No business data is required."""

import csv
import io
import json
import math
import shutil
import subprocess
import sys
import tempfile
import unittest
from datetime import date
from decimal import Decimal
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import pymupdf
from openpyxl import Workbook, load_workbook
from PIL import Image, ImageChops, ImageDraw, ImageFont

from intake.__main__ import (candidates, pdf_conflicts, pdf_disagreements,
                             process_file, process_pages, reconcile)
from intake.extract import currency_codes, parse_amount, parse_date
from intake.readers import (DocumentReadError, Line, OCR, Page, Word, correct_lighting,
                            deskew_angle, statement_delimiter)
from intake.workbook import describe_method, save_workbook


INVOICE_XML = """<HDon xmlns="urn:synthetic:invoice"><DLHDon>
  <TTChung><SHDon>00000012</SHDon><KHHDon>TEST26</KHHDon>
    <NLap>2026-11-10</NLap><DVTTe>VND</DVTTe></TTChung>
  <NDHDon>
    <NBan><Ten>Example Supplier</Ten><MST>0000000000</MST></NBan>
    <NMua><Ten>Example Buyer</Ten><MST>0000000001</MST></NMua>
    <TToan><TgTCThue>100000</TgTCThue><TgTThue>8000</TgTThue><TgTTTBSo>108000</TgTTTBSo>
      <THTTLTSuat><LTSuat><TSuat>8%</TSuat><ThTien>100000</ThTien><TThue>8000</TThue>
      </LTSuat></THTTLTSuat>
    </TToan>
  </NDHDon>
</DLHDon></HDon>"""

RECEIPT_LINES = [
    "Payment Receipt",
    "Receipt No: TEST-REC-001",
    "Date: 2026-11-11",
    "Invoice Reference: 12",
    "Transfer Reference: TEST-REF-A",
    "Amount Paid: 108.000 VND",
]

BANK_ROWS = [
    ("Currency", "VND"),
    ("Opening Balance", 300000),
    ("Date", "Description", "Reference", "Debit", "Credit", "Balance"),
    ("2026-11-11", "Supplier payment", "TEST-REF-A", 108000, None, 192000),
    ("2026-11-12", "Account funding", "TEST-REF-B", None, 10000, 202000),
    ("Closing Balance", 202000),
]


def text_pdf(path, lines):
    with pymupdf.open() as doc:
        page = doc.new_page()
        for index, text in enumerate(lines, 1):
            page.insert_text((36, 25 * index), text, fontsize=12)
        doc.save(path)


def form_pdf(path, rows):
    with pymupdf.open() as doc:
        page = doc.new_page(width=650, height=360)
        for index, row in enumerate(rows, 1):
            for x, text in zip((38, 334), row):
                page.insert_text((x, 35 * index), text, fontsize=12)
        doc.save(path)


def bank_pdf(path, debit=BANK_ROWS[3][3]):
    with pymupdf.open() as doc:
        page = doc.new_page(width=700, height=400)
        records = [
            ("Bank Statement",), ("Currency: VND",), ("Opening Balance: 300.000",),
            BANK_ROWS[2], (*BANK_ROWS[3][:3], debit, *BANK_ROWS[3][4:]),
            BANK_ROWS[4], ("Closing Balance: 202.000",)
        ]
        for index, row in enumerate(records, 1):
            for left, value in zip((30, 150, 295, 425, 510, 600), row):
                if value is not None:
                    page.insert_text((left, 30 * index), str(value), fontsize=12)
        doc.save(path)


def rasterize_first_page(pdf, image):
    with pymupdf.open(pdf) as doc:
        doc[0].get_pixmap(dpi=300).save(image)


def shaded_page(page):
    """Simulate faded print and a wide shadow across the middle of the page."""
    profile = bytes(round(155 + 96 * math.cos(math.tau * x / page.width))
                    for x in range(page.width))
    light = Image.frombytes("L", (page.width, 1), profile).resize(page.size)
    return ImageChops.multiply(page.point(lambda value: 85 + 170 * value / 255), light)


def pdf_with_partial_text(original, output, title):
    with pymupdf.open(original) as source, pymupdf.open() as destination:
        original_page = source[0]
        page = destination.new_page(width=original_page.rect.width, height=original_page.rect.height)
        # Keep just enough embedded text to make the default PDF reader use it.
        page.insert_image(page.rect, pixmap=original_page.get_pixmap(dpi=300))
        page.insert_text((36, 36), f"{title} - synthetic partial text layer", render_mode=3)
        destination.save(output)


def write_csv(path, rows):
    with path.open("w", encoding="utf-8", newline="") as stream:
        csv.writer(stream).writerows(rows)


class IntakeTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)
        self.input = self.root / "input"
        self.input.mkdir()
        self.report = self.root / "review.json"

    def run_intake(self, *flags, code=0):
        result = subprocess.run([sys.executable, "-m", "intake", str(self.input),
                                 "--output", str(self.report), *flags],
                                text=True, capture_output=True, encoding="utf-8", timeout=60)
        self.assertEqual(result.returncode, code, result.stderr)
        return result.stdout

    def read_report(self):
        return json.loads(self.report.read_text(encoding="utf-8"))

    def test_lighting_correction_skips_small_even_and_underexposed_inputs(self):
        for level in (0, 60, 220, 255):
            self.assertIsNone(correct_lighting(Image.new("L", (800, 400), level)))
        self.assertIsNone(correct_lighting(shaded_page(Image.new("L", (96, 90), 255))))
        self.assertIsNone(correct_lighting(shaded_page(Image.new("L", (800, 400), 40))))
        page = Image.new("L", (800, 400), 255)
        ImageDraw.Draw(page).rectangle((40, 70, 60, 76), fill=0)
        self.assertIsNone(correct_lighting(page))

    def test_lighting_correction_preserves_ink_dimensions_and_original_pixels(self):
        page = Image.new("L", (900, 650), 255)
        ImageDraw.Draw(page).rectangle((50, 255, 850, 258), fill=0)
        photo = shaded_page(page)
        before = photo.tobytes()
        corrected = correct_lighting(photo)
        self.assertEqual(photo.tobytes(), before)
        self.assertEqual(corrected.size, page.size)
        for x in (75, 450, 825):
            self.assertGreater(corrected.getpixel((x, 215)), 235)
            for y in (255, 256, 257):
                self.assertLess(corrected.getpixel((x, y)), 60)

    def test_lighting_switch_and_review_evidence(self):
        image = shaded_page(Image.new("L", (900, 450), 255))
        with patch.object(OCR, "settings", ("tesseract", (), "eng", False)), \
                patch.object(OCR, "recognize", return_value=[]):
            for enabled in (True, False):
                reader = OCR(None, None, False, 90, rotation="0", lighting=enabled)
                self.assertEqual(reader.run_with_metadata(image)[2], enabled)
                page = Page(1, "tesseract-lstm", (), lighting_corrected=enabled)
                options = SimpleNamespace(document_kind=None, number_format="vi-VN", default_currency=None)
                method = process_pages((page,), options)[-1][0]
                self.assertEqual("lighting_corrected" in method, enabled)
                self.assertEqual("lighting corrected" in describe_method(method), enabled)

    @unittest.skipUnless(shutil.which("tesseract"), "Tesseract executable unavailable")
    def test_shadowed_invoice_receipt_and_bank_statement(self):
        langs = subprocess.check_output(["tesseract", "--list-langs"], encoding="utf-8").splitlines()
        if not {"eng", "vie"}.intersection(langs):
            self.skipTest("Tesseract needs eng or vie trained data")
        invoice, receipt, statement = (self.root / f"{name}.pdf"
                                       for name in ("invoice", "receipt", "statement"))
        text_pdf(invoice, [
            "VAT Invoice", "Invoice Number: 00000012", "Series: TEST26", "Date: 2026-11-10",
            "Seller Tax ID: 0000000000", "Subtotal: 100000", "VAT Amount: 8000", "Total: 108000 VND",
        ])
        text_pdf(receipt, RECEIPT_LINES)
        bank_pdf(statement)
        for source in (invoice, receipt, statement):
            with pymupdf.open(source) as doc:
                pixmap = doc[0].get_pixmap(dpi=300, colorspace=pymupdf.csGRAY)
                page = Image.frombytes("L", (pixmap.width, pixmap.height), pixmap.samples)
                shaded_page(page).save(self.input / (source.stem + ".png"), dpi=(300, 300))
        self.run_intake()
        report = self.read_report()
        bill, evidence, bank = report["documents"]
        for record in report["documents"]:
            self.assertTrue(record["methods"][0]["lighting_corrected"])
            self.assertIn("Compare OCR values with source page 1", record["issues"])
        self.assertEqual(bill["fields"]["invoice_number"], "00000012")
        self.assertEqual(evidence["fields"]["total"], "108000")
        self.assertEqual(evidence["fields"]["transfer_reference"], "TEST-REF-A")
        rows = bank["fields"]["transactions"]
        self.assertEqual([(row["debit"], row["credit"]) for row in rows],
                         [("108000", "0"), ("0", "10000")])
        self.assertEqual(rows[0]["reference"], "TEST-REF-A")
        self.assertEqual([item["status"] for item in report["proposed_matches"]],
                         ["ocr_review_needed", "ocr_review_needed"])

    def test_deskew_estimate_preserves_level_sparse_and_dark_pages(self):
        for size, value in [((1100, 500), 255), ((1100, 500), 0), ((90, 80), 255)]:
            self.assertEqual(deskew_angle(Image.new("L", size, value)), 0)
        page = Image.new("L", (1100, 500), 255)
        draw = ImageDraw.Draw(page)
        draw.rectangle((135, 155, 140, 160), fill=0)
        self.assertEqual(deskew_angle(page), 0)
        for row, text in enumerate(RECEIPT_LINES):
            draw.text((55, 40 + row * 65), text, font=ImageFont.load_default(size=36), fill=0)
        self.assertEqual(deskew_angle(page), 0)
        for degrees in (-3.0, 2.5):
            tilted = page.rotate(degrees, Image.Resampling.BICUBIC, expand=True, fillcolor=255)
            self.assertAlmostEqual(deskew_angle(tilted), -degrees, delta=0.3)

    def test_deskew_option_and_manual_rotation_are_independent(self):
        image = Image.new("L", (500, 300), 255)
        ocr = OCR(None, None, False, 90, rotation="90", deskew=False)
        with patch.object(OCR, "settings", ("tesseract", (), "eng", False)), \
                patch("intake.readers.deskew_angle") as estimate, \
                patch.object(OCR, "recognize", return_value=[]) as run:
            self.assertEqual(ocr.run(image), ([], 0))
            estimate.assert_not_called()
            with Image.open(io.BytesIO(run.call_args.args[1])) as rotated:
                self.assertEqual(rotated.size, (300, 500))
        self.assertEqual(image.size, (500, 300))

    def test_deskew_report_uses_signed_degrees_for_json_and_direction_in_excel(self):
        options = SimpleNamespace(document_kind=None, number_format="vi-VN", default_currency=None)
        for angle, direction in [(-3.1, "clockwise"), (2.5, "counterclockwise")]:
            page = Page(1, "tesseract-lstm", (), deskew_degrees_ccw=angle)
            method = process_pages((page,), options)[-1][0]
            self.assertEqual(method["deskew_degrees_ccw"], angle)
            self.assertIn(f"{abs(angle)} degrees {direction}", describe_method(method))
        plain = process_pages((Page(1, "tesseract-lstm", ()),), options)[-1][0]
        self.assertNotIn("deskew_degrees_ccw", plain)
        self.assertNotIn("deskewed", describe_method(plain))

    @unittest.skipUnless(shutil.which("tesseract"), "Tesseract executable unavailable")
    def test_tilted_receipt_and_statement_keep_the_debit_in_its_column(self):
        langs = subprocess.check_output(["tesseract", "--list-langs"], encoding="utf-8").splitlines()
        language = next((name for name in ("eng", "vie") if name in langs), None)
        if language is None:
            self.skipTest("Tesseract needs eng or vie trained data")
        receipt, statement = self.root / "receipt.pdf", self.root / "statement.pdf"
        text_pdf(receipt, RECEIPT_LINES)
        bank_pdf(statement)
        for source, tilt in [(receipt, -3), (statement, 4)]:
            with pymupdf.open(source) as document:
                transform = pymupdf.Matrix(300 / 72, 300 / 72).prerotate(tilt)
                page = document[0].get_pixmap(matrix=transform, colorspace=pymupdf.csGRAY)
                page.save(self.input / (source.stem + ".png"))
        self.run_intake("--ocr-language", language)
        report = self.read_report()
        by_kind = {r["kind"]: r for r in report["documents"]}
        support, bank = by_kind["supporting_document"], by_kind["bank_statement"]
        self.assertAlmostEqual(support["methods"][0]["deskew_degrees_ccw"], -3, delta=0.3)
        self.assertAlmostEqual(bank["methods"][0]["deskew_degrees_ccw"], 4, delta=0.3)
        self.assertEqual(support["fields"]["total"], "108000")
        self.assertEqual(bank["fields"]["closing_balance"], "202000")
        self.assertEqual(support["fields"]["transfer_reference"], "TEST-REF-A")
        self.assertEqual([(t["debit"], t["credit"]) for t in bank["fields"]["transactions"]],
                         [("108000", "0"), ("0", "10000")])
        self.assertEqual(bank["fields"]["transactions"][0]["reference"], "TEST-REF-A")
        # The single-language model can extract a correct balance with a low
        # word score. This must still block the proposal at the default cutoff.
        def low_score(record):
            return any(issue.startswith("Low OCR score") for issue in record["issues"])

        status = report["payment_review"][0]["debit_status"]
        if low_score(support) or low_score(bank):
            self.assertEqual(status, "check_support" if low_score(support) else "check_target")
            self.assertEqual(report["proposed_matches"], [])
        else:
            self.assertEqual(status, "ocr_review_needed")
            self.assertEqual([s["status"] for s in report["proposed_matches"]], ["ocr_review_needed"])

    def test_two_column_forms_keep_page_and_line_for_each_field(self):
        form_pdf(self.input / "invoice.pdf", [
            ("VAT Invoice",), ("Invoice Number: 00000012", "Series: TEST26"),
            ("Date: 2026-11-10", "Seller Tax ID: 0000000000"),
            ("Subtotal: 100000", "VAT Amount: 8000"), ("Total: 108000 VND",)])
        form_pdf(self.input / "receipt.pdf", [
            ("Payment Receipt",), ("Receipt No: TEST-REC-001", "Date: 2026-11-11"),
            ("Invoice Reference: 12", "Transfer Reference: TEST-REF-A"),
            ("Amount Paid: 108000 VND",)])
        write_csv(self.input / "statement.csv", BANK_ROWS)
        self.run_intake()
        report = self.read_report()
        invoice, receipt, _ = report["documents"]
        self.assertEqual(invoice["fields"]["invoice_number"], "00000012")
        self.assertEqual(invoice["fields"]["series"], "TEST26")
        for key in ("subtotal", "tax"):
            self.assertEqual(invoice["evidence"][key], {"page": 1, "line": 4})
        self.assertEqual(receipt["fields"]["invoice_reference"], "12")
        self.assertEqual(receipt["fields"]["transfer_reference"], "TEST-REF-A")
        self.assertEqual(report["payment_review"], [{"source": "receipt.pdf",
                         "invoice_status": "unique_candidate", "debit_status": "unique_candidate"}])

    def test_gaps_alone_do_not_create_fields_or_hide_conflicting_values(self):
        form_pdf(self.input / "receipt.pdf", [("Receipt",), ("Receipt No:", "TEST-REC-001"),
                 ("Date: 2026-11-11", "Transfer Reference: A"),
                 ("Amount Paid: 108000 VND", "Total: 180000 VND")])
        self.run_intake()
        report = self.read_report()
        record = report["documents"][0]
        self.assertEqual(record["fields"]["document_reference"], "TEST-REC-001")
        self.assertIn("Conflicting values for total", record["issues"])
        self.assertEqual(report["payment_review"][0]["debit_status"], "check_support")

    def test_shared_ocr_row_keeps_low_score_for_both_references(self):
        options = SimpleNamespace(document_kind=None, number_format="vi-VN", default_currency=None)
        words = (Word("Invoice Reference: 12", 0, 10, 100, 20, 95),
                 Word("Transfer Reference: TEST-REF-A", 200, 10, 290, 20, 52))
        row = Line(" ".join(w.value for w in words), words)
        lines = (Line("Payment Receipt", ()), Line("Date: 2026-11-11", ()),
                 row, Line("Amount Paid: 108000 VNĐ", ()))
        page = Page(1, "tesseract-lstm", lines)
        _, fields, evidence, issues, _ = process_pages((page,), options)
        self.assertEqual(fields["total"], Decimal(108000))
        for key in ("invoice_reference", "transfer_reference"):
            self.assertEqual(evidence[key]["min_word_confidence"], 52)
            self.assertTrue(any(issue.startswith("Low OCR score for " + key) for issue in issues))

    def test_dong_labels_and_conflicting_currencies(self):
        for suffix in ("VNĐ", "vnđ", "đồng", "Vietnamese dong", "₫", "VND"):
            amount = f"108.000 {suffix}"
            self.assertEqual(parse_amount(amount, "vi-VN"), Decimal(108000))
            self.assertEqual(currency_codes(amount), {"VND"})
        self.assertEqual(currency_codes("USD 108.000 VNĐ"), {"USD", "VND"})
        self.assertIsNone(parse_amount("108.000 unknown", "vi-VN"))

    def test_payment_review_identifies_unmatched_and_flagged_documents(self):
        (self.input / "invoice.xml").write_text(INVOICE_XML, encoding="utf-8")
        write_csv(self.input / "statement.csv", [*BANK_ROWS[:-1], ("Closing Balance", 111111)])
        text_pdf(self.input / "receipt.pdf", RECEIPT_LINES)
        text_pdf(self.input / "other.pdf", [*RECEIPT_LINES[:4], "Amount Paid: 5000 VND"])
        text_pdf(self.input / "refund.pdf", [*RECEIPT_LINES[:3], "Invoice Reference: 999",
                 "Transfer Reference: TEST-REF-B", "Amount Paid: 10000 VND"])
        self.run_intake()
        report = self.read_report()
        statuses = {row["source"]: (row["invoice_status"], row["debit_status"])
                    for row in report["payment_review"]}
        self.assertEqual(statuses["receipt.pdf"], ("unique_candidate", "check_target"))
        self.assertEqual(statuses["other.pdf"], ("amount_or_currency_differs", "missing_reference"))
        # A credit with the same reference cannot qualify as a payment debit.
        self.assertEqual(statuses["refund.pdf"], ("no_candidate", "no_candidate"))
        self.assertEqual(len(report["proposed_matches"]), 1)

    def test_statement_delimiters_with_variable_width_headers_and_decimal_commas(self):
        for name, delimiter in (("semicolon", ";"), ("tab", "\t"), ("comma", ",")):
            with (self.input / f"{name}.csv").open("w", encoding="utf-8-sig", newline="") as stream:
                csv.writer(stream, delimiter=delimiter).writerows([
                    ("Currency", "VND"), ("Opening Balance", "200.000,00"),
                    ("Date", "Description", "Reference", "Debit", "Credit", "Balance"),
                    ("2026-11-11", "Synthetic, receipt; test", "TEST-REF-A", "108.000,00", "", "92.000,00"),
                    ("Closing Balance", "92.000,00")])
        self.run_intake()
        records = self.read_report()["documents"]
        self.assertEqual(len(records), 3)
        for record in records:
            self.assertEqual(record["issues"], [])
            row, = record["fields"]["transactions"]
            self.assertEqual(row["description"], "Synthetic, receipt; test")
            self.assertEqual(row["debit"], "108000.00")
            self.assertEqual(row["evidence"], {"sheet": "CSV", "row": 4})

    def test_mixed_statement_headers_are_rejected(self):
        with self.assertRaises(DocumentReadError):
            statement_delimiter("Date;Debit;Credit\nDate,Debit,Credit\n")

    def test_missing_titles_recover_fields_without_proposing_matches(self):
        invoice = [
            "Invoice Number: 00000012", "Series: TEST26", "Date: 2026-11-10",
            "Seller Tax ID: 0000000000", "Subtotal: 100000", "VAT Amount: 8000", "Total: 108000 VND",
        ]
        text_pdf(self.input / "invoice.pdf", invoice)
        text_pdf(self.input / "receipt.pdf", RECEIPT_LINES[1:])
        write_csv(self.input / "statement.csv", BANK_ROWS)
        self.run_intake()
        report = self.read_report()
        records = {record["kind"]: record for record in report["documents"]}
        for kind in ("invoice", "supporting_document"):
            record = records[kind]
            self.assertEqual(record["fields"]["total"], "108000")
            self.assertEqual(record["status"], "review_needed")
            self.assertTrue(record["issues"][0].startswith("Document type inferred"))
        self.assertEqual(report["proposed_matches"], [])

    def test_titleless_vietnamese_ocr_and_conflicting_inputs(self):
        options = SimpleNamespace(document_kind=None, number_format="vi-VN", default_currency=None)

        def read(lines):
            page = Page(1, "tesseract-lstm", (), tuple(Line(text, ()) for text in lines))
            return process_pages((page,), options)

        invoice = ["Ký hiệu: TEST26", "Cộng tiền hàng: 100.000", "Tiền thuế GTGT: 8.000",
                   "Trị giá thanh toán: 108.000 VND"]
        receipt = ["Ngày giao dịch: 11/11/2026", "Mã giao dịch: TEST-A", "Số tiền: 108.000 VND"]
        statement = ["Số dư đầu kỳ: 300.000", "Số dư cuối kỳ: 192.000"]
        self.assertEqual(read(invoice)[0], "invoice")
        self.assertEqual(read(receipt)[0], "supporting_document")
        self.assertEqual(read(statement)[0], "bank_statement")
        self.assertEqual(read([*invoice, *receipt])[0], "unknown")
        self.assertEqual(read(["VAT Invoice", "Receipt", *invoice])[0], "unknown")
        self.assertEqual(read(["Total: 108.000 VND", "Date: 2026-11-11"])[0], "unknown")
        self.assertEqual(read(["Series: TEST26", "Subtotal: 100", "Total VAT: 8"])[0], "unknown")

    def test_low_word_score_blocks_matches_even_with_high_page_median(self):
        options = SimpleNamespace(document_kind=None, number_format="vi-VN", default_currency=None)
        native = tuple(Line(text, (Word(text, 1, 1, 3, 3, 59.9 if index == 5 else 97.0),))
                       for index, text in enumerate(RECEIPT_LINES))
        page = Page(1, "tesseract-lstm", (native[0],), native)
        kind, fields, evidence, issues, methods = process_pages((page,), options)
        self.assertEqual(methods[0]["median_word_confidence"], 97.0)
        self.assertEqual(evidence["total"], {"page": 1, "line": 6,
                                            "layout": "tesseract-lines", "min_word_confidence": 59.9})
        self.assertIn("Low OCR score for total on page 1, line 6 (59.9 below 60)", issues)
        self.assertNotIn("108000", " ".join(issues))
        receipt = {"source": "receipt.png", "kind": kind, "fields": fields, "evidence": evidence,
                   "methods": methods, "issues": issues, "status": "review_needed", "sha256": "synthetic"}
        invoice = {"source": "invoice.xml", "kind": "invoice", "methods": [], "issues": [],
                   "fields": {"invoice_number": "12", "currency": "VND", "total": Decimal("108000")}}
        self.assertEqual(candidates([receipt, invoice]), [])
        with io.BytesIO() as stream:
            save_workbook({"documents": [receipt], "proposed_matches": []}, stream)
            workbook = load_workbook(stream)
            self.addCleanup(workbook.close)
            fields = {row[1]: row for row in workbook["Field Evidence"].values}
            self.assertEqual(fields["total"][2:], ("Page 1, OCR line 6", 59.9))
        options.min_ocr_score = 59
        receipt["issues"] = process_pages((page,), options)[3]
        self.assertEqual(candidates([receipt, invoice])[0]["status"], "ocr_review_needed")

    def test_bank_row_uses_lowest_word_score_and_exact_cutoff(self):
        options = SimpleNamespace(document_kind=None, number_format="vi-VN", default_currency=None)

        def line(values, score=90):
            return Line(" ".join(str(value) for value in values if value is not None),
                        tuple(Word(str(value), i * 100, 0, i * 100 + 75, 10, score if i in (3, 4) else 96)
                              for i, value in enumerate(values) if value is not None))

        lines = (line(["Bank Statement"]), line(["Opening Balance: 300.000"]), line(["Currency: VND"]),
                 line(BANK_ROWS[2]), line(BANK_ROWS[3], 58), line(BANK_ROWS[4], 60),
                 line(["Closing Balance: 202.000"]))
        page = Page(1, "tesseract-lstm", lines)
        kind, fields, evidence, issues, methods = process_pages((page,), options)
        self.assertEqual(kind, "bank_statement")
        self.assertEqual(issues, ["Compare OCR values with source page 1",
                                  "Low OCR score for transaction 1 on page 1, line 5 (58 below 60)"])
        self.assertEqual(fields["transactions"][0]["evidence"]["min_word_confidence"], 58)
        self.assertEqual(fields["transactions"][1]["evidence"]["min_word_confidence"], 60)
        statement = {"source": "statement.png", "kind": kind, "fields": fields, "evidence": evidence,
                     "methods": methods, "issues": issues, "status": "review_needed", "sha256": "synthetic"}
        with io.BytesIO() as stream:
            save_workbook({"documents": [statement], "proposed_matches": []}, stream)
            workbook = load_workbook(stream)
            self.addCleanup(workbook.close)
            self.assertEqual(workbook["Bank Transactions"]["K2"].value, 58)

    def test_out_of_range_ocr_score_rejected_before_reading(self):
        (self.input / "invoice.xml").write_text(INVOICE_XML, encoding="utf-8")
        for invalid in ("-1", "101", "invalid"):
            self.run_intake("--min-ocr-score", invalid, code=2)
            self.assertFalse(self.report.exists())

    def test_ocr_fallback_prefers_reconciled_statement_over_extra_rows(self):
        rows = [{"debit": Decimal(100)}, {"credit": Decimal(20)}]
        fields = {"currency": "VND", "opening_balance": Decimal(400),
                  "closing_balance": Decimal(320)}
        methods = [{"method": "tesseract-lstm", "page": 1}]
        review = "Compare OCR values with source page 1"
        initial = ("bank_statement", {**fields, "transactions": [*rows, {"debit": Decimal(20)}]},
                   {}, [review, "Opening balance plus credits minus debits differs from closing balance"], methods)
        reconciled = ("bank_statement", {**fields, "transactions": rows}, {}, [review], methods)
        options = SimpleNamespace(ocr=OCR(None, None, False, 90))

        with patch("intake.__main__.read_pages") as reader, patch(
            "intake.__main__.process_pages", side_effect=[initial, reconciled]
        ):
            _, result, _, issues, _ = process_file(self.input / "statement.png", options)

        self.assertEqual(reader.call_count, 2)
        self.assertEqual(result["transactions"], rows)
        self.assertEqual(issues, [review, "OCR page segmentation fallback used"])

    def test_pdf_image_retry_unavailable_preserves_native_result(self):
        page = Page(1, "pdf-text", (Line("VAT Invoice", ()),), pdf_check_reason="large image")
        options = SimpleNamespace(document_kind=None, number_format="vi-VN", default_currency=None,
                                  ocr=OCR(None, None, False, 90))
        with patch("intake.__main__.read_pages", side_effect=[
            (page,), *[DocumentReadError("No model") for _ in range(3)]
        ]):
            kind, fields, _, issues, methods = process_file(self.input / "invoice.pdf", options)
        self.assertEqual(kind, "invoice")
        self.assertNotIn("total", fields)
        self.assertIn("Missing or invalid total", issues)
        self.assertEqual(methods, [{"page": 1, "method": "pdf-text"}])

    def searchable_receipt(self, rendered):
        page = Page(1, "pdf-text", tuple(Line(text, ()) for text in RECEIPT_LINES),
                    pdf_check_reason="large image")
        options = SimpleNamespace(document_kind=None, number_format="vi-VN", default_currency=None,
                                  ocr=OCR(None, None, False, 90))
        with patch("intake.__main__.read_pages", side_effect=[(page,), rendered]) as reader:
            kind, fields, evidence, issues, methods = process_file(self.input / "receipt.pdf", options)
        self.assertTrue(reader.call_args.args[1].retry_pdf_image)
        return {"source": "receipt.pdf", "kind": kind, "fields": fields,
                "evidence": evidence, "methods": methods, "issues": issues}

    def test_unavailable_pdf_image_check_preserves_text_and_blocks_matches(self):
        for error in (DocumentReadError("No model"), subprocess.TimeoutExpired("tesseract", 90)):
            receipt = self.searchable_receipt(error)
            self.assertEqual(receipt["fields"]["transfer_reference"], "TEST-REF-A")
            self.assertEqual(receipt["methods"][0]["pdf_image_check"], "unavailable")
            self.assertEqual(reconcile([receipt])[1][0]["debit_status"], "check_support")

    def test_low_score_in_matching_image_holds_searchable_receipt(self):
        page = Page(1, "tesseract-lstm", tuple(Line(text, (Word(text, 0, 0, 10, 10, 52),))
                                              for text in RECEIPT_LINES))
        receipt = self.searchable_receipt((page,))
        self.assertEqual(receipt["methods"][0]["pdf_image_check"], "uncertain")
        self.assertTrue(any("Low OCR score for total" in issue for issue in receipt["issues"]))
        self.assertEqual(reconcile([receipt])[1][0]["invoice_status"], "check_support")

    def test_matching_image_requires_review_and_keeps_text_line_evidence(self):
        page = Page(1, "tesseract-lstm", tuple(Line(text, (Word(text, 0, 0, 10, 10, 98),))
                                              for text in RECEIPT_LINES))
        receipt = self.searchable_receipt((page,))
        invoice = {"source": "bill.xml", "kind": "invoice", "methods": [], "issues": [],
                   "fields": {"invoice_number": "000012", "currency": "VND", "total": Decimal(108000)}}
        self.assertEqual(receipt["methods"][0]["pdf_image_check"], "agree")
        self.assertEqual(receipt["evidence"]["total"], {"page": 1, "line": 6})
        self.assertEqual(candidates([receipt, invoice])[0]["status"], "ocr_review_needed")

    def test_pdf_image_check_distinguishes_missing_fields_and_identifiers(self):
        original = ("invoice", {"invoice_number": "0012", "total": Decimal("10.00")})
        comparison = ("invoice", {"invoice_number": "12", "total": Decimal("10"), "series": "A"})
        self.assertEqual(list(pdf_disagreements(original, comparison)), ["invoice_number", "series"])
        self.assertEqual(list(pdf_disagreements(original, ("unknown", {}))), ["document type"])
        row = {"reference": "A", "debit": Decimal("10"), "credit": Decimal("0")}
        statement = ("bank_statement", {"transactions": [row]})
        changed = ("bank_statement", {"transactions": [{**row, "reference": "B", "debit": Decimal("15")}]})
        self.assertEqual(list(pdf_disagreements(statement, changed)),
                         ["transaction 1 reference", "transaction 1 debit"])
        self.assertEqual(list(pdf_disagreements(statement, ("bank_statement", {"transactions": []}))),
                         ["transaction count"])

    def test_pdf_discrepancies_keep_locations_and_avoid_misaligned_bank_rows(self):
        line = {"page": 2, "line": 11}
        other = {"page": 2, "line": 8, "min_word_confidence": 64}
        native = ("invoice", {"invoice_number": "0012"}, {"invoice_number": line})
        rendered = ("invoice", {"invoice_number": "12", "series": "A"}, {"invoice_number": other})
        first, second = pdf_conflicts(native, rendered)
        self.assertEqual(first, {"field": "invoice_number", "text_value": "0012",
                                 "rendered_value": "12", "text_location": line, "rendered_location": other})
        self.assertIsNone(second["text_value"])
        self.assertIsNone(second["text_location"])
        bank = ("bank_statement", {"transactions": [{"reference": "A"}, {"reference": "B"}]})
        short = ("bank_statement", {"transactions": [{"reference": "B"}]})
        only, = pdf_conflicts(bank, short)
        self.assertEqual((only["field"], only["text_value"], only["rendered_value"]),
                         ("transaction count", 2, 1))

    def test_conflict_workbook_keeps_untrusted_identifiers_as_plain_text(self):
        conflict, = pdf_conflicts(("supporting_document", {"invoice_reference": "=2+1"}),
                                  ("supporting_document", {"invoice_reference": "000003"}))
        document = {"source": "check.pdf", "kind": "supporting_document", "fields": {},
                    "sha256": "", "methods": [], "status": "review_needed", "issues": [],
                    "evidence": {}, "pdf_conflicts": [conflict]}
        with io.BytesIO() as stream:
            save_workbook({"documents": [document], "proposed_matches": []}, stream)
            workbook = load_workbook(stream)
            self.addCleanup(workbook.close)
            sheet = workbook["PDF Conflicts"]
            self.assertEqual((sheet["C2"].value, sheet["C2"].data_type), ("=2+1", "s"))
            self.assertEqual((sheet["E2"].value, sheet["E2"].data_type), ("000003", "s"))
            self.assertIsNone(sheet["F2"].value)

    @unittest.skipUnless(shutil.which("tesseract"), "Tesseract executable unavailable")
    def test_hidden_pdf_references_that_balance_but_disagree_with_visible_scan(self):
        available = subprocess.check_output(["tesseract", "--list-langs"], encoding="utf-8").splitlines()
        language = next((name for name in ("eng", "vie") if name in available), None)
        if not language:
            self.skipTest("Tesseract needs English or Vietnamese trained data")
        invoice = ["VAT Invoice", "Invoice Number: 00000012", "Series: TEST26", "Date: 2026-11-10",
                   "Seller Tax ID: 0000000000", "Subtotal: 100000", "VAT Amount: 8000", "Total: 108000 VND"]
        text_pdf(self.root / "invoice.pdf", invoice)
        text_pdf(self.root / "receipt.pdf", RECEIPT_LINES)
        bank_pdf(self.root / "statement.pdf")
        for filename in ("invoice.pdf", "receipt.pdf", "statement.pdf"):
            with pymupdf.open(self.root / filename) as original, pymupdf.open() as output:
                source = original[0]
                page = output.new_page(width=source.rect.width, height=source.rect.height)
                page.insert_image(page.rect, pixmap=source.get_pixmap(dpi=300))
                for block in source.get_text("dict")["blocks"]:
                    for line in block["lines"]:
                        for span in line["spans"]:
                            text = span["text"].replace("00000012", "00000017")
                            text = text.replace("Reference: 12", "Reference: 17").replace("TEST-REF-A", "TEST-REF-X")
                            page.insert_text(span["origin"], text, fontsize=span["size"], render_mode=3)
                output.save(self.input / filename)
        self.run_intake("--ocr-language", language)
        report = self.read_report()
        bill, receipt, statement = report["documents"]
        self.assertEqual(bill["fields"]["invoice_number"], "00000017")
        self.assertEqual(receipt["fields"]["invoice_reference"], "17")
        self.assertEqual(statement["fields"]["transactions"][0]["reference"], "TEST-REF-X")
        for record, field in ((bill, "invoice_number"), (receipt, "transfer_reference"),
                              (statement, "transaction 1 reference")):
            self.assertEqual(record["methods"][0]["pdf_image_check"], "conflict")
            self.assertIn(f"PDF text and OCR disagree on {field}", record["issues"])
            item = next(value for value in record["pdf_conflicts"] if value["field"] == field)
            self.assertEqual(item["text_location"]["page"], 1)
            self.assertEqual(item["rendered_location"]["page"], 1)
            self.assertIn("min_word_confidence", item["rendered_location"])
            self.assertNotEqual(item["text_value"], item["rendered_value"])
        self.assertEqual(report["proposed_matches"], [])
        with io.BytesIO() as stream:
            save_workbook(report, stream)
            workbook = load_workbook(stream)
            self.addCleanup(workbook.close)
            self.assertIn("OCR comparison: conflict", workbook["Documents"]["U2"].value)
            self.assertEqual(workbook["Payment Review"]["I2"].value, "check_support")
            self.assertEqual(workbook["PDF Conflicts"]["C2"].value, "00000017")
            self.assertEqual(workbook["PDF Conflicts"]["E2"].value, "00000012")

    def test_ocr_candidates_are_separate_from_conflicting_candidates(self):
        invoice = {
            "source": "invoice.png", "kind": "invoice",
            "methods": [{"method": "tesseract-lstm", "page": 1}],
            "fields": {"invoice_number": "00000012", "currency": "VND", "total": Decimal("108000")},
            "issues": ["Compare OCR values with source page 1", "OCR page segmentation fallback used"],
        }
        receipt = {
            "source": "receipt.pdf", "kind": "supporting_document", "methods": [{"method": "pdf-text", "page": 1}],
            "fields": {"invoice_reference": "12", "transfer_reference": "TEST-REF-A",
                       "total": Decimal("108000"), "currency": "VND"},
            "issues": [],
        }
        statement = {
            "source": "statement.png", "kind": "bank_statement",
            "methods": [{"method": "tesseract-lstm", "page": 1}],
            "fields": {"currency": "VND", "transactions": [
                {"reference": "TEST-REF-A", "debit": Decimal("108000"), "evidence": {"page": 1, "line": 5}}
            ]},
            "issues": ["Compare OCR values with source page 1"],
        }
        records = [invoice, receipt, statement]
        proposals = candidates(records)
        self.assertEqual([item["status"] for item in proposals], ["ocr_review_needed", "ocr_review_needed"])
        self.assertEqual(reconcile(records)[1], [{"source": "receipt.pdf",
                         "invoice_status": "ocr_review_needed", "debit_status": "ocr_review_needed"}])
        self.assertEqual(proposals[1]["targets"], [{"source": "statement.png", "page": 1, "line": 5}])
        invoice["issues"].append("Subtotal plus VAT differs from total")
        self.assertEqual([item["matched_by"] for item in candidates(records)], ["transfer_reference"])
        receipt["issues"].append("Conflicting values for transfer_reference")
        self.assertEqual(candidates(records), [])

    def test_supporting_documents_sharing_a_match_are_ambiguous(self):
        (self.input / "invoice.xml").write_text(INVOICE_XML, encoding="utf-8")
        text_pdf(self.input / "receipt.pdf", RECEIPT_LINES)
        second_receipt = [
            line.replace("TEST-REC-001", "TEST-REC-002") for line in RECEIPT_LINES
        ]
        text_pdf(self.input / "receipt-copy.pdf", second_receipt)
        write_csv(self.input / "statement.csv", BANK_ROWS)

        self.run_intake()

        proposals = self.read_report()["proposed_matches"]
        self.assertEqual(
            {(proposal["source"], proposal["matched_by"], proposal["status"]) for proposal in proposals},
            {(source, basis, "ambiguous")
             for source in ("receipt.pdf", "receipt-copy.pdf")
             for basis in ("invoice_reference", "transfer_reference")},
        )
        bank_matches = [proposal for proposal in proposals if proposal["matched_by"] == "transfer_reference"]
        self.assertTrue(all(proposal["targets"] == [{"source": "statement.csv", "sheet": "CSV", "row": 4}]
                            for proposal in bank_matches))
        self.assertEqual([item["debit_status"] for item in self.read_report()["payment_review"]],
                         ["ambiguous", "ambiguous"])

    def test_exact_blocked_target_prevents_a_false_unique_proposal(self):
        invoice = {"source": "bill.xml", "kind": "invoice", "methods": [], "issues": [],
                   "fields": {"invoice_number": "000012", "currency": "VND", "total": Decimal(108000)}}
        bank = {"source": "bank.csv", "kind": "bank_statement", "methods": [], "issues": [],
                "fields": {"currency": "VND", "transactions": [
                    {"reference": "A", "debit": Decimal(108000), "evidence": {"sheet": "CSV", "row": 4}}]}}
        support = {"source": "receipt.pdf", "kind": "supporting_document", "methods": [], "issues": [],
                   "fields": {"invoice_reference": "12", "transfer_reference": "A",
                              "currency": "VND", "total": Decimal(108000)}}
        records = [support, invoice, bank]
        uncertain = {"methods": [{"method": "tesseract-lstm", "page": 1}],
                     "issues": ["Compare OCR values with source page 1", "Low OCR score for total"]}
        other_bill = {**invoice, **uncertain, "source": "other-bill.png"}
        other_bank = {**bank, **uncertain, "source": "other-bank.png"}
        for blocked in ([other_bill, other_bank], [other_bank, other_bill]):
            for order in (records + blocked, blocked + records):
                proposals, review = reconcile(order)
                self.assertEqual(proposals, [])
                self.assertEqual(review, [{"source": "receipt.pdf", "invoice_status": "check_target",
                                           "debit_status": "check_target"}])
        # A different total cannot block the exact eligible target.
        other_bill["fields"] = {**invoice["fields"], "total": Decimal(125000)}
        self.assertEqual(len(candidates([*records, other_bill])), 2)

    def test_review_workbook_preserves_values_evidence_and_literal_text(self):
        self.report = self.root / "review.xlsx"
        (self.input / "invoice.xml").write_text(INVOICE_XML, encoding="utf-8")
        text_pdf(self.input / "receipt.pdf", RECEIPT_LINES)
        rows = list(BANK_ROWS)
        rows[3] = ("2026-11-11", "=1+2\x01", "TEST-REF-A", 108000, None, 192000)
        write_csv(self.input / "statement.csv", rows)
        (self.input / "broken.pdf").write_bytes(b"not a PDF")
        self.assertIn("4 documents, 1 flagged, 1 unreadable",
                      self.run_intake("--default-currency", "USD", code=2))
        original = self.report.read_bytes()
        self.run_intake(code=2)
        self.assertEqual(self.report.read_bytes(), original)

        workbook = load_workbook(self.report, data_only=False)
        self.addCleanup(workbook.close)
        documents = {row[1]: row for row in workbook["Documents"].values if row[0]}
        self.assertEqual(documents["invoice"][4], "00000012")
        self.assertEqual(workbook["VAT Groups"]["D2"].value, "8000")
        transactions = workbook["Bank Transactions"]
        self.assertEqual(transactions["C2"].value, "=1+2 ")
        self.assertEqual(transactions["C2"].data_type, "s")
        self.assertEqual(transactions["E2"].value, "108000")
        self.assertEqual(transactions["H2"].value, "VND")
        self.assertEqual(transactions["I2"].value, "CSV, row 4")
        self.assertEqual(workbook["Proposed Matches"].max_row, 3)
        self.assertEqual(list(workbook["Payment Review"].values)[1], (
            "receipt.pdf", "2026-11-11", "108000", "VND", "12", "unique_candidate", "invoice.xml",
            "TEST-REF-A", "unique_candidate", "statement.csv", "CSV, row 4"))
        self.assertEqual(workbook["Issues"].max_row, 2)
        self.assertEqual(workbook["Bank Transactions"].freeze_panes, "B2")

    def test_numbers_and_dates(self):
        cases = [
            ("1.234.567,50 VND", "vi-VN", Decimal("1234567.50")),
            ("(1,234.50)", "en-US", Decimal("-1234.50")),
            ("1.23.456", "vi-VN", None),
            ("1,234 567", "en-US", None),
            ("123o", "vi-VN", None),
            ("12 000 000 ₫", "vi-VN", Decimal("12000000"))
        ]
        for value, format_, expected in cases:
            with self.subTest(value=value):
                self.assertEqual(parse_amount(value, format_), expected)
        self.assertEqual(parse_date("Ngày 7 tháng 12 năm 2026"), "2026-12-07")
        self.assertEqual(parse_date("29/02/2024"), "2024-02-29")
        self.assertIsNone(parse_date("29/02/2026"))

    def test_ocr_model_lines_keep_separate_header_fields(self):
        lines = (
            "VAT Invoice", "Invoice Number: 00000012", "Series: TEST26", "Date: 2026-11-10",
            "Seller Tax ID: 1234506789", "Subtotal: 100000", "VAT Amount: 8000", "Total: 108000 VND",
        )
        native = tuple(Line(text, ()) for text in lines)
        geometric = tuple(Line(f"{first} {second}", ()) for first, second in zip(lines[::2], lines[1::2]))
        page = Page(1, "tesseract-lstm", geometric, native)
        options = SimpleNamespace(document_kind=None, number_format="vi-VN", default_currency=None)
        kind, fields, evidence, issues, _ = process_pages((page,), options)
        self.assertEqual(kind, "invoice")
        self.assertEqual(fields["invoice_number"], "00000012")
        self.assertEqual(fields["total"], Decimal("108000"))
        self.assertEqual(evidence["invoice_number"], {"page": 1, "line": 2, "layout": "tesseract-lines"})
        self.assertEqual(issues, ["Compare OCR values with source page 1"])

    def test_vietnamese_invoice_header_and_seller_tax_scope(self):
        lines = [
            "Hóa đơn giá trị gia tăng", "Ký hiệu: TEST26", "Số: 00000012",
            "Ngày 11 tháng 11 năm 2026", "Đơn vị bán hàng: Example Supplier",
            "Mã số thuế (Tax code): 1234506789", "Đơn vị mua hàng: Example Buyer",
            "Mã số thuế: 1234506780", "Tổng tiền hàng chưa có thuế GTGT: 100.000",
            "Tiền thuế GTGT: 8.000", "Trị giá thanh toán: 108.000 VND"
        ]
        options = SimpleNamespace(document_kind=None, number_format="vi-VN", default_currency=None)

        def parse(header):
            page = Page(1, "tesseract-lstm", tuple(Line(text, ()) for text in header))
            return process_pages((page,), options)

        kind, fields, evidence, issues, _ = parse(lines)
        self.assertEqual(kind, "invoice")
        self.assertEqual(fields["invoice_number"], "00000012")
        self.assertEqual(fields["seller_tax_id"], "1234506789")
        self.assertEqual(evidence["seller_tax_id"], {"page": 1, "line": 6})
        self.assertEqual(fields["subtotal"] + fields["tax"], fields["total"])
        self.assertEqual(issues, ["Compare OCR values with source page 1"])

        incomplete = [text for index, text in enumerate(lines) if index != 5]
        _, fields, _, issues, _ = parse(incomplete)
        self.assertNotIn("seller_tax_id", fields)
        self.assertIn("Missing seller tax ID for invoice deduplication", issues)

    def test_invoice_receipt_and_xlsx_reconcile(self):
        (self.input / "invoice.xml").write_text(INVOICE_XML, encoding="utf-8")
        text_pdf(self.input / "receipt.pdf", RECEIPT_LINES)
        workbook = Workbook()
        for row in BANK_ROWS:
            workbook.active.append(row)
        workbook.save(self.input / "statement.xlsx")
        self.assertIn("3 documents, 0 flagged, 0 unreadable", self.run_intake())
        report = self.read_report()
        records = {record["kind"]: record for record in report["documents"]}
        self.assertEqual(records["invoice"]["fields"]["invoice_number"], "00000012")
        self.assertEqual(records["invoice"]["fields"]["vat_groups"][0]["base"], "100000")
        self.assertEqual(records["supporting_document"]["evidence"]["total"]["page"], 1)
        self.assertEqual(records["bank_statement"]["fields"]["transactions"][0]["debit"], "108000")
        self.assertEqual(report["stage"], "review_required")
        self.assertEqual([match["matched_by"] for match in report["proposed_matches"]],
                         ["invoice_reference", "transfer_reference"])
        self.assertEqual(report["proposed_matches"][1]["targets"],
                         [{"source": "statement.xlsx", "sheet": "Sheet", "row": 4}])

    def test_vietnamese_workbook_periods_and_printed_debit(self):
        workbook = Workbook()
        detail = workbook.active
        detail.append(["Chứng từ\nNgày, tháng", "Chứng từ Số hiệu / Mã GD",
                       "Diễn giải (Tóm tắt)", "Thu (Gửi vào)", "Chi (Rút ra)",
                       "Còn lại", "Số dư in trên sao kê", "Số tiền ghi nợ"])
        detail.append([date(2026, 11, 11), "TEST-A", "Payment", 0, 100, 200, 200, 80])
        detail.append([date(2026, 11, 12), "TEST-B", "Transfer", 50, 0, 250, 250, 0])
        summary = workbook.create_sheet("Summary")
        summary.append(["Từ ngày", "Đến ngày", "Số dòng", "Số dư đầu kỳ", "Số dư đối chiếu",
                        "Thu (Gửi vào)", "Chi (Rút ra)"])
        summary.append([date(2026, 11, 11), date(2026, 11, 12), 2, 300, 250, 50, 100])
        workbook.save(self.input / "statement.xlsx")
        self.assertIn("1 documents, 0 flagged, 0 unreadable",
                      self.run_intake("--default-currency", "VND"))
        record = self.read_report()["documents"][0]
        self.assertEqual(record["fields"]["transactions"][0]["debit"], "100")
        self.assertEqual(record["fields"]["periods"][0]["closing_balance"], "250")

    def test_bank_pdf_preserves_empty_credit_or_debit_cells(self):
        bank_pdf(self.input / "statement.pdf")
        self.assertIn("1 documents, 0 flagged, 0 unreadable", self.run_intake())
        rows = self.read_report()["documents"][0]["fields"]["transactions"]
        self.assertEqual([(row["debit"], row["credit"]) for row in rows],
                         [("108000", "0"), ("0", "10000")])

    def test_conflicting_currency_keeps_payment_out_of_proposals(self):
        invoice = INVOICE_XML.replace("<DVTTe>VND</DVTTe>", "<DVTTe>USD</DVTTe>")
        (self.input / "invoice.xml").write_text(invoice, encoding="utf-8")
        text_pdf(self.input / "receipt.pdf", [*RECEIPT_LINES, "Currency: USD"])
        self.assertIn("2 documents, 1 flagged, 0 unreadable", self.run_intake())
        report = self.read_report()
        receipt = next(record for record in report["documents"] if record["kind"] == "supporting_document")
        self.assertIn("Conflicting currency codes in document fields", receipt["issues"])
        self.assertIsNone(receipt["fields"]["currency"])
        self.assertEqual(report["proposed_matches"], [])

    def test_conflicting_bank_amount_currency_keeps_payment_out_of_proposals(self):
        text_pdf(self.input / "receipt.pdf", RECEIPT_LINES)
        bank_pdf(self.input / "statement.pdf", debit="108000 USD")
        write_csv(self.input / "statement.csv", [*BANK_ROWS[:3],
                  (*BANK_ROWS[3][:3], "108000 USD", *BANK_ROWS[3][4:]), *BANK_ROWS[4:]])
        self.assertIn("3 documents, 2 flagged, 0 unreadable", self.run_intake())
        report = self.read_report()
        statements = [record for record in report["documents"] if record["kind"] == "bank_statement"]
        self.assertEqual(len(statements), 2)
        for record in statements:
            self.assertIn("Conflicting currency codes in statement amounts", record["issues"])
            self.assertIsNone(record["fields"]["currency"])
            self.assertEqual(record["fields"]["transactions"][0]["debit"], "108000")
        self.assertEqual(report["proposed_matches"], [])

    def test_duplicates_and_incorrect_statement_balance(self):
        (self.input / "a.xml").write_text(INVOICE_XML, encoding="utf-8")
        (self.input / "b.xml").write_text(INVOICE_XML, encoding="utf-8")
        (self.input / "c.xml").write_text(INVOICE_XML.replace("Example Buyer", "Other Buyer"),
                                        encoding="utf-8")
        write_csv(self.input / "statement.csv", [*BANK_ROWS[:-1], ("Closing Balance", "200.001")])
        self.assertIn("4 documents, 4 flagged, 0 unreadable", self.run_intake())
        records = {record["source"]: record for record in self.read_report()["documents"]}
        self.assertEqual(records["b.xml"]["kind"], "duplicate_file")
        self.assertIn("Possible duplicate invoice: c.xml", records["a.xml"]["issues"])
        self.assertIn("Opening balance plus credits minus debits differs from closing balance",
                      records["statement.csv"]["issues"])

    def test_corrupt_input_does_not_drop_valid_documents_or_overwrite(self):
        (self.input / "bad.pdf").write_bytes(b"not a valid PDF")
        (self.input / "invoice.xml").write_text(INVOICE_XML, encoding="utf-8")
        self.assertIn("2 documents, 1 flagged, 1 unreadable", self.run_intake(code=2))
        before = self.report.read_bytes()
        self.run_intake(code=2)
        self.assertEqual(self.report.read_bytes(), before)

    @unittest.skipUnless(shutil.which("tesseract"), "Tesseract executable unavailable")
    def test_ocr_supporting_record_and_bank_columns(self):
        available = subprocess.check_output(["tesseract", "--list-langs"], encoding="utf-8").splitlines()
        language = next((name for name in ("vie", "eng") if name in available), None)
        if language is None:
            self.skipTest("Tesseract needs Vietnamese or English trained data")
        receipt, statement = self.root / "receipt.pdf", self.root / "statement.pdf"
        text_pdf(receipt, RECEIPT_LINES)
        bank_pdf(statement)
        rasterize_first_page(receipt, self.input / "receipt.png")
        rasterize_first_page(statement, self.input / "statement.png")
        self.assertIn("2 documents, 2 flagged, 0 unreadable", self.run_intake("--ocr-language", language))
        report = self.read_report()
        bank = next(record for record in report["documents"] if record["kind"] == "bank_statement")
        self.assertEqual([(row["debit"], row["credit"]) for row in bank["fields"]["transactions"]],
                         [("108000", "0"), ("0", "10000")])
        self.assertEqual(report["proposed_matches"], [{
            "source": "receipt.png", "matched_by": "transfer_reference", "status": "ocr_review_needed",
            "targets": [{"source": "statement.png", "page": 1, "line": 5}],
        }])

    @unittest.skipUnless(shutil.which("tesseract"), "Tesseract executable unavailable")
    def test_partial_pdf_layers_recover_invoice_receipt_and_statement(self):
        langs = subprocess.check_output(["tesseract", "--list-langs"], encoding="utf-8").splitlines()
        language = next((name for name in ("eng", "vie") if name in langs), None)
        if language is None:
            self.skipTest("Tesseract needs eng or vie trained data")
        invoice, receipt, statement = (self.root / f"{name}.pdf"
                                      for name in ("invoice", "receipt", "statement"))
        text_pdf(invoice, [
            "VAT Invoice", "Invoice Number: 00000012", "Series: TEST26", "Date: 2026-11-10",
            "Seller Tax ID: 0000000000", "Subtotal: 100000", "VAT Amount: 8000", "Total: 108000 VND",
        ])
        text_pdf(receipt, RECEIPT_LINES)
        bank_pdf(statement)
        for path, title in [(invoice, "VAT Invoice"), (receipt, "Payment Receipt"),
                            (statement, "Bank Statement")]:
            pdf_with_partial_text(path, self.input / path.name, title)

        self.assertIn("3 documents, 3 flagged, 0 unreadable",
                      self.run_intake("--ocr-language", language))
        report = self.read_report()
        records = {record["kind"]: record for record in report["documents"]}
        self.assertEqual(records["invoice"]["fields"]["invoice_number"], "00000012")
        self.assertEqual(records["invoice"]["fields"]["total"], "108000")
        self.assertEqual(records["supporting_document"]["fields"]["total"], "108000")
        self.assertEqual(records["bank_statement"]["fields"]["closing_balance"], "202000")
        for record in records.values():
            self.assertIn("PDF page image used for OCR fallback", record["issues"])
            self.assertEqual(record["methods"][0]["method"], "tesseract-lstm")
        self.assertEqual([match["matched_by"] for match in report["proposed_matches"]],
                         ["invoice_reference", "transfer_reference"])
        self.assertEqual(set(match["status"] for match in report["proposed_matches"]),
                         {"ocr_review_needed"})

    @unittest.skipUnless(shutil.which("tesseract"), "Tesseract executable unavailable")
    def test_lstm_scan_and_image_only_pdf(self):
        langs = subprocess.check_output(["tesseract", "--list-langs"], encoding="utf-8")
        language = next((name for name in ("eng", "vie") if name in langs.splitlines()), None)
        if language is None:
            self.skipTest("Tesseract needs eng or vie trained data")
        lines = [
            "VAT Invoice", "Invoice Number: 00000012", "Invoice Series: TEST26",
            "Date: 2026-11-10", "Seller: Example Supplier", "Seller Tax ID: 1234506789",
            "Subtotal: 100000 VND", "VAT Amount: 8000 VND", "Total: 108000 VND",
        ]
        width, height = 1400, 900
        image = Image.new("RGB", (width, height), "white")
        font = ImageFont.load_default(size=50)
        draw = ImageDraw.Draw(image)
        for index, line in enumerate(lines):
            draw.text((55, 50 + index * 78), line, font=font, fill="black")
        image.save(self.input / "invoice.png")
        with pymupdf.open() as doc:
            page = doc.new_page(width=width / 3, height=height / 3)
            page.insert_image(page.rect, filename=self.input / "invoice.png")
            doc.save(self.input / "invoice.pdf")
        self.assertIn("2 documents, 2 flagged, 0 unreadable", self.run_intake())
        for record in self.read_report()["documents"]:
            self.assertEqual(record["kind"], "invoice")
            self.assertEqual(record["fields"]["total"], "108000")
            self.assertEqual(record["fields"]["seller_tax_id"], "1234506789")
            self.assertEqual(record["methods"][0]["method"], "tesseract-lstm")
            self.assertIn("Compare OCR values with source page 1", record["issues"])


if __name__ == "__main__":
    unittest.main()
