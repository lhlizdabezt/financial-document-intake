"""Synthetic PDF checks for text that differs from the visible page."""

import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import pymupdf

from intake.__main__ import process_file, reconcile
from intake.readers import DocumentReadError, OCR, image_area, pdf_check_reason
from intake.workbook import describe_method


def receipt(path, *, layout, reference="TEST-REF-X"):
    """Render TEST-REF-A, with a separate searchable reference."""
    if layout == "filled":
        reference = "TEST-REF-AX"
    rows = [
        "Payment Receipt", "Receipt No: TEST-REC-001", "Date: 2026-11-11",
        "Invoice Reference: 12", "Transfer Reference: TEST-REF-A", "Amount Paid: 108.000 VND",
    ]
    with pymupdf.open() as original, pymupdf.open() as output:
        source, page = original.new_page(), output.new_page()
        for index, row in enumerate(rows, 1):
            point = (36, 25 * index)
            source.insert_text(point, row, fontsize=12)
            page.insert_text(point, row.replace("TEST-REF-A", reference), fontsize=12,
                             render_mode=3 if layout == "hidden" else 0)
        if layout == "tiles":
            # The scan sits on top of the text in four equal strips.
            width = page.rect.width / 4
            regions = [pymupdf.Rect(i * width, 0, (i + 1) * width, page.rect.height)
                       for i in range(4)]
        elif layout == "filled":
            # Conceal the trailing X, leaving TEST-REF-A on the visible page.
            suffix, = page.search_for("X")
            page.draw_rect(suffix, color=None, fill=(1, 1, 1))
            regions = []
        elif layout == "overlay":
            reference_box, = source.search_for("TEST-REF-A")
            regions = [reference_box + (-1, 0, 1, 0)]
        else:
            # The scan occupies less than half a page. Its text layer is invisible.
            regions = [pymupdf.Rect(0, 0, page.rect.width, 230)]
        for region in regions:
            pixels = source.get_pixmap(dpi=300, colorspace=pymupdf.csGRAY, clip=region)
            page.insert_image(region, pixmap=pixels, keep_proportion=False)
        output.save(path, deflate=True)


class PdfChecks(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.path = Path(directory.name) / "receipt.pdf"
        self.options = SimpleNamespace(ocr=OCR(None, None, False, 90),
                                       number_format="vi-VN", default_currency=None,
                                       document_kind=None)

    def test_union_of_touching_nested_and_overlapping_rectangles(self):
        boxes = [(0, 0, 10, 10), (2, 2, 7, 6), (5, 5, 15, 15), (15, 6, 16, 12)]
        self.assertEqual(image_area(boxes + boxes), 181)
        self.assertEqual(image_area([]), 0)

    def test_coverage_excludes_overlap_and_cropped_area_on_rotated_pages(self):
        with pymupdf.open() as doc:
            page = doc.new_page(width=200, height=100)
            page.set_rotation(90)
            pixels = pymupdf.Pixmap(pymupdf.csGRAY, pymupdf.IRect(0, 0, 2, 2), 0)
            pixels.clear_with(255)
            for x0, x1 in [(-30, 45), (10, 85), (10, 85)]:
                page.insert_image((x0, 0, x1, 100), pixmap=pixels, keep_proportion=False)
            page.insert_text((10, 25), "An ordinary searchable PDF receipt")
            self.assertIsNone(pdf_check_reason(page))
            page.insert_image((85, 0, 100, 100), pixmap=pixels, keep_proportion=False)
            self.assertEqual(pdf_check_reason(page), "combined image area")

    def test_small_foreground_images_are_checked_only_when_they_cross_text(self):
        for mode in (0, 1):
            with self.subTest(mode=mode), pymupdf.open() as doc:
                page = doc.new_page()
                page.set_rotation(90)
                pixels = pymupdf.Pixmap(pymupdf.csGRAY, pymupdf.IRect(0, 0, 2, 2), 0)
                pixels.clear_with(255)
                patch_box = (39, 28, 46, 42)
                page.insert_image(patch_box, pixmap=pixels, keep_proportion=False)
                page.insert_text((40, 40), "00000017", render_mode=mode)
                page.insert_image((12, 12, 27, 27), pixmap=pixels)
                self.assertIsNone(pdf_check_reason(page))
                page.insert_image(patch_box, pixmap=pixels, keep_proportion=False)
                self.assertEqual(pdf_check_reason(page), "image over text")

    def test_fragmented_page_always_gets_checked(self):
        page = SimpleNamespace(rect=pymupdf.Rect(0, 0, 600, 100),
                               derotation_matrix=pymupdf.Matrix(1, 1),
                               get_bboxlog=lambda: [("fill-image", (x, 0, x + 1, 1))
                                                    for x in range(257)])
        self.assertEqual(pdf_check_reason(page), "many image regions")

    def test_fill_check_skips_backgrounds_thin_rules_and_adjacent_boxes(self):
        for mode in (0, 1):
            with self.subTest(mode=mode), pymupdf.open() as doc:
                page = doc.new_page()
                page.set_rotation(90)
                page.draw_rect(page.rect, color=None, fill=(1, 1, 1))
                page.insert_text((40, 40), "00000017", render_mode=mode)
                box, = page.search_for("7")
                right = box.x1
                for area in ((40, 35, 120, 36), (right, 20, right + 12, 60), (0, 0, 20, 20)):
                    page.draw_rect(area, color=None, fill=(1, 1, 1))
                self.assertIsNone(pdf_check_reason(page))
                page.draw_rect(box, color=None, fill=(1, 1, 1))
                self.assertEqual(pdf_check_reason(page), "filled shape over text")

    def test_many_fills_trigger_a_check_only_if_they_follow_text(self):
        fills = [("fill-path", (x, 0, x + 3, 3)) for x in range(257)]
        word = ("fill-text", (50, 10, 100, 22))
        page = SimpleNamespace(rect=pymupdf.Rect(0, 0, 600, 100),
                               derotation_matrix=pymupdf.Matrix(1, 1),
                               get_bboxlog=lambda: [*fills, word])
        self.assertIsNone(pdf_check_reason(page))
        page.get_bboxlog = lambda: [word, *fills]
        self.assertEqual(pdf_check_reason(page), "many filled shapes over page content")

    def read_receipt(self):
        kind, fields, evidence, issues, methods = process_file(self.path, self.options)
        self.assertEqual(kind, "supporting_document")
        return {"source": self.path.name, "kind": kind, "fields": fields,
                "evidence": evidence, "methods": methods, "issues": issues}

    def test_unavailable_ocr_holds_candidates_with_the_reason_for_review(self):
        for layout, reason in (("tiles", "combined image area"), ("hidden", "nonprinting text"),
                               ("overlay", "image over text"), ("filled", "filled shape over text")):
            with self.subTest(layout=layout):
                receipt(self.path, layout=layout)
                with patch("intake.readers.read_ocr_page", side_effect=DocumentReadError("No OCR")):
                    record = self.read_receipt()
                method = record["methods"][0]
                self.assertEqual(method["pdf_image_check"], "unavailable")
                self.assertEqual(method["pdf_check_reason"], reason)
                self.assertIn(reason, describe_method(method))
                self.assertEqual(reconcile([record])[1][0]["debit_status"], "check_support")

    @unittest.skipUnless(shutil.which("tesseract"), "Tesseract executable unavailable")
    def test_rendered_transfer_reference_checked_for_each_layout(self):
        langs = subprocess.check_output(["tesseract", "--list-langs"], encoding="utf-8").splitlines()
        if not {"eng", "vie"}.intersection(langs):
            self.skipTest("Tesseract needs eng or vie trained data")
        for layout in ("tiles", "hidden", "overlay", "filled"):
            with self.subTest(layout=layout):
                receipt(self.path, layout=layout)
                record = self.read_receipt()
                self.assertEqual(record["methods"][0]["pdf_image_check"], "conflict")
                expected = "TEST-REF-AX" if layout == "filled" else "TEST-REF-X"
                self.assertEqual(record["fields"]["transfer_reference"], expected)
                self.assertIn("PDF text and OCR disagree on transfer_reference", record["issues"])
                self.assertEqual(reconcile([record])[1][0]["debit_status"], "check_support")
        for layout in ("tiles", "overlay"):
            with self.subTest(layout=layout, matching=True):
                receipt(self.path, layout=layout, reference="TEST-REF-A")
                self.assertEqual(self.read_receipt()["methods"][0]["pdf_image_check"], "agree")
