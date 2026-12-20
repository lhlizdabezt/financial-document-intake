"""Check that the two private review files use the same extraction."""

import io
import json
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

from intake.__main__ import main, process_file, save_report


class PairedReports(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        self.source = self.root / "statement.csv"
        self.source.write_text(
            "Currency,VND\nOpening Balance,300000\n"
            "Date,Reference,Debit,Credit,Balance\n"
            "2026-11-11,000017,108000,,192000\nClosing Balance,192000\n",
            encoding="utf-8",
        )

    def arguments(self, name):
        return [str(self.source), "--output", str(self.root / name), "--both"]

    def test_one_read_for_two_formats_in_either_order(self):
        for name in ("report.one.xlsx", "report.two.json"):
            with self.subTest(name=name), redirect_stdout(io.StringIO()), \
                    patch("intake.__main__.process_file", wraps=process_file) as read:
                self.assertEqual(main(self.arguments(name)), 0)
                read.assert_called_once()
                path = self.root / name
                draft = json.loads(path.with_suffix(".json").read_text(encoding="utf-8"))
                row, = draft["documents"][0]["fields"]["transactions"]
                self.assertEqual((row["reference"], row["debit"]), ("000017", "108000"))
                workbook = load_workbook(path.with_suffix(".xlsx"), read_only=True)
                try:
                    cells = list(workbook["Bank Transactions"].values)[1]
                    self.assertEqual(cells[3:5], (row["reference"], row["debit"]))
                finally:
                    workbook.close()

    def test_existing_companion_blocks_both_outputs_before_extraction(self):
        other = self.root / "review.json"
        other.write_bytes(b"keep")
        with patch("intake.__main__.build_report") as build, redirect_stderr(io.StringIO()):
            with self.assertRaises(SystemExit) as stop:
                main(self.arguments("review.xlsx"))
            self.assertEqual(stop.exception.code, 2)
            build.assert_not_called()
        self.assertFalse((self.root / "review.xlsx").exists())
        self.assertEqual(other.read_bytes(), b"keep")

    def test_progress_counts_repeats_and_unreadable_files_without_details(self):
        (self.root / "copy.csv").write_bytes(self.source.read_bytes())
        (self.root / "damaged.xml").write_bytes(b"<")
        (self.root / "copy2.csv").write_bytes(self.source.read_bytes())
        args = self.arguments("review.xlsx")
        args[0] = str(self.root)
        errors, output = io.StringIO(), io.StringIO()
        with redirect_stderr(errors), redirect_stdout(output):
            self.assertEqual(main([*args, "--progress-every", "2"]), 2)
        self.assertEqual(errors.getvalue(), "Processed 2 files.\nProcessed 4 files.\n")
        self.assertEqual(output.getvalue(), "Both reports saved: 4 documents, 3 flagged, 1 unreadable.\n")

    def test_negative_progress_interval_rejected_before_extraction(self):
        with patch("intake.__main__.build_report") as build, redirect_stderr(io.StringIO()):
            with self.assertRaises(SystemExit) as stop:
                main([*self.arguments("review.xlsx"), "--progress-every", "-1"])
            self.assertEqual(stop.exception.code, 2)
            build.assert_not_called()

    def test_concurrent_write_preserves_the_other_file_and_reports_partial_result(self):
        def save(draft, output):
            if output.suffix == ".xlsx":
                output.write_bytes(b"other process")
            save_report(draft, output)

        errors = io.StringIO()
        with patch("intake.__main__.save_report", side_effect=save), redirect_stderr(errors):
            self.assertEqual(main(self.arguments("review.json")), 1)
        self.assertIn("first report was saved", errors.getvalue())
        self.assertEqual((self.root / "review.xlsx").read_bytes(), b"other process")
        draft = json.loads((self.root / "review.json").read_text(encoding="utf-8"))
        self.assertEqual(draft["stage"], "review_required")
