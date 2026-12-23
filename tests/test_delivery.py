"""Synthetic tests for the summary writer's pure planning logic."""
from __future__ import annotations

import os
import unittest

from worker.tnld_lib.delivery import (
    ExcelUnavailableError,
    _ExcelSession,
    find_summary_sheet,
    plan_summary_layout,
)


def row(product="REGULAR", refinery="Thailoil", po="PO-1", im4="IM4-1", date_s="2026-12-21", fingerprint="fp"):
    return {
        "product": product,
        "refinery": refinery,
        "po": po,
        "im4": im4,
        "date_s": date_s,
        "source_fingerprint": fingerprint,
    }


class SummarySheetTests(unittest.TestCase):
    def test_selects_plain_summary_and_excludes_pttlao(self):
        self.assertEqual(
            find_summary_sheet(["SUMMERY PTTLAO", " SUMMERY 01-31.12.2026 "]),
            "SUMMERY 01-31.12.2026",
        )

    def test_summary_selection_requires_exactly_one_match(self):
        with self.assertRaises(ValueError):
            find_summary_sheet(["SUMMERY PTTLAO"])
        with self.assertRaises(ValueError):
            find_summary_sheet(["SUMMERY A", "SUMMERY B"])


class LayoutPlannerTests(unittest.TestCase):
    def test_product_fill_rules_are_rgb_exact(self):
        layout = plan_summary_layout([row("REGULAR"), row("REGULAR91"), row("Gasoil")], 10)
        self.assertEqual([item["rgb"] for item in layout["colors"]], [(255, 0, 0), (255, 0, 0), (166, 166, 166)])
        self.assertEqual([item["excel_color"] for item in layout["colors"]], [255, 255, 10921638])

    def test_merges_contiguous_identical_group_values(self):
        rows = [row(fingerprint="a"), row(fingerprint="b")]
        layout = plan_summary_layout(rows, 10)
        merges = {(item["column"], item["start_row"], item["end_row"]) for item in layout["merges"]}
        self.assertEqual(merges, {("D", 11, 12), ("Q", 11, 12), ("R", 11, 12), ("S", 11, 12)})

    def test_does_not_merge_across_refinery_po_or_date_boundaries(self):
        rows = [
            row(refinery="Thailoil", po="PO-1", date_s="2026-12-21"),
            row(refinery="PTTGC", po="PO-1", date_s="2026-12-21"),
            row(refinery="PTTGC", po="PO-2", date_s="2026-12-21"),
            row(refinery="PTTGC", po="PO-2", date_s="2026-12-22"),
        ]
        layout = plan_summary_layout(rows, 20)
        self.assertEqual(layout["merges"], [])

    def test_extends_previous_identical_group_row(self):
        previous = row()
        rows = [row(fingerprint="next")]
        layout = plan_summary_layout(rows, 15, merge_cells=["D14:D15", "Q15:Q15"], preceding_row=previous)
        # Existing malformed one-cell merge Q15:Q15 is ignored; D is extended.
        self.assertIn({"column": "D", "start_row": 14, "end_row": 16, "value": "Thailoil"}, layout["merges"])
        self.assertIn("D14:D15", layout["unmerge"])

    def test_restores_template_merge_below_rows_and_preserves_top_remainder(self):
        rows = [row(refinery="NEW", po="NEWPO", im4="NEWIM4", date_s="2026-12-23")]
        layout = plan_summary_layout(rows, 10, merge_cells=["D8:D15"])
        self.assertEqual(layout["unmerge"], ["D8:D15"])
        self.assertEqual(layout["restore_merges"], ["D12:D15", "D8:D10"])

    def test_row_map_starts_after_last_existing_data_row(self):
        layout = plan_summary_layout([row(fingerprint="a"), row(fingerprint="b")], 145)
        self.assertEqual(layout["first_row"], 146)
        self.assertEqual(layout["last_row"], 147)
        self.assertEqual(layout["row_map"], [
            {"fingerprint": "a", "summary_row": 146},
            {"fingerprint": "b", "summary_row": 147},
        ])

    def test_com_module_imports_on_linux_and_guard_is_clear(self):
        if os.name == "nt":
            self.skipTest("Linux import guard is specifically exercised on non-Windows hosts.")
        with self.assertRaisesRegex(ExcelUnavailableError, "only on Windows"):
            with _ExcelSession("synthetic.xlsx"):
                self.fail("The COM body must not run on Linux.")

    @unittest.skipUnless(os.name == "nt", "Excel COM integration skipped on Linux/cloud; Windows Excel is required.")
    def test_windows_excel_com_integration_placeholder(self):
        self.skipTest("Requires an approved synthetic Windows Excel workbook fixture.")


if __name__ == "__main__":
    unittest.main()
