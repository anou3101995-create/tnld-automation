"""Synthetic tests for the summary writer's pure planning logic."""
from __future__ import annotations

import os
import sys
from types import ModuleType, SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from worker.tnld_lib.delivery import (
    ExcelUnavailableError,
    WorkbookLockedError,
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

    def test_merge_spanning_existing_last_row_is_split_around_new_block(self):
        rows = [row(fingerprint="new")]
        layout = plan_summary_layout(rows, 145, merge_cells=["A100:A150"])
        self.assertEqual(layout["unmerge"], ["A100:A150"])
        self.assertEqual(layout["restore_merges"], ["A100:A145", "A147:A150"])

        previous_group = row()
        extended = plan_summary_layout(
            rows,
            145,
            merge_cells=["D100:D150"],
            preceding_row=previous_group,
        )
        self.assertIn({"column": "D", "start_row": 100, "end_row": 146, "value": "Thailoil"}, extended["merges"])
        self.assertEqual(extended["unmerge"], ["D100:D150"])
        self.assertEqual(extended["restore_merges"], ["D147:D150"])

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

    def test_missing_pywin32_is_reported_as_excel_unavailable(self):
        with patch("worker.tnld_lib.delivery.os.name", "nt"), patch.dict(sys.modules, {"win32com.client": None}):
            with self.assertRaisesRegex(ExcelUnavailableError, "pywin32/win32com"):
                _ExcelSession("synthetic.xlsx").__enter__()

    def test_excel_activation_failure_is_not_reported_as_workbook_locked(self):
        fake_client = ModuleType("win32com.client")
        fake_client.GetActiveObject = Mock(side_effect=RuntimeError("no running Excel"))
        fake_client.DispatchEx = Mock(side_effect=OSError("Excel.Application class is not registered"))
        fake_package = ModuleType("win32com")
        fake_package.__path__ = []
        fake_package.client = fake_client
        modules = {"win32com": fake_package, "win32com.client": fake_client}
        with patch("worker.tnld_lib.delivery.os.name", "nt"), patch.dict(sys.modules, modules):
            with self.assertRaisesRegex(ExcelUnavailableError, "Excel COM automation"):
                _ExcelSession("synthetic.xlsx").__enter__()

    def test_workbook_open_failure_is_reported_as_locked(self):
        app = SimpleNamespace(
            Visible=None, DisplayAlerts=None, ScreenUpdating=None, Calculation=None,
            Workbooks=SimpleNamespace(Open=Mock(side_effect=OSError("file is locked"))),
            Quit=Mock(),
        )
        fake_client = ModuleType("win32com.client")
        fake_client.GetActiveObject = Mock(side_effect=RuntimeError("no running Excel"))
        fake_client.DispatchEx = Mock(return_value=app)
        fake_package = ModuleType("win32com")
        fake_package.__path__ = []
        fake_package.client = fake_client
        modules = {"win32com": fake_package, "win32com.client": fake_client}
        with patch("worker.tnld_lib.delivery.os.name", "nt"), patch.dict(sys.modules, modules):
            with self.assertRaisesRegex(WorkbookLockedError, "Could not open workbook"):
                _ExcelSession("synthetic.xlsx").__enter__()
        app.Quit.assert_called_once()

    def test_read_only_workbook_is_rejected_as_locked(self):
        workbook = SimpleNamespace(ReadOnly=True, Close=Mock())
        app = SimpleNamespace(
            Visible=None, DisplayAlerts=None, ScreenUpdating=None, Calculation=None,
            Workbooks=SimpleNamespace(Open=Mock(return_value=workbook)),
            Quit=Mock(),
        )
        fake_client = ModuleType("win32com.client")
        fake_client.GetActiveObject = Mock(side_effect=RuntimeError("no running Excel"))
        fake_client.DispatchEx = Mock(return_value=app)
        fake_package = ModuleType("win32com")
        fake_package.__path__ = []
        fake_package.client = fake_client
        modules = {"win32com": fake_package, "win32com.client": fake_client}
        with patch("worker.tnld_lib.delivery.os.name", "nt"), patch.dict(sys.modules, modules):
            with self.assertRaisesRegex(WorkbookLockedError, "opened read-only"):
                _ExcelSession("synthetic.xlsx").__enter__()
        workbook.Close.assert_called_once_with(SaveChanges=False)
        app.Quit.assert_called_once()

    @unittest.skipUnless(os.name == "nt", "Excel COM integration skipped on Linux/cloud; Windows Excel is required.")
    def test_windows_excel_com_integration_placeholder(self):
        self.skipTest("Requires an approved synthetic Windows Excel workbook fixture.")


if __name__ == "__main__":
    unittest.main()
