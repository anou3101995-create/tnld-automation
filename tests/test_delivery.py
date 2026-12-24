"""Synthetic tests for the summary writer's pure planning logic."""
from __future__ import annotations

import os
import hashlib
import sys
import tempfile
from contextlib import contextmanager
from datetime import date, datetime
from pathlib import Path
from types import ModuleType, SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from worker.tnld_lib.delivery import (
    ExcelUnavailableError,
    WorkbookLockedError,
    WorkbookLayoutError,
    _ExcelSession,
    _row_snapshot,
    _summary_date_text,
    _summary_values,
    append_summary_rows,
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


class _FakeCell:
    def __init__(self):
        self.Value = None
        self.Formula = None
        self.MergeCells = False
        self.Interior = SimpleNamespace(Pattern=None, Color=None)


class _FakeRange:
    def __init__(self, sheet):
        self.sheet = sheet
        self._value = None

    @property
    def Value(self):
        return self._value

    @Value.setter
    def Value(self, value):
        if self.sheet.fail_write:
            raise RuntimeError("synthetic mid-write failure")
        self._value = value

    def Copy(self):
        pass

    def PasteSpecial(self, Paste=None):
        pass

    def Merge(self):
        pass

    def UnMerge(self):
        pass


class _FakeSheet:
    Name = "SUMMERY 01-31.12.2026"
    UsedRange = SimpleNamespace(Row=1, Rows=SimpleNamespace(Count=5))

    def __init__(self):
        self.cells = {}
        self.fail_write = False

    def Cells(self, row_number, column_number):
        return self.cells.setdefault((row_number, column_number), _FakeCell())

    def Range(self, *_args):
        return _FakeRange(self)


class _FakeSheets:
    Count = 1

    def __init__(self, sheet):
        self.sheet = sheet

    def __call__(self, _key):
        return self.sheet


class _FakeWorkbook:
    def __init__(self, app, sheet):
        self.Application = app
        self.Worksheets = _FakeSheets(sheet)
        self.Close = Mock()


def _invoke_append_with_fake_excel(save_behavior, fail_write=False):
    """Run append_summary_rows against a fake COM workbook and excel helpers."""
    import worker.tnld_lib as library

    temp_dir = tempfile.TemporaryDirectory()
    path = Path(temp_dir.name) / "synthetic.xlsx"
    path.write_bytes(b"before")
    app = SimpleNamespace(CutCopyMode=False)
    sheet = _FakeSheet()
    sheet.fail_write = fail_write
    workbook = _FakeWorkbook(app, sheet)
    helpers = ModuleType("worker.tnld_lib.excel")
    helpers.ExcelUnavailableError = type("ExcelUnavailableError", (RuntimeError,), {})
    helpers.WorkbookLockedError = type("WorkbookLockedError", (RuntimeError,), {})

    @contextmanager
    def excel_app(visible=False):
        yield app

    def file_snapshot(file_path):
        content = Path(file_path).read_bytes()
        return {"path": str(file_path), "sha256": hashlib.sha256(content).hexdigest()}

    helpers.excel_app = excel_app
    helpers.open_saved_workbook = Mock(return_value=(workbook, False))
    helpers.file_snapshot = file_snapshot
    helpers.ensure_automatic_calculation = Mock()
    helpers.save_workbook_verified = save_behavior
    helpers.close_workbook_if_opened = Mock()

    missing = object()
    previous_helper = getattr(library, "excel", missing)
    library.excel = helpers
    try:
        with patch.dict(sys.modules, {"worker.tnld_lib.excel": helpers}):
            outcome = append_summary_rows(
                str(path), "2026-12", [row(product="Gasoil")], {"summary_sheet_prefix": "SUMMERY"}
            )
        return outcome, workbook, path, temp_dir, helpers
    except Exception as exc:
        return exc, workbook, path, temp_dir, helpers
    finally:
        if previous_helper is missing:
            delattr(library, "excel")
        else:
            library.excel = previous_helper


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


class SummaryDateFormattingTests(unittest.TestCase):
    def test_day_first_text_is_stable_for_iso_and_date_objects(self):
        self.assertEqual(_summary_date_text("2026-12-24"), "24.12.2026")
        self.assertEqual(_summary_date_text(datetime(2026, 12, 24)), "24.12.2026")
        self.assertEqual(_summary_date_text(date(2026, 12, 24)), "24.12.2026")
        self.assertEqual(_summary_date_text("24.12.2026"), "24.12.2026")

    def test_summary_values_write_visible_dates_as_text_not_datetime(self):
        sample = {
            "loss_gain": -220,
            "truck": "DEMO-01",
            "refinery": "IRPC",
            "delivery_no": "7999000001",
            "invoice_no": "9999000001",
            "product": "Gasoil",
            "quantity_l": 42000,
            "lrt30_l": 41780,
            "temp_orig": 36.5,
            "den_orig": 0.8231,
            "loaded_date": "2026-12-23",
            "received_date": "2026-12-24",
            "temp_recv": 28,
            "den_recv": 818,
            "remark": "THANALENG",
            "po": "9999",
            "im4": "DEMO-IM4",
            "date_s": "2026-12-24",
        }
        values = _summary_values(sample, 164)
        self.assertEqual(values[0], 164)
        self.assertEqual(values[11], "23.12.2026")
        self.assertEqual(values[12], "24.12.2026")
        self.assertEqual(values[18], "24.12.2026")
        for index in (11, 12, 18):
            self.assertIsInstance(values[index], str)

    def test_row_snapshot_normalizes_day_first_text_date_for_grouping(self):
        cells = {
            4: "IRPC",
            17: "9999",
            18: "DEMO-IM4",
            19: "24.12.2026",
        }

        class _SnapshotSheet:
            def Cells(self, _row, col):
                return SimpleNamespace(MergeCells=False, Value=cells.get(col))

        snapshot = _row_snapshot(_SnapshotSheet(), 165)
        self.assertEqual(snapshot["date_s"], "2026-12-24")
        self.assertEqual(snapshot["refinery"], "IRPC")
        self.assertEqual(snapshot["po"], "9999")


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


class AppendSaveSafetyTests(unittest.TestCase):
    def test_changed_on_disk_hash_is_required_for_success(self):
        def save_with_change(_workbook, path, _before):
            file_path = Path(path)
            file_path.write_bytes(file_path.read_bytes() + b"after")
            digest = hashlib.sha256(file_path.read_bytes()).hexdigest()
            return {"sha256": digest}

        outcome, workbook, _path, temp_dir, helpers = _invoke_append_with_fake_excel(save_with_change)
        try:
            self.assertIsInstance(outcome, dict)
            self.assertTrue(outcome["ok"])
            self.assertEqual(outcome["rows_added"], 1)
            workbook.Close.assert_not_called()
            helpers.close_workbook_if_opened.assert_not_called()
        finally:
            temp_dir.cleanup()

    def test_unchanged_on_disk_hash_fails_and_abandons_reused_workbook(self):
        outcome, workbook, _path, temp_dir, _helpers = _invoke_append_with_fake_excel(
            lambda _workbook, _path, before: dict(before)
        )
        try:
            self.assertIsInstance(outcome, WorkbookLayoutError)
            self.assertIn("changed on-disk sha256", str(outcome))
            workbook.Close.assert_called_once_with(SaveChanges=False)
        finally:
            temp_dir.cleanup()

    def test_mid_write_failure_abandons_reused_workbook(self):
        save = Mock()
        outcome, workbook, _path, temp_dir, _helpers = _invoke_append_with_fake_excel(save, fail_write=True)
        try:
            self.assertIsInstance(outcome, RuntimeError)
            self.assertIn("synthetic mid-write failure", str(outcome))
            workbook.Close.assert_called_once_with(SaveChanges=False)
            save.assert_not_called()
        finally:
            temp_dir.cleanup()


if __name__ == "__main__":
    unittest.main()
