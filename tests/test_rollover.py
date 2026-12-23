from __future__ import annotations

import json
from pathlib import Path
import sqlite3
import stat
import tempfile
import unittest

from openpyxl import Workbook

from worker.tnld_lib.rollover import (
    PeriodError,
    _period_path,
    check_template,
    close_month,
    new_month,
    period_for_date,
    resolve_period,
    split_rows_by_period,
)


ROOT = Path(__file__).resolve().parents[1]


class RolloverTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.temp_path = Path(self.temp.name)
        self.config = json.loads((ROOT / "config.example.json").read_text(encoding="utf-8"))

    def tearDown(self) -> None:
        # close_month archives copies read-only on purpose; on Windows a
        # read-only file cannot be deleted by TemporaryDirectory.cleanup().
        writable = stat.S_IWRITE | stat.S_IREAD
        for item in sorted(self.temp_path.rglob("*"), reverse=True):
            try:
                if item.is_file():
                    item.chmod(writable)
            except OSError:
                pass
        self.temp.cleanup()

    @staticmethod
    def valid_manifest() -> dict:
        return {
            "sheet_names": [
                "SUMMERY 01-31.01.2027",
                "SUMMERY PTTLAO",
                "Operation",
                "Transit operation to TNLD",
            ],
            "operation_v_formula": True,
            "transit_rows": {
                "5": ["Date", "Truck", "Header"],
                "6": ["", "", "Subheader"],
                "7": ["2027-01-01", "", "template row"],
            },
            "calculation": "automatic",
        }

    def write_manifest(self, name: str, payload: dict) -> Path:
        path = self.temp_path / name
        path.write_text(json.dumps(payload), encoding="utf-8")
        return path

    def write_xlsx_template(self, name: str, complete: bool = True) -> Path:
        path = self.temp_path / name
        workbook = Workbook()
        workbook.active.title = "SUMMERY 01-31.01.2027"
        workbook.create_sheet("SUMMERY PTTLAO")
        operation = workbook.create_sheet("Operation")
        if complete:
            operation["V1"] = "=1+1"
        transit = workbook.create_sheet("Transit operation to TNLD")
        transit["A5"] = "Date"
        transit["B5"] = "Truck"
        if complete:
            transit["A6"] = "Header group"
            transit["A7"] = "Template date row"
            workbook.calculation.calcMode = "auto"
        else:
            workbook.calculation.calcMode = "manual"
        workbook.save(path)
        workbook.close()
        return path

    def test_routes_31_december_and_1_january_by_row_date(self) -> None:
        self.assertEqual(period_for_date("2026-12-31"), "2026-12")
        self.assertEqual(period_for_date("2027-01-01"), "2027-01")
        self.assertEqual(period_for_date("31.12.2026"), "2026-12")
        self.assertEqual(period_for_date("01.01.2027"), "2027-01")
        self.assertEqual(resolve_period(self.config, "2026-12-31"), "2026-12")
        self.assertEqual(resolve_period(self.config, {"date_s": "2027-01-01"}), "2027-01")

    def test_split_rows_by_summary_s_date_across_year_boundary(self) -> None:
        rows = [
            {"truck": "TEST-0001", "date_s": "2026-12-31"},
            {"truck": "TEST-0001", "date_s": "2027-01-01"},
            {"truck": "TEST-0001", "date_s": "2027-01-03"},
        ]
        result = split_rows_by_period(rows)
        self.assertEqual([row["date_s"] for row in result["2026-12"]], ["2026-12-31"])
        self.assertEqual([row["date_s"] for row in result["2027-01"]], ["2027-01-01", "2027-01-03"])

    def test_missing_invalid_and_unconfigured_dates_raise(self) -> None:
        for rows in ([{"truck": "TEST-0001"}], [{"date_s": "not-a-date"}]):
            with self.subTest(rows=rows), self.assertRaises(PeriodError):
                split_rows_by_period(rows)
        with self.assertRaises(PeriodError):
            resolve_period(self.config, "2027-02-01")

    def test_new_month_valid_template_adds_period_without_mutating_input(self) -> None:
        manifest = self.write_manifest("valid-template-2027-01.json", self.valid_manifest())
        config_before = json.loads(json.dumps(self.config))
        rollover_config = json.loads(json.dumps(self.config))
        rollover_config["periods"].pop("2027-01")
        result = new_month(rollover_config, "2027-01", str(manifest))
        self.assertTrue(result["ok"], result["errors"])
        self.assertEqual(result["period"], "2027-01")
        self.assertIn("2027-01", result["config"]["periods"])
        entry = result["config"]["periods"]["2027-01"]
        self.assertIn("2027-01", entry["delivery"])
        self.assertIn("2027-01", entry["transit"])
        self.assertEqual(len(entry["sync_copies"]), 1)
        self.assertEqual(rollover_config, config_before | {"periods": {"2026-12": config_before["periods"]["2026-12"]}})
        self.assertEqual(set(self.config["periods"]), {"2026-12", "2027-01"})

    def test_check_template_and_new_month_with_real_xlsx(self) -> None:
        template = self.write_xlsx_template("delivery-template-2027-01.xlsx")
        checked = check_template(str(template), "2027-01")
        self.assertTrue(checked["ok"], checked["errors"])
        rollover_config = json.loads(json.dumps(self.config))
        rollover_config["periods"].pop("2027-01")
        result = new_month(rollover_config, "2027-01", str(template))
        self.assertTrue(result["ok"], result["errors"])
        self.assertEqual(result["config"]["periods"]["2027-01"]["delivery"], str(template))

        # Real Owner file names carry a month name, not an ISO token. The
        # template path supplied to new_month must be used verbatim.
        renamed = self.temp_path / "TNLD DELIVERY NUMBER JANUARY 2027.xlsx"
        template.replace(renamed)
        token_config = json.loads(json.dumps(self.config))
        token_config["periods"].pop("2027-01")
        token_config["periods"]["2026-12"]["transit"] = str(self.temp_path / "transit-{period}.xls")
        token_config["periods"]["2026-12"]["sync_copies"] = [str(self.temp_path / "sync-{period}.xls")]
        token_config["periods"]["2026-12"]["archive_dir"] = str(self.temp_path / "archive-{period}")
        realistic = new_month(token_config, "2027-01", str(renamed))
        self.assertTrue(realistic["ok"], realistic["errors"])
        entry = realistic["config"]["periods"]["2027-01"]
        self.assertEqual(entry["delivery"], str(renamed))
        self.assertEqual(entry["transit"], str(self.temp_path / "transit-2027-01.xls"))
        self.assertEqual(entry["sync_copies"], [str(self.temp_path / "sync-2027-01.xls")])

        incomplete = self.write_xlsx_template("delivery-template-2027-01-incomplete.xlsx", complete=False)
        invalid_check = check_template(str(incomplete), "2027-01")
        self.assertFalse(invalid_check["ok"])
        self.assertTrue(any("Operation column V" in error for error in invalid_check["errors"]))
        self.assertTrue(any("headers are missing in row 6" in error for error in invalid_check["errors"]))
        self.assertTrue(any("calculation mode" in error for error in invalid_check["errors"]))
        original = json.loads(json.dumps(rollover_config))
        rejected = new_month(rollover_config, "2027-01", str(incomplete))
        self.assertFalse(rejected["ok"])
        self.assertEqual(rejected["config"], original)
        self.assertEqual(rejected["created"], [])

    def test_incomplete_manifest_rejected_with_missing_points_and_no_config_change(self) -> None:
        broken = {
            "sheet_names": ["SUMMERY 01-31.01.2027", "Operation", "Transit operation to TNLD"],
            "operation_v_formula": False,
            "transit_rows": {"5": [], "6": [], "7": []},
            "calculation": "manual",
        }
        manifest = self.write_manifest("incomplete-template.json", broken)
        rollover_config = json.loads(json.dumps(self.config))
        rollover_config["periods"].pop("2027-01")
        original = json.loads(json.dumps(rollover_config))
        result = new_month(rollover_config, "2027-01", str(manifest))
        self.assertFalse(result["ok"])
        self.assertEqual(result["config"], original)
        self.assertEqual(result["created"], [])
        self.assertTrue(any("Operation column V" in error for error in result["errors"]))
        self.assertTrue(any("headers are missing in row 5" in error for error in result["errors"]))
        self.assertTrue(any("calculation mode" in error for error in result["errors"]))

    def test_period_paths_use_only_tokens_and_refuse_realistic_ambiguous_names(self) -> None:
        self.assertEqual(
            _period_path("C:/work/{year}/{month}/delivery-{period}.xlsx", "2026-12", "2027-01"),
            "C:/work/2027/01/delivery-2027-01.xlsx",
        )
        self.assertEqual(
            _period_path("C:/work/delivery-2026-12.xlsx", "2026-12", "2027-01"),
            "C:/work/delivery-2027-01.xlsx",
        )
        realistic_paths = [
            "C:/work/TNLD DELIVERY NUMBER JANUARY 2027.xlsx",
            r"C:\work\2 transit 2026\TNLD Transit file December 2026.xls",
        ]
        for path in realistic_paths:
            with self.subTest(path=path), self.assertRaisesRegex(ValueError, "Cannot derive rollover path"):
                _period_path(path, "2026-12", "2027-01")

    def test_close_month_missing_source_copies_nothing_and_empty_sources_report_error(self) -> None:
        delivery = self.temp_path / "delivery.xlsx"
        transit = self.temp_path / "transit.xls"
        sync = self.temp_path / "sync-copy.xls"
        delivery.write_bytes(b"synthetic delivery")
        transit.write_bytes(b"synthetic transit")
        sync.write_bytes(b"synthetic sync")
        archive_dir = self.temp_path / "archive-missing"
        config = {
            "periods": {
                "2027-01": {
                    "delivery": str(delivery),
                    "transit": str(transit),
                    "sync_copies": str(self.temp_path / "missing-sync.xls"),
                    "archive_dir": str(archive_dir),
                }
            }
        }
        result = close_month(config, "2027-01")
        self.assertFalse(result["ok"])
        self.assertEqual(result["files"], [])
        self.assertTrue(result["errors"])
        self.assertFalse(archive_dir.exists())

        empty = close_month(
            {"periods": {"2027-01": {"delivery": None, "transit": None, "sync_copies": [], "archive_dir": str(archive_dir)}}},
            "2027-01",
        )
        self.assertFalse(empty["ok"])
        self.assertTrue(empty["errors"])
        self.assertIn("No archive source", empty["errors"][0])

    def test_close_month_accepts_string_sync_path_archives_readonly_and_snapshots_ledger(self) -> None:
        delivery = self.temp_path / "delivery.xlsx"
        transit = self.temp_path / "transit.xls"
        sync = self.temp_path / "sync-copy.xls"
        for path, content in ((delivery, b"synthetic delivery"), (transit, b"synthetic transit"), (sync, b"synthetic sync")):
            path.write_bytes(content)
        data_dir = self.temp_path / "data"
        data_dir.mkdir()
        ledger = data_dir / "tnld_register.db"
        connection = sqlite3.connect(ledger)
        try:
            connection.execute("CREATE TABLE ledger_probe (value TEXT)")
            connection.execute("INSERT INTO ledger_probe VALUES (?)", ("synthetic",))
            connection.commit()
        finally:
            connection.close()
        archive_dir = self.temp_path / "archive"
        config = {
            "data_dir": str(data_dir),
            "periods": {
                "2027-01": {
                    "delivery": str(delivery),
                    "transit": str(transit),
                    "sync_copies": str(sync),
                    "archive_dir": str(archive_dir),
                }
            },
        }
        result = close_month(config, "2027-01")
        self.assertTrue(result["ok"], result["errors"])
        self.assertEqual(len(result["files"]), 4)
        archived_paths = [Path(item["path"]) for item in result["files"]]
        for archived in archived_paths:
            self.assertTrue(archived.exists())
            self.assertEqual(archived.stat().st_mode & (stat.S_IWUSR | stat.S_IWGRP | stat.S_IWOTH), 0)
            self.assertEqual(len(result["files"][archived_paths.index(archived)]["sha256"]), 64)
        ledger_copy = next(path for path in archived_paths if path.suffix == ".db")
        connection = sqlite3.connect(ledger_copy)
        try:
            self.assertEqual(connection.execute("SELECT value FROM ledger_probe").fetchone()[0], "synthetic")
        finally:
            connection.close()
        self.assertTrue(delivery.exists())
        self.assertTrue(transit.exists())
        self.assertTrue(sync.exists())

    def test_example_config_has_both_periods_and_placeholder_paths(self) -> None:
        self.assertEqual(set(self.config["periods"]), {"2026-12", "2027-01"})
        for entry in self.config["periods"].values():
            self.assertIn("placeholder", entry["delivery"])
            self.assertIn("placeholder", entry["transit"])
            self.assertIn("placeholder", entry["archive_dir"])


if __name__ == "__main__":
    unittest.main()
