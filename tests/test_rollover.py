from __future__ import annotations

import json
from pathlib import Path
import tempfile
import unittest

from worker.tnld_lib.rollover import (
    PeriodError,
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

    def test_routes_31_december_and_1_january_by_row_date(self) -> None:
        self.assertEqual(period_for_date("2026-12-31"), "2026-12")
        self.assertEqual(period_for_date("2027-01-01"), "2027-01")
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
        manifest = self.write_manifest("valid-template.json", self.valid_manifest())
        config_before = json.loads(json.dumps(self.config))
        # The example already documents 2027-01; remove it from this rollover input
        # to model the configuration immediately before creating that period.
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
        self.assertEqual(self.config["periods"].keys(), {"2026-12", "2027-01"})

    def test_incomplete_template_rejected_with_missing_points_and_no_config_change(self) -> None:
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

    def test_example_config_has_both_periods_and_placeholder_paths(self) -> None:
        self.assertEqual(set(self.config["periods"]), {"2026-12", "2027-01"})
        for entry in self.config["periods"].values():
            self.assertIn("placeholder", entry["delivery"])
            self.assertIn("placeholder", entry["transit"])
            self.assertIn("placeholder", entry["archive_dir"])


if __name__ == "__main__":
    unittest.main()
