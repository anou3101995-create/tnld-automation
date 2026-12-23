"""Synthetic tests for tnld_lib.verify (Linux; no Excel required).

Key contract: verification NEVER returns ok on unverified data -- any
missing snapshot, missing sync copy, or off-Windows COM attempt yields
``ok=False`` with detail ``"unverified"``.
"""

import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "worker"))

from tnld_lib.excel import backup_file, excel_usable, sha256_file, sync_copy  # noqa: E402
from tnld_lib.transit import plan_transit_groups, transit_rows_from_computed  # noqa: E402
from tnld_lib.verify import (  # noqa: E402
    CHECK_NAMES,
    aggregate_checks,
    check_old_rows_unchanged_static,
    check_sync_copies,
    check_transit_layout_static,
    is_v_formula_intact,
    values_equal,
    verify_after_write,
    verify_static,
)

from test_transit import SUPPLY_MAP, computed_for, synthetic_19_rows  # noqa: E402


def full_static_kwargs(tmpdir):
    """A complete, passing verify_static snapshot set (synthetic)."""
    rows = synthetic_19_rows()
    values = computed_for(rows)
    transit = transit_rows_from_computed(values, rows, SUPPLY_MAP)
    plan = plan_transit_groups(transit, 148, SUPPLY_MAP)
    transit_values = []
    for entry in transit:
        row_vals = {chr(ord("A") + c - 1): entry["cells"][chr(ord("A") + c - 1)] for c in range(1, 27)}
        transit_values.append(row_vals)
    # Transit A is a date object; Operation has no date col -- mapping B..Y
    # is what transit_values_match_operation compares.
    src = Path(tmpdir) / "src.xlsx"
    dst = Path(tmpdir) / "dst.xlsx"
    src.write_bytes(b"synthetic-workbook-bytes")
    sync_copy(str(src), str(dst), tmpdir)
    return {
        "expected_rows": 19,
        "operation_values": values,
        "transit_values": transit_values,
        "v_formulas": ['=IF(L2<0,"loss","gain")'] * 19,
        "calculation": -4105,
        "old_before": [{"A": "OLD-1", "C": 1.5}],
        "old_after": [{"A": "OLD-1", "C": 1.5}],
        "pttlao_before": [{"A": "PTT-OLD"}],
        "pttlao_after": [{"A": "PTT-OLD"}],
        "layout": {
            "merged_ranges": [(m["first"], m["last"], m["column"]) for m in plan["merges"]],
            "row_heights": {148 + i: 27 for i in range(19)},
            "plan": plan,
        },
        "sync_copies": [(str(src), str(dst))],
        "delivery_rows_added": True,
    }


class TestAggregateNeverFakesPass(unittest.TestCase):
    def test_empty_checks_not_ok(self):
        self.assertFalse(aggregate_checks([]))

    def test_unverified_detail_not_ok(self):
        self.assertFalse(aggregate_checks([{"name": "x", "ok": True, "detail": "unverified"}]))
        self.assertFalse(aggregate_checks([{"name": "x", "ok": False, "detail": "unverified"}]))

    def test_all_pass_ok(self):
        self.assertTrue(aggregate_checks([
            {"name": "a", "ok": True, "detail": "fine"},
            {"name": "b", "ok": True, "detail": "fine"},
        ]))

    def test_one_failure_not_ok(self):
        self.assertFalse(aggregate_checks([
            {"name": "a", "ok": True, "detail": "fine"},
            {"name": "b", "ok": False, "detail": "bad"},
        ]))


class TestVerifyStatic(unittest.TestCase):
    def test_all_snapshots_pass(self):
        with tempfile.TemporaryDirectory() as tmp:
            result = verify_static(**full_static_kwargs(tmp))
            self.assertTrue(result["ok"], result["errors"])
            self.assertEqual([c["name"] for c in result["checks"]], list(CHECK_NAMES))
            self.assertTrue(all(c["ok"] for c in result["checks"]))

    def test_no_snapshots_all_unverified_never_ok(self):
        result = verify_static()
        self.assertFalse(result["ok"])
        self.assertEqual(len(result["checks"]), len(CHECK_NAMES))
        self.assertTrue(all(not c["ok"] for c in result["checks"]))
        self.assertTrue(any("unverified" in c["detail"] for c in result["checks"]))

    def test_missing_one_snapshot_fails_overall(self):
        with tempfile.TemporaryDirectory() as tmp:
            kwargs = full_static_kwargs(tmp)
            kwargs["v_formulas"] = None
            result = verify_static(**kwargs)
            self.assertFalse(result["ok"])
            bad = [c for c in result["checks"] if not c["ok"]]
            self.assertEqual([c["name"] for c in bad], ["operation_v_formulas_intact"])

    def test_typed_v_value_fails_formula_check(self):
        with tempfile.TemporaryDirectory() as tmp:
            kwargs = full_static_kwargs(tmp)
            kwargs["v_formulas"] = ['=IF(A1,"x","y")'] * 18 + [12345]
            result = verify_static(**kwargs)
            self.assertFalse(result["ok"])

    def test_wrong_calculation_fails(self):
        with tempfile.TemporaryDirectory() as tmp:
            kwargs = full_static_kwargs(tmp)
            kwargs["calculation"] = -4135  # manual
            result = verify_static(**kwargs)
            self.assertFalse(result["ok"])
            self.assertFalse([c for c in result["checks"] if c["name"] == "calculation_automatic"][0]["ok"])

    def test_transit_mismatch_detected(self):
        with tempfile.TemporaryDirectory() as tmp:
            kwargs = full_static_kwargs(tmp)
            kwargs["transit_values"][3]["C"] = "tampered"
            result = verify_static(**kwargs)
            self.assertFalse(result["ok"])
            self.assertFalse([c for c in result["checks"] if c["name"] == "transit_values_match_operation"][0]["ok"])

    def test_layout_z_merge_across_dates_detected(self):
        with tempfile.TemporaryDirectory() as tmp:
            kwargs = full_static_kwargs(tmp)
            kwargs["layout"]["merged_ranges"].append((151, 162, "Z"))  # PTTGC across 21->22.12
            result = verify_static(**kwargs)
            self.assertFalse(result["ok"])
            self.assertFalse([c for c in result["checks"] if c["name"] == "transit_layout"][0]["ok"])


class TestStaticHelpers(unittest.TestCase):
    def test_is_v_formula_intact(self):
        self.assertTrue(is_v_formula_intact('=IF(L2<0,"loss","gain")'))
        self.assertFalse(is_v_formula_intact("12345"))
        self.assertFalse(is_v_formula_intact(None))
        self.assertFalse(is_v_formula_intact(""))

    def test_values_equal(self):
        self.assertTrue(values_equal(1.5, 1.5000000001))
        self.assertTrue(values_equal(None, None))
        self.assertTrue(values_equal(date(2026, 12, 21), date(2026, 12, 21)))
        self.assertFalse(values_equal(1.5, 2.5))
        self.assertFalse(values_equal(None, 0))

    def test_old_rows_changed_detected(self):
        result = check_old_rows_unchanged_static([{"A": 1}], [{"A": 2}])
        self.assertFalse(result["ok"])
        unverified = check_old_rows_unchanged_static(None, [{"A": 1}])
        self.assertFalse(unverified["ok"])
        self.assertIn("unverified", unverified["detail"])

    def test_sync_copies(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "a.bin"
            dst = Path(tmp) / "b.bin"
            src.write_bytes(b"same-bytes")
            sync_copy(str(src), str(dst), tmp)
            self.assertTrue(check_sync_copies([(str(src), str(dst))])["ok"])
            dst.write_bytes(b"different")
            self.assertFalse(check_sync_copies([(str(src), str(dst))])["ok"])
            self.assertFalse(check_sync_copies(None)["ok"])
            self.assertIn("unverified", check_sync_copies(None)["detail"])

    def test_layout_helper_unverified_without_plan(self):
        result = check_transit_layout_static([], {}, None)
        self.assertFalse(result["ok"])
        self.assertIn("unverified", result["detail"])

    def test_backup_and_hash_helpers(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "wb.xlsx"
            src.write_bytes(b"synthetic")
            info = backup_file(str(src), str(Path(tmp) / "backups"))
            self.assertEqual(info["sha256"], sha256_file(str(src)))
            self.assertTrue(Path(info["dst"]).is_file())


@unittest.skipUnless(excel_usable(), "Excel COM unavailable off-Windows: verify_after_write COM path skipped on Linux/cloud")
class TestComVerifyPath(unittest.TestCase):
    def test_verify_after_write_com(self):
        result = verify_after_write("unused.xlsx", "unused.xlsx", "2026-12", 0, [])
        self.assertIn("ok", result)


class TestVerifyAfterWriteOffWindows(unittest.TestCase):
    @unittest.skipIf(excel_usable(), "Windows with Excel: off-Windows expectation does not apply")
    def test_off_windows_never_ok(self):
        result = verify_after_write("nope.xlsx", "nope.xlsx", "2026-12", 19, [])
        self.assertFalse(result["ok"])
        self.assertEqual([c["name"] for c in result["checks"]], list(CHECK_NAMES))
        self.assertTrue(all("unverified" in c["detail"] for c in result["checks"]))


if __name__ == "__main__":
    unittest.main(verbosity=2)
