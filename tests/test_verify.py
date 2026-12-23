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
sys.path.insert(0, str(Path(__file__).resolve().parent))

from tnld_lib.excel import backup_file, excel_usable, sha256_file, sync_copy  # noqa: E402
from tnld_lib.transit import plan_transit_groups, transit_rows_from_computed  # noqa: E402
from tnld_lib.verify import (  # noqa: E402
    CHECK_NAMES,
    _coerce_excel_date,
    _dates_equal,
    _grid_values,
    _vertical_formulas,
    aggregate_checks,
    check_borders_static,
    check_old_rows_unchanged_static,
    check_old_transit_unchanged_static,
    check_sync_copies,
    check_transit_layout_static,
    is_v_formula_intact,
    is_v_nested_if_shape,
    filter_old_data_v_formulas,
    normalize_sync_copies,
    old_data_rows,
    OPERATION_FIRST_DATA_ROW,
    values_equal,
    verify_after_write,
    verify_static,
)
from tnld_lib.excel import file_snapshot, verify_saved_on_disk  # noqa: E402
from tnld_lib.transit import _set_border, _XL_CONTINUOUS, _XL_PASTE_ALL, _XL_PASTE_FORMATS, _XL_PASTE_FORMULAS_AND_NUMBER_FORMATS, _XL_WEIGHT_MEDIUM, _XL_WEIGHT_THIN, TEMPLATE_ROW_PASTE_SEQUENCE  # noqa: E402

try:
    from test_transit import SUPPLY_MAP, computed_for, synthetic_19_rows  # noqa: E402
except ImportError:  # -t . : tests is a package, sibling is tests.test_transit
    from tests.test_transit import SUPPLY_MAP, computed_for, synthetic_19_rows  # noqa: E402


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
    # transit_values B..Y will be rebuilt from complete operation values below
    # Transit A is a date object; Operation has no date col -- mapping B..Y
    # is what transit_values_match_operation compares.
    src = Path(tmpdir) / "transit.xlsx"
    dst = Path(tmpdir) / "transit-copy.xlsx"
    src.write_bytes(b"synthetic-workbook-bytes")
    sync_copy(str(src), str(dst), tmpdir)
    # Complete operation rows: all inputs (incl H..K=OK) + computed non-empty.
    complete_values = []
    for v in values:
        row = dict(v)
        row.update({"f": 30.0, "g": 0.84, "h": "OK", "i": "OK", "j": "OK", "k": "OK",
                    "n": 29.5, "o": 0.8395, "e": "x", "m": "x", "p": "x", "q": "x",
                    "r": "x", "s": "x", "t": "x", "u": "x", "v": "x", "w": "x"})
        complete_values.append(row)
    nested = '=IF(L2<0,IF(L2<-100,"big loss","loss"),"gain")'
    border_readings = {}
    for block in plan["borders"]:
        f, l = block["first_row"], block["last_row"]
        for kind in ("top", "bottom", "left", "right"):
            border_readings[(f, l, kind)] = (1, -4138)  # LS=continuous, W=medium
        if l > f:
            border_readings[(f, l, "inside_vertical")] = (1, 2)
            border_readings[(f, l, "inside_horizontal")] = (1, 2)
        for sep in block["separators"]:
            border_readings[(f, l, f"sep:{sep['after_row']}")] = (1, 2)
    old_transit = {"values": [{"A": date(2026, 12, 20), "B": "OLD"}],
                   "merges": [(140, 141, "A")],
                   "borders": {(140, 141, "bottom"): (1, -4138)}}
    import copy as _copy
    transit_path = str(src)
    # Rebuild Transit B..Y from complete Operation values (A..X -> B..Y)
    for idx, entry in enumerate(transit):
        for c in range(24):
            transit_values[idx][chr(ord("B") + c)] = complete_values[idx][chr(ord("a") + c)]
    return {
        "expected_rows": 19,
        "row_map": [{"operation_row": 149 + i, "transit_row": 148 + i, "delivery_row": 146 + i} for i in range(19)],
        "operation_values": complete_values,
        "transit_values": transit_values,
        "v_formulas": [nested] * 19,
        "old_v_formulas": [nested, nested],
        "calculation": -4105,
        "old_before": [{"A": "OLD-1", "C": 1.5}],
        "old_after": [{"A": "OLD-1", "C": 1.5}],
        "old_transit_before": _copy.deepcopy(old_transit),
        "old_transit_after": _copy.deepcopy(old_transit),
        "pttlao_before": [{"A": "PTT-OLD"}],
        "pttlao_after": [{"A": "PTT-OLD"}],
        "layout": {
            "merged_ranges": [(m["first"], m["last"], m["column"]) for m in plan["merges"]],
            "row_heights": {148 + i: 27 for i in range(19)},
            "plan": plan,
            "border_readings": border_readings,
        },
        "border_readings": border_readings,
        "expected_transit_rows": transit,
        "sync_copies": [str(dst)],  # contract list[str] of copy paths
        "transit_path": transit_path,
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
            kwargs["v_formulas"] = ['=IF(L2<0,IF(L2<-9,"a","b"),"c")'] * 18 + [12345]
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
        self.assertTrue(is_v_formula_intact('=IF(L2<0,IF(L2<-9,"a","b"),"c")'))
        self.assertFalse(is_v_formula_intact('=IF(L2<0,"loss","gain")'))  # single IF != nested
        self.assertTrue(is_v_nested_if_shape('=IF(L2<0,IF(L2<-9,"a","b"),"c")'))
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


class TestReviewFixes(unittest.TestCase):
    def test_border_constants_line_style_vs_weight(self):
        self.assertEqual(_XL_CONTINUOUS, 1)
        self.assertEqual(_XL_WEIGHT_MEDIUM, -4138)
        self.assertEqual(_XL_WEIGHT_THIN, 2)

    def test_set_border_uses_continuous_and_weight(self):
        class FakeBorder:
            LineStyle = None
            Weight = None
        class FakeRange:
            def __init__(self): self.b = FakeBorder()
            def Borders(self, idx): return self.b
        rng = FakeRange()
        _set_border(rng, 8, "medium")
        self.assertEqual((rng.b.LineStyle, rng.b.Weight), (1, -4138))
        _set_border(rng, 8, "thin")
        self.assertEqual((rng.b.LineStyle, rng.b.Weight), (1, 2))

    def test_borders_static_medium_requires_weight_not_linestyle(self):
        rows = synthetic_19_rows()
        transit = transit_rows_from_computed(computed_for(rows), rows, SUPPLY_MAP)
        plan = plan_transit_groups(transit, 148, SUPPLY_MAP)
        readings = {}
        for block in plan["borders"]:
            f, l = block["first_row"], block["last_row"]
            for kind in ("top", "bottom", "left", "right"):
                readings[(f, l, kind)] = (1, -4138)
            if l > f:
                readings[(f, l, "inside_vertical")] = (1, 2)
                readings[(f, l, "inside_horizontal")] = (1, 2)
            for sep in block["separators"]:
                readings[(f, l, f"sep:{sep['after_row']}")] = (1, 2)
        self.assertTrue(check_borders_static(readings, plan)["ok"])
        # LineStyle=-4138 (old bug) must FAIL
        bad = dict(readings)
        bad[(148, 152, "top")] = (-4138, 2)
        self.assertFalse(check_borders_static(bad, plan)["ok"])
        # Missing thin grid must fail unverified
        missing = dict(readings)
        del missing[(148, 152, "inside_vertical")]
        res = check_borders_static(missing, plan)
        self.assertFalse(res["ok"])
        self.assertIn("unverified", res["detail"])

    def test_old_transit_changed_detected(self):
        before = {"values": [{"A": 1}], "merges": [(1, 2, "A")], "borders": {(1, 2, "bottom"): (1, -4138)}}
        after = {"values": [{"A": 1}], "merges": [(1, 2, "A")], "borders": {(1, 2, "bottom"): (1, 2)}}
        self.assertFalse(check_old_transit_unchanged_static(before, after)["ok"])
        self.assertFalse(check_old_transit_unchanged_static(None, after)["ok"])

    def test_sync_copies_contract_list_of_str(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "transit.xlsx"
            dst = Path(tmp) / "transit-copy.xlsx"
            src.write_bytes(b"same")
            dst.write_bytes(b"same")
            pairs = normalize_sync_copies([str(dst)], str(src), None)
            self.assertEqual(pairs, [(str(src), str(dst))])
            self.assertTrue(check_sync_copies(pairs)["ok"])
            # bare list[str] without any source -> unverified, never ok
            self.assertFalse(check_sync_copies([str(dst)])["ok"])

    def test_delivery_unverified_without_row_map_delivery_rows(self):
        with tempfile.TemporaryDirectory() as tmp:
            kwargs = full_static_kwargs(tmp)
            kwargs["row_map"] = [{"operation_row": 149, "transit_row": 148}] * 19
            result = verify_static(**kwargs)
            self.assertFalse(result["ok"])
            chk = [c for c in result["checks"] if c["name"] == "delivery_rows_added"][0]
            self.assertFalse(chk["ok"])
            self.assertIn("unverified", chk["detail"])

    def test_transit_az_compared_against_expected_not_actual(self):
        with tempfile.TemporaryDirectory() as tmp:
            kwargs = full_static_kwargs(tmp)
            kwargs["transit_values"][0]["Z"] = "WRONG-SUPPLY"
            result = verify_static(**kwargs)
            self.assertFalse(result["ok"])
            self.assertFalse([c for c in result["checks"] if c["name"] == "transit_values_match_operation"][0]["ok"])
            kwargs2 = full_static_kwargs(tmp)
            kwargs2["transit_values"][0]["A"] = date(2026, 12, 25)
            result2 = verify_static(**kwargs2)
            self.assertFalse(result2["ok"])

    def test_operation_complete_requires_hk_ok_and_computed(self):
        with tempfile.TemporaryDirectory() as tmp:
            kwargs = full_static_kwargs(tmp)
            kwargs["operation_values"][0]["h"] = "NO"
            result = verify_static(**kwargs)
            self.assertFalse(result["ok"])
            self.assertFalse([c for c in result["checks"] if c["name"] == "operation_rows_complete"][0]["ok"])
            kwargs2 = full_static_kwargs(tmp)
            kwargs2["operation_values"][1]["v"] = ""
            result2 = verify_static(**kwargs2)
            self.assertFalse(result2["ok"])

    def test_old_v_formula_checked(self):
        with tempfile.TemporaryDirectory() as tmp:
            kwargs = full_static_kwargs(tmp)
            kwargs["old_v_formulas"] = ["typed-value"]
            result = verify_static(**kwargs)
            self.assertFalse(result["ok"])
            self.assertFalse([c for c in result["checks"] if c["name"] == "operation_v_formulas_intact"][0]["ok"])

    def test_save_verification_detects_unchanged_disk(self):
        with tempfile.TemporaryDirectory() as tmp:
            f = Path(tmp) / "wb.xlsx"
            f.write_bytes(b"before")
            before = file_snapshot(str(f))
            with self.assertRaises(RuntimeError):
                verify_saved_on_disk(str(f), before)
            f.write_bytes(b"after-changed")
            after = verify_saved_on_disk(str(f), before)
            self.assertEqual(after["sha256"], sha256_file(str(f)))


class TestOldVHeaderRows(unittest.TestCase):
    def test_first_data_row_is_8(self):
        self.assertEqual(OPERATION_FIRST_DATA_ROW, 8)

    def test_old_data_rows_exclude_headers_1_to_7(self):
        self.assertEqual(old_data_rows(149), list(range(8, 149)))
        self.assertEqual(old_data_rows(12), [8, 9, 10, 11])
        self.assertEqual(old_data_rows(8), [])

    def test_old_data_rows_intersect_data_rows_only(self):
        self.assertEqual(old_data_rows(20, data_rows=[1, 2, 8, 9, 99]), [8, 9])

    def test_filter_excludes_header_formulas(self):
        nested = '=IF(L8<0,IF(L8<-9,"a","b"),"c")'
        by_row = {r: None for r in range(1, 8)}  # headers: no formula
        by_row.update({r: nested for r in range(8, 149)})
        filtered = filter_old_data_v_formulas(by_row, 149)
        self.assertEqual(len(filtered), 141)
        self.assertTrue(all(is_v_nested_if_shape(f) for f in filtered))

    def test_verify_static_passes_with_header_rows_formula_free(self):
        # Header rows 1-7 have no V formula; data rows 8+ do. The filtered
        # old-V list must pass (this was the always-fail defect).
        with tempfile.TemporaryDirectory() as tmp:
            kwargs = full_static_kwargs(tmp)
            nested = '=IF(L8<0,IF(L8<-9,"a","b"),"c")'
            by_row = {r: None for r in range(1, 8)}
            by_row.update({r: nested for r in range(8, 149)})
            kwargs["old_v_formulas"] = filter_old_data_v_formulas(by_row, 149)
            result = verify_static(**kwargs)
            chk = [c for c in result["checks"] if c["name"] == "operation_v_formulas_intact"][0]
            self.assertTrue(chk["ok"], chk)

    def test_verify_static_still_fails_if_data_row_v_missing(self):
        with tempfile.TemporaryDirectory() as tmp:
            kwargs = full_static_kwargs(tmp)
            nested = '=IF(L8<0,IF(L8<-9,"a","b"),"c")'
            by_row = {r: nested for r in range(8, 149)}
            by_row[100] = None  # a genuine data row lost its formula
            kwargs["old_v_formulas"] = filter_old_data_v_formulas(by_row, 149)
            result = verify_static(**kwargs)
            self.assertFalse(result["ok"])
            chk = [c for c in result["checks"] if c["name"] == "operation_v_formulas_intact"][0]
            self.assertFalse(chk["ok"])


class TestExcelComHelpers(unittest.TestCase):
    def test_excel_serial_date_reads_as_real_date(self):
        self.assertEqual(_coerce_excel_date(46377.0), date(2026, 12, 21))
        self.assertTrue(_dates_equal(46377, "2026-12-21"))
        self.assertFalse(_dates_equal(46377, "2026-12-20"))

    def test_single_row_grid_unwraps_nested_tuple(self):
        class FakeRange:
            def __init__(self, raw):
                self._raw = raw
            @property
            def Value2(self):
                return self._raw
            @property
            def Formula(self):
                return self._raw
        class FakeWS:
            def __init__(self, raw):
                self._raw = raw
            def Range(self, a, b):
                return FakeRange(self._raw)
            def Cells(self, r, c):
                return (r, c)
        ws = FakeWS((("truck", "gasoil", 42000.0),))
        self.assertEqual(_grid_values(ws, 149, 149, 1, 3), [["truck", "gasoil", 42000.0]])
        col = FakeWS((('=IF(A1<0,"x","y")',), ('=IF(A2<0,"x","y")',)))
        self.assertEqual(_vertical_formulas(col, 8, 9, 22), ['=IF(A1<0,"x","y")', '=IF(A2<0,"x","y")'])


class TestPasteSequenceCopiesFormats(unittest.TestCase):
    def test_template_row_paste_uses_paste_all(self):
        self.assertEqual(_XL_PASTE_ALL, -4104)
        self.assertEqual(TEMPLATE_ROW_PASTE_SEQUENCE, (-4104,))
        # -4123 alone loses styles; -4122 alone loses formulas: neither may
        # be the ONLY paste step for a whole template row.
        self.assertNotEqual(TEMPLATE_ROW_PASTE_SEQUENCE, (_XL_PASTE_FORMULAS_AND_NUMBER_FORMATS,))
        self.assertNotEqual(TEMPLATE_ROW_PASTE_SEQUENCE, (_XL_PASTE_FORMATS,))
        self.assertIn(_XL_PASTE_ALL, TEMPLATE_ROW_PASTE_SEQUENCE)

    def test_seed_sequence_copies_formulas_and_formats(self):
        # xlPasteAll (-4104) copies everything incl. formats/styles; assert
        # the chosen constant is PasteAll (not the old -4123-only defect).
        self.assertEqual(_XL_PASTE_FORMULAS_AND_NUMBER_FORMATS, -4123)
        self.assertEqual(_XL_PASTE_FORMATS, -4122)
        for paste_type in TEMPLATE_ROW_PASTE_SEQUENCE:
            self.assertEqual(paste_type, _XL_PASTE_ALL)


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
