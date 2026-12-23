"""Synthetic tests for tnld_lib.transit pure planning functions (Linux).

19-row synthetic mix over dates 21/22/23.12.2026 and supplies
IRPC/PTTGC/Thai Oil, mirroring the real replay shape (PLAN T1) without any
customer data.  COM paths are skipped off-Windows with a clear message.
"""

import sys
import unittest
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "worker"))

from tnld_lib.excel import excel_usable  # noqa: E402
from tnld_lib.transit import (  # noqa: E402
    OPERATION_COMPUTED_COLUMNS,
    OPERATION_INPUT_COLUMNS,
    ROW_HEIGHT_PT,
    UnknownSupplyError,
    append_operation_and_transit,
    operation_inputs,
    parse_date_value,
    plan_transit_groups,
    product_display_and_fill,
    supply_canonical,
    transit_rows_from_computed,
)

SUPPLY_MAP = {"Thailoil": "Thai Oil", "PTTGC": "PTTGC", "IRPC": "IRPC", "Thai Oil": "Thai Oil"}


def make_row(i, date_s, refinery, product):
    return {
        "truck": f"TEST-{i:04d}",
        "refinery": refinery,
        "product": product,
        "quantity_l": 10000.0 + i,
        "lrt30_l": 9990.0 + i,
        "temp_orig": 30.0,
        "den_orig": 0.8400,
        "temp_recv": 29.5,
        "den_recv": 0.8395,
        "loss_gain_l": -10.0 - i,
        "date_s": date_s,
        "source_fingerprint": f"synthetic-{i:02d}",
    }


def synthetic_19_rows():
    """19 rows: 21.12 (IRPC x3, PTTGC x2), 22.12 (PTTGC x10, IRPC x2),
    23.12 (Thai Oil x1, IRPC x1).  The PTTGC 10-row block on 22.12 spans
    two refinery groups in the source but is one contiguous supply run."""
    rows = []
    rows += [make_row(i, "2026-12-21", "IRPC", "Gasoil") for i in range(1, 4)]
    rows += [make_row(i, "2026-12-21", "PTTGC", "REGULAR91") for i in range(4, 6)]
    rows += [make_row(i, "2026-12-22", "PTTGC", "REGULAR91") for i in range(6, 11)]   # group A: 5
    rows += [make_row(i, "2026-12-22", "PTTGC", "REGULAR") for i in range(11, 16)]    # group B: 5
    rows += [make_row(i, "2026-12-22", "IRPC", "Gasoil") for i in range(16, 18)]
    rows += [make_row(18, "2026-12-23", "Thailoil", "Gasoil")]  # single Thai Oil row
    rows += [make_row(19, "2026-12-23", "IRPC", "REGULAR91")]
    assert len(rows) == 19
    return rows


def computed_for(rows):
    """Synthetic computed Operation A..X values (dicts a..x)."""
    values = []
    for i, r in enumerate(rows):
        vals = {chr(ord("a") + c): f"op{i}-{chr(ord('a') + c)}" for c in range(24)}
        vals["a"] = r["truck"]
        vals["b"] = "REGULAR91" if r["product"].upper().startswith("REGULAR") else "Gasoil"
        vals["c"] = r["quantity_l"]
        vals["d"] = r["lrt30_l"]
        vals["l"] = r["loss_gain_l"]
        values.append(vals)
    return values


class TestOperationInputs(unittest.TestCase):
    def test_product_fill_colors(self):
        self.assertEqual(product_display_and_fill("REGULAR91"), ("REGULAR91", (255, 0, 0)))
        self.assertEqual(product_display_and_fill("REGULAR"), ("REGULAR91", (255, 0, 0)))
        self.assertEqual(product_display_and_fill("regular91"), ("REGULAR91", (255, 0, 0)))
        self.assertEqual(product_display_and_fill("Gasoil"), ("Gasoil", (166, 166, 166)))
        self.assertEqual(product_display_and_fill("GASOIL"), ("Gasoil", (166, 166, 166)))

    def test_unknown_product_rejected(self):
        with self.assertRaises(ValueError):
            product_display_and_fill("Diesel")

    def test_inputs_only_touch_input_columns(self):
        for row in synthetic_19_rows():
            planned = operation_inputs(row)
            cols = set(planned["cells"])
            self.assertTrue(cols <= OPERATION_INPUT_COLUMNS, cols)
            self.assertFalse(cols & OPERATION_COMPUTED_COLUMNS, cols)
            for computed in ("E", "M", "P", "Q", "R", "S", "T", "U", "V", "W", "X"):
                self.assertNotIn(computed, planned["cells"])
            self.assertEqual(planned["cells"]["H"], "OK")
            self.assertEqual(planned["cells"]["K"], "OK")

    def test_fill_excel_int(self):
        red = operation_inputs(make_row(1, "2026-12-21", "IRPC", "REGULAR91"))
        self.assertEqual(red["fill_rgb"], (255, 0, 0))
        self.assertEqual(red["fill_excel"], 255)
        grey = operation_inputs(make_row(1, "2026-12-21", "IRPC", "Gasoil"))
        self.assertEqual(grey["fill_rgb"], (166, 166, 166))
        self.assertEqual(grey["fill_excel"], 166 + 166 * 256 + 166 * 65536)

    def test_loss_gain_required_never_guessed(self):
        row = make_row(1, "2026-12-21", "IRPC", "Gasoil")
        del row["loss_gain_l"]
        with self.assertRaises(ValueError):
            operation_inputs(row)
        row["loss_gain_l"] = None
        with self.assertRaises(ValueError):
            operation_inputs(row)

    def test_loss_gain_alias_accepted(self):
        row = make_row(1, "2026-12-21", "IRPC", "Gasoil")
        del row["loss_gain_l"]
        row["loss_again_l"] = -42.5
        self.assertEqual(operation_inputs(row)["cells"]["L"], -42.5)

    def test_missing_required_field_rejected(self):
        row = make_row(1, "2026-12-21", "IRPC", "Gasoil")
        row["quantity_l"] = None
        with self.assertRaises(ValueError):
            operation_inputs(row)


class TestSupplyCanonical(unittest.TestCase):
    def test_thailoil_maps_to_thai_oil(self):
        self.assertEqual(supply_canonical("Thailoil", SUPPLY_MAP), "Thai Oil")
        self.assertEqual(supply_canonical("thailoil", SUPPLY_MAP), "Thai Oil")
        self.assertEqual(supply_canonical(" Thai Oil ", SUPPLY_MAP), "Thai Oil")
        self.assertEqual(supply_canonical("PTTGC", SUPPLY_MAP), "PTTGC")
        self.assertEqual(supply_canonical("IRPC", SUPPLY_MAP), "IRPC")

    def test_default_map_without_config(self):
        self.assertEqual(supply_canonical("Thailoil"), "Thai Oil")

    def test_unknown_supply_error(self):
        with self.assertRaises(UnknownSupplyError):
            supply_canonical("ESSO", SUPPLY_MAP)
        with self.assertRaises(UnknownSupplyError):
            supply_canonical("", SUPPLY_MAP)
        with self.assertRaises(UnknownSupplyError):
            supply_canonical(None, SUPPLY_MAP)


class TestTransitRowsFromComputed(unittest.TestCase):
    def test_operation_ax_maps_to_transit_by(self):
        rows = synthetic_19_rows()
        values = computed_for(rows)
        transit = transit_rows_from_computed(values, rows, SUPPLY_MAP)
        self.assertEqual(len(transit), 19)
        for entry, vals in zip(transit, values):
            # B..Y == Operation A..X, in order
            self.assertEqual(entry["values_b_y"], [vals[chr(ord("a") + c)] for c in range(24)])
            self.assertEqual(entry["cells"]["B"], vals["a"])
            self.assertEqual(entry["cells"]["Y"], vals["x"])
            self.assertEqual(entry["cells"]["A"], entry["date"])
            self.assertIn(entry["cells"]["Z"], {"IRPC", "PTTGC", "Thai Oil"})

    def test_thailoil_row_becomes_thai_oil(self):
        rows = synthetic_19_rows()
        transit = transit_rows_from_computed(computed_for(rows), rows, SUPPLY_MAP)
        self.assertEqual(transit[17]["cells"]["Z"], "Thai Oil")

    def test_unknown_supply_errors_before_write(self):
        rows = synthetic_19_rows()
        rows[0] = dict(rows[0], refinery="UNKNOWN-REF")
        with self.assertRaises(UnknownSupplyError):
            transit_rows_from_computed(computed_for(rows), rows, SUPPLY_MAP)

    def test_length_mismatch_rejected(self):
        rows = synthetic_19_rows()
        with self.assertRaises(ValueError):
            transit_rows_from_computed(computed_for(rows)[:-1], rows, SUPPLY_MAP)


class TestPlanTransitGroups(unittest.TestCase):
    def setUp(self):
        self.rows = synthetic_19_rows()
        self.transit = transit_rows_from_computed(computed_for(self.rows), self.rows, SUPPLY_MAP)
        self.start = 148  # mirrors PLAN T1: Transit rows 148-166
        self.plan = plan_transit_groups(self.transit, self.start, SUPPLY_MAP)

    def test_date_groups(self):
        groups = self.plan["date_groups"]
        self.assertEqual(
            [(g["date_s"], g["first"], g["last"], g["count"]) for g in groups],
            [("2026-12-21", 148, 152, 5), ("2026-12-22", 153, 164, 12), ("2026-12-23", 165, 166, 2)],
        )

    def test_date_merges_once_per_date_within_new_rows(self):
        date_merges = [m for m in self.plan["merges"] if m["kind"] == "date"]
        self.assertEqual(
            [(m["first"], m["last"]) for m in date_merges],
            [(148, 152), (153, 164), (165, 166)],
        )
        self.assertTrue(all(m["column"] == "A" for m in date_merges))

    def test_pttgc_ten_rows_stays_one_z_run(self):
        runs = [r for r in self.plan["supply_runs"] if r["supply"] == "PTTGC" and r["date_s"] == "2026-12-22"]
        self.assertEqual(len(runs), 1)
        self.assertEqual((runs[0]["first"], runs[0]["last"], runs[0]["count"]), (153, 162, 10))

    def test_thai_oil_single_row_unmerged(self):
        runs = [r for r in self.plan["supply_runs"] if r["supply"] == "Thai Oil"]
        self.assertEqual(len(runs), 1)
        self.assertEqual(runs[0]["count"], 1)
        z_merges = [m for m in self.plan["merges"] if m["kind"] == "supply"]
        self.assertFalse(any(m["supply"] == "Thai Oil" for m in z_merges))

    def test_no_z_merge_across_date_boundary(self):
        # IRPC ends 21.12 (148-150), appears again 22.12 (163-164) and
        # 23.12 (166): each must be its own run/merge, never one big merge.
        irpc_runs = [r for r in self.plan["supply_runs"] if r["supply"] == "IRPC"]
        self.assertEqual(
            [(r["date_s"], r["first"], r["last"]) for r in irpc_runs],
            [("2026-12-21", 148, 150), ("2026-12-22", 163, 164), ("2026-12-23", 166, 166)],
        )
        for m in self.plan["merges"]:
            if m["kind"] != "supply":
                continue
            dates = {e["date"] for e in self.plan["entries"] if m["first"] <= e["row"] <= m["last"]}
            self.assertEqual(len(dates), 1, m)
        # PTTGC on 21.12 (151-152) must not merge with PTTGC on 22.12 (153-162)
        z_merges = [(m["first"], m["last"]) for m in self.plan["merges"] if m["kind"] == "supply"]
        self.assertIn((151, 152), z_merges)
        self.assertIn((153, 162), z_merges)
        self.assertNotIn((151, 162), z_merges)

    def test_supply_run_sequence(self):
        self.assertEqual(
            [(r["supply"], r["count"]) for r in self.plan["supply_runs"]],
            [("IRPC", 3), ("PTTGC", 2), ("PTTGC", 10), ("IRPC", 2), ("Thai Oil", 1), ("IRPC", 1)],
        )

    def test_medium_border_boundaries_per_date_block(self):
        borders = self.plan["borders"]
        self.assertEqual(len(borders), 3)
        for block, (first, last) in zip(borders, [(148, 152), (153, 164), (165, 166)]):
            self.assertEqual((block["first_row"], block["last_row"]), (first, last))
            self.assertEqual((block["col_first"], block["col_last"]), (1, 26))  # A..Z
            self.assertEqual(block["outer"], "medium")
            self.assertEqual(block["edges"]["left"], {"style": "medium", "col_first": 1, "col_last": 1})
            self.assertEqual(block["edges"]["right"], {"style": "medium", "col_first": 26, "col_last": 26})
            self.assertEqual(block["inner_grid"], {"style": "thin", "col_first": 2, "col_last": 25})
        # Thin separators only between different Z runs inside the same date:
        # 21.12: after IRPC run (150); 22.12: after PTTGC run (162); 23.12: after Thai Oil (165).
        seps = [[s["after_row"] for s in b["separators"]] for b in borders]
        self.assertEqual(seps, [[150], [162], [165]])

    def test_row_height_27pt(self):
        self.assertEqual(self.plan["row_height"], 27)
        self.assertEqual(ROW_HEIGHT_PT, 27)

    def test_parse_date_value(self):
        self.assertEqual(parse_date_value("2026-12-21"), date(2026, 12, 21))
        self.assertEqual(parse_date_value("21.12.2026"), date(2026, 12, 21))
        with self.assertRaises(ValueError):
            parse_date_value("")


@unittest.skipUnless(excel_usable(), "Excel COM unavailable off-Windows: COM write path skipped on Linux/cloud")
class TestComPath(unittest.TestCase):
    def test_append_operation_and_transit_com(self):
        result = append_operation_and_transit(
            "unused.xlsx", "2026-12", synthetic_19_rows()[:1], {"supply_map": SUPPLY_MAP}, "/tmp"
        )
        self.assertIn("ok", result)


if __name__ == "__main__":
    unittest.main(verbosity=2)
