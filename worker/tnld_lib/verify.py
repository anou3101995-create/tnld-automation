"""Post-write verification (INTERFACES section 8).

``verify_after_write`` reopens the saved workbooks read-only in a fresh
hidden Excel instance and runs every check.  A check that cannot run is
reported ``ok=False`` with detail ``"unverified"`` -- ``ok`` is True only
when every check truly passed.  Pure helpers (:func:`aggregate_checks`,
:func:`values_equal`, :func:`check_transit_layout_static`,
:func:`check_sync_copies`, :func:`check_borders_static`) are Excel-free so
they are unit-tested on Linux.

Border reality (real Excel): a medium border reads ``LineStyle=1``
(xlContinuous) with ``Weight=-4138`` (xlMedium); thin reads
``LineStyle=1, Weight=2``.  ``LineStyle`` is NEVER -4138.  Verification
therefore checks ``Weight`` (and LineStyle==1), including the thin inner
grid B..Y and the Z-run separators; anything unchecked stays unverified.

Check names (stable contract):

``delivery_rows_added``, ``operation_rows_complete``,
``operation_v_formulas_intact``, ``calculation_automatic``,
``transit_values_match_operation``, ``transit_layout``,
``old_rows_unchanged``, ``pttlao_untouched``, ``sync_copies_sha256``.

Return shape: ``{"ok": bool, "checks": [{"name","ok","detail"}],
"errors": [str], "hashes": {path: sha256}}``.
"""

from __future__ import annotations

import math
import os
import re
import shutil
import sys
import tempfile
from datetime import date, datetime, timedelta

from .excel import ExcelUnavailableError, excel_app, sha256_file
from .transit import (
    OPERATION_SHEET,
    ROW_HEIGHT_PT,
    TRANSIT_SHEET,
    is_v_nested_if_shape,
    plan_transit_groups,
    transit_rows_from_computed,
)

__all__ = [
    "CHECK_NAMES",
    "verify_after_write",
    "verify_static",
    "aggregate_checks",
    "values_equal",
    "check_transit_layout_static",
    "check_sync_copies",
    "check_old_rows_unchanged_static",
    "check_borders_static",
    "check_old_transit_unchanged_static",
    "old_data_rows",
    "filter_old_data_v_formulas",
    "OPERATION_FIRST_DATA_ROW",
    "is_v_formula_intact",
    "is_v_nested_if_shape",
    "normalize_sync_copies",
]

CHECK_NAMES = (
    "delivery_rows_added",
    "operation_rows_complete",
    "operation_v_formulas_intact",
    "calculation_automatic",
    "transit_values_match_operation",
    "transit_layout",
    "old_rows_unchanged",
    "pttlao_untouched",
    "sync_copies_sha256",
)

_XL_CALCULATION_AUTOMATIC = -4105
_XL_CONTINUOUS = 1  # xlContinuous LineStyle for every solid border
_XL_WEIGHT_MEDIUM = -4138  # xlMedium Weight
_XL_WEIGHT_THIN = 2  # xlThin Weight
_XL_MEDIUM = _XL_WEIGHT_MEDIUM  # back-compat alias
_XL_THIN = _XL_WEIGHT_THIN
_EDGE_LEFT, _EDGE_TOP, _EDGE_BOTTOM, _EDGE_RIGHT = 7, 8, 9, 10
_INSIDE_VERTICAL, _INSIDE_HORIZONTAL = 11, 12

#: Operation sheet header occupies rows 1..7; the first data row is 8
#: (on the real file only V8:V148 hold the nested-IF formula).  The
#: old-row V check must therefore NEVER include rows 1..7.
OPERATION_FIRST_DATA_ROW = 8


def old_data_rows(first_new_row: int, first_data_row: int = OPERATION_FIRST_DATA_ROW,
                  data_rows=None) -> list[int]:
    """Actual old Operation DATA row numbers (< *first_new_row*).

    Starts at *first_data_row* (8 by default -- rows 1..7 are headers and
    hold no V formula).  When *data_rows* (iterable of row numbers known
    to be data rows) is given, intersect with it so only genuine data
    rows are returned.
    """
    rows = list(range(int(first_data_row), int(first_new_row)))
    if data_rows is not None:
        allowed = {int(r) for r in data_rows}
        rows = [r for r in rows if r in allowed]
    return rows


def filter_old_data_v_formulas(formulas_by_row: dict, first_new_row: int,
                               first_data_row: int = OPERATION_FIRST_DATA_ROW,
                               data_rows=None) -> list:
    """V formulas for old DATA rows only, from a ``{row: formula}`` map.

    Header rows (1..7) and any non-data row are excluded even when present
    in the map.  Missing data-row entries yield ``None`` (which the V
    shape check then correctly rejects).
    """
    return [
        formulas_by_row.get(r)
        for r in old_data_rows(first_new_row, first_data_row, data_rows)
    ]


def _check(name: str, ok: bool, detail: str = "") -> dict:
    return {"name": name, "ok": bool(ok), "detail": detail}


def aggregate_checks(checks: list[dict]) -> bool:
    """True only when *checks* is non-empty and every check passed.

    Any missing/failed/unverified check (``ok`` falsy or detail
    ``"unverified"``) makes the aggregate False -- never fake a pass.
    """
    if not checks:
        return False
    for c in checks:
        if not c.get("ok"):
            return False
        if str(c.get("detail", "")).strip().lower() == "unverified":
            return False
    return True


def values_equal(a, b) -> bool:
    """Numeric-tolerant equality for cell values (None-safe)."""
    if a is None and b is None:
        return True
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        if isinstance(a, float) and math.isnan(a):
            return b is None or (isinstance(b, float) and math.isnan(b))
        return math.isclose(float(a), float(b), rel_tol=0, abs_tol=1e-9)
    if isinstance(a, datetime):
        a = a.date()
    if isinstance(b, datetime):
        b = b.date()
    if isinstance(a, date) and isinstance(b, date):
        return a == b
    return str(a).strip() == str(b).strip()


# ---------------------------------------------------------------------------
# Pure/static check helpers (Linux-testable)
# ---------------------------------------------------------------------------

def is_v_formula_intact(formula) -> bool:
    """True when a column-V cell still holds a nested-IF formula.

    Shape rule (review fix): must start with ``=`` and contain a nested IF
    (at least two ``IF(`` -- the template V formula is a nested IF).  A
    typed value, a plain ``=A1`` or a single-IF formula is NOT intact.
    """
    return is_v_nested_if_shape(formula)


def normalize_sync_copies(sync_copies, transit_path=None, delivery_path=None) -> list:
    """Normalize sync copies to ``[(src, dst), ...]`` pairs.

    Contract form is ``list[str]`` of destination copy paths: each dst is
    paired with its source workbook of the same kind (matched by stem:
    a dst containing "transit"/"delivery" or sharing the source stem).
    Also accepts explicit ``(src, dst)`` pairs / ``{"src","dst"}`` dicts.
    A bare path that cannot be paired is kept with ``src=None`` so the
    check fails as unverified instead of being silently skipped.
    """
    if not sync_copies:
        return []
    sources = [p for p in (transit_path, delivery_path) if p]
    pairs = []
    for item in sync_copies:
        if isinstance(item, dict):
            pairs.append((item.get("src"), item.get("dst") or item.get("path")))
        elif isinstance(item, (list, tuple)) and len(item) >= 2:
            pairs.append((item[0], item[1]))
        else:
            dst = str(item)
            src = None
            dst_stem = os.path.splitext(os.path.basename(dst))[0].lower()
            for cand in sources:
                cand_stem = os.path.splitext(os.path.basename(str(cand)))[0].lower()
                if cand_stem and cand_stem in dst_stem:
                    src = cand
                    break
                if "transit" in dst_stem and "transit" in cand_stem:
                    src = cand
                    break
                if "delivery" in dst_stem and "delivery" in cand_stem:
                    src = cand
                    break
            if src is None and len(sources) == 1:
                src = sources[0]
            pairs.append((src, dst))
    return pairs


def check_sync_copies(sync_copies) -> dict:
    """Compare sha256 of sync-copy pairs (pure file check).

    Accepts the contract ``list[str]`` of copy paths (paired via
    :func:`normalize_sync_copies` when sources are given through
    ``verify_static``/``verify_after_write``), explicit ``(src, dst)``
    pairs, or ``{"src","dst"}`` dicts.  Unpaired/empty input is unverified.
    """
    pairs = normalize_sync_copies(sync_copies) if sync_copies else []
    # normalize without sources keeps explicit pairs intact; bare paths
    # stay unpaired (src None) and fail below as unverified.
    if not pairs:
        return _check("sync_copies_sha256", False, "unverified: no sync copies given")
    problems = []
    for src, dst in pairs:
        if not src:
            problems.append(f"unverified: sync copy {dst!r} has no source workbook to compare")
            continue
        if not src or not dst or not os.path.isfile(str(src)) or not os.path.isfile(str(dst)):
            problems.append(f"missing copy pair: {src!r} -> {dst!r}")
            continue
        if sha256_file(str(src)) != sha256_file(str(dst)):
            problems.append(f"sha256 mismatch: {src} != {dst}")
    if problems:
        return _check("sync_copies_sha256", False, "; ".join(problems))
    return _check("sync_copies_sha256", True, f"{len(pairs)} copy pair(s) sha256 match")


def check_old_rows_unchanged_static(before_values, after_values) -> dict:
    """Compare old-row values (``before`` vs ``after`` snapshots)."""
    if before_values is None or after_values is None:
        return _check("old_rows_unchanged", False, "unverified: no before snapshot")
    if len(before_values) != len(after_values):
        return _check(
            "old_rows_unchanged", False,
            f"row count changed: {len(before_values)} -> {len(after_values)}",
        )
    for i, (before_row, after_row) in enumerate(zip(before_values, after_values)):
        for key in set(before_row) | set(after_row):
            if not values_equal(before_row.get(key), after_row.get(key)):
                return _check(
                    "old_rows_unchanged", False,
                    f"old row {i} col {key} changed: {before_row.get(key)!r} -> {after_row.get(key)!r}",
                )
    return _check("old_rows_unchanged", True, f"{len(before_values)} old row(s) unchanged")


def _border_tuple(value):
    """Normalize a border reading to ``(line_style, weight)`` or ``None``.

    Accepts ``(LineStyle, Weight)`` tuples, ``{"line_style","weight"}``
    dicts, or a bare weight int (legacy snapshots: LineStyle assumed 1).
    """
    if value is None:
        return None
    if isinstance(value, dict):
        ls = value.get("line_style", value.get("LineStyle", _XL_CONTINUOUS))
        wt = value.get("weight", value.get("Weight"))
        return (ls, wt)
    if isinstance(value, (list, tuple)) and len(value) >= 2:
        return (value[0], value[1])
    return (_XL_CONTINUOUS, value)


def _border_matches(value, style: str) -> bool:
    parsed = _border_tuple(value)
    if parsed is None:
        return False
    line_style, weight = parsed
    if line_style is not None and int(line_style) != _XL_CONTINUOUS:
        return False
    if weight is None:
        return False
    expected = _XL_WEIGHT_MEDIUM if style == "medium" else _XL_WEIGHT_THIN
    return int(weight) == expected


def check_borders_static(border_readings, plan) -> dict:
    """Validate border readings against a transit plan (pure).

    *border_readings*: ``{(first_row,last_row,kind): (LineStyle, Weight)}``
    with kind in ``top/bottom/left/right`` (medium box), ``inside_vertical``/
    ``inside_horizontal`` (thin grid B..Y) and ``sep:<after_row>`` (thin
    Z-run separators), OR a dict keyed by those kind strings per block via
    ``{(first,last): {kind: reading}}``.  Returns a ``transit_layout``-style
    check dict named ``transit_borders``; missing readings => unverified.
    """
    if plan is None or border_readings is None:
        return _check("transit_borders", False, "unverified: no border readings/plan")
    problems = []
    def get(first, last, kind):
        if (first, last, kind) in border_readings:
            return border_readings[(first, last, kind)]
        block_map = border_readings.get((first, last))
        if isinstance(block_map, dict) and kind in block_map:
            return block_map[kind]
        return border_readings.get(kind)
    for block in plan["borders"]:
        first, last = block["first_row"], block["last_row"]
        for kind in ("top", "bottom", "left", "right"):
            reading = get(first, last, kind)
            if reading is None:
                problems.append(f"unverified: border {kind} {first}:{last} not read")
            elif not _border_matches(reading, "medium"):
                problems.append(f"border {kind} {first}:{last} expected medium (LS=1,W=-4138) got {reading!r}")
        if last > first:
            for kind in ("inside_vertical", "inside_horizontal"):
                reading = get(first, last, kind)
                if reading is None:
                    problems.append(f"unverified: thin grid {kind} {first}:{last} not read")
                elif not _border_matches(reading, "thin"):
                    problems.append(f"thin grid {kind} {first}:{last} expected thin (LS=1,W=2) got {reading!r}")
        for sep in block["separators"]:
            reading = get(first, last, f"sep:{sep['after_row']}")
            if reading is None:
                reading = border_readings.get(f"sep:{sep['after_row']}")
            if reading is None:
                problems.append(f"unverified: separator after row {sep['after_row']} not read")
            elif not _border_matches(reading, "thin"):
                problems.append(f"separator after row {sep['after_row']} expected thin got {reading!r}")
    if problems:
        return _check("transit_borders", False, "; ".join(problems))
    return _check("transit_borders", True, "medium box + thin grid + separators as planned")


def check_old_transit_unchanged_static(before, after) -> dict:
    """Compare old Transit rows/merges/borders snapshots (before vs after).

    Each snapshot: ``{"values": [...], "merges": [(first,last,col)],
    "borders": {(first,last,kind): reading}}`` (borders optional; when
    present on both sides they must match exactly by Weight/LineStyle).
    """
    if before is None or after is None:
        return _check("old_rows_unchanged", False, "unverified: no old Transit snapshot")
    values_check = check_old_rows_unchanged_static(before.get("values"), after.get("values"))
    if not values_check["ok"]:
        return values_check
    b_merges = {(int(a), int(b), str(c).upper()) for a, b, c in (before.get("merges") or [])}
    a_merges = {(int(a), int(b), str(c).upper()) for a, b, c in (after.get("merges") or [])}
    if b_merges != a_merges:
        return _check("old_rows_unchanged", False,
                      f"old Transit merges changed: added={sorted(a_merges-b_merges)} removed={sorted(b_merges-a_merges)}")
    b_borders, a_borders = before.get("borders"), after.get("borders")
    if b_borders is not None or a_borders is not None:
        if b_borders is None or a_borders is None:
            return _check("old_rows_unchanged", False, "unverified: old Transit borders snapshot incomplete")
        if set(b_borders) != set(a_borders):
            return _check("old_rows_unchanged", False, "old Transit border keys changed")
        for key in b_borders:
            if _border_tuple(b_borders[key]) != _border_tuple(a_borders[key]):
                return _check("old_rows_unchanged", False, f"old Transit border {key} changed")
    return _check("old_rows_unchanged", True, "old Transit rows/merges/borders unchanged")


def check_transit_layout_static(merged_ranges, row_heights, plan) -> dict:
    """Validate merges/heights against a :func:`plan_transit_groups` plan.

    *merged_ranges*: iterable of ``(first_row, last_row, col_letter)``.
    *row_heights*: ``{row: height_pt}`` for the new rows.
    """
    if plan is None:
        return _check("transit_layout", False, "unverified: no layout plan")
    actual = {(int(a), int(b), str(c).upper()) for a, b, c in merged_ranges}
    expected = {(m["first"], m["last"], m["column"]) for m in plan["merges"]}
    problems = []
    for first, last, col in sorted(expected - actual):
        problems.append(f"missing merge {col}{first}:{col}{last}")
    for first, last, col in sorted(actual - expected):
        problems.append(f"unexpected merge {col}{first}:{col}{last}")
    # No supply (Z) merge may span a date boundary in the actual sheet.
    for first, last, col in actual:
        if col != "Z":
            continue
        dates = {e["date"] for e in plan["entries"] if first <= e["row"] <= last}
        if len(dates) > 1:
            problems.append(f"Z merge {first}:{last} crosses a date boundary")
    for entry in plan["entries"]:
        height = row_heights.get(entry["row"])
        if height is None or abs(float(height) - ROW_HEIGHT_PT) > 0.01:
            problems.append(f"row {entry['row']} height {height!r} != {ROW_HEIGHT_PT}pt")
    if problems:
        return _check("transit_layout", False, "; ".join(problems))
    return _check(
        "transit_layout", True,
        f"{len(expected)} merge(s) as planned, all new rows {ROW_HEIGHT_PT}pt",
    )


_OPERATION_INPUT_KEYS = ("a", "b", "c", "d", "f", "g", "h", "i", "j", "k", "l", "n", "o")
_OPERATION_COMPUTED_KEYS = ("e", "m", "p", "q", "r", "s", "t", "u", "v", "w", "x")


def _expected_transit_date_supply(expected_transit_rows, i: int):
    """(date, supply) expected for transit row *i*, or (None, None)."""
    if not expected_transit_rows or i >= len(expected_transit_rows):
        return None, None
    entry = expected_transit_rows[i]
    if isinstance(entry, dict):
        cells = entry.get("cells") or {}
        exp_date = entry.get("date", cells.get("A"))
        exp_supply = entry.get("supply", cells.get("Z"))
        return exp_date, exp_supply
    return None, None


def _excel_serial_to_date(value):
    """Convert an Excel date serial (Value2 of a date cell) to a date."""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return None
    number = float(value)
    if not (1 <= number < 2958466):
        return None
    return (datetime(1899, 12, 30) + timedelta(days=number)).date()


def _coerce_excel_date(value):
    """Best-effort conversion of a COM Value2 reading to a ``date``."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    serial = _excel_serial_to_date(value)
    if serial is not None:
        return serial
    if isinstance(value, str):
        text = value.strip()
        for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d-%b-%y", "%d-%b-%Y", "%d/%m/%Y"):
            try:
                return datetime.strptime(text, fmt).date()
            except ValueError:
                continue
    return value


def _dates_equal(a, b) -> bool:
    if a is None or b is None:
        return a is None and b is None
    def _to_date(v):
        return _coerce_excel_date(v)
    return _to_date(a) == _to_date(b)


def verify_static(expected_rows: int = 0, row_map=None, operation_values=None,
                  transit_values=None, v_formulas=None, calculation=None,
                  old_before=None, old_after=None, pttlao_before=None,
                  pttlao_after=None, layout=None, sync_copies=None,
                  delivery_rows_added=None, expected_transit_rows=None,
                  old_transit_before=None, old_transit_after=None,
                  old_v_formulas=None, border_readings=None,
                  transit_path=None, delivery_path=None,
                  expected_operation_inputs=None) -> dict:
    """Run every check that can be decided from in-memory snapshots.

    Anything not supplied is reported ``unverified`` (never a fake pass).
    Used by the Linux tests and as the aggregation core of
    :func:`verify_after_write`.

    Review fixes honoured here: ``operation_rows_complete`` checks ALL
    written inputs (incl. H..K="OK") and non-empty computed columns;
    ``operation_v_formulas_intact`` requires the nested-IF shape on new
    AND old rows; ``transit_values_match_operation`` compares Transit
    A (date) and Z (supply) against *expected_transit_rows* (never derived
    from the actual A/Z); ``old_rows_unchanged`` also covers old Transit
    rows/merges/borders when snapshots are given; ``sync_copies`` accepts
    the contract ``list[str]``; ``delivery_rows_added`` only passes when
    *row_map* actually carries delivery rows (else unverified).
    """
    checks: list[dict] = []
    errors: list[str] = []

    def add(check: dict) -> None:
        checks.append(check)
        if not check["ok"]:
            errors.append(f"{check['name']}: {check['detail'] or 'failed'}")

    # delivery_rows_added: pass ONLY when row_map carries delivery rows.
    row_map = row_map or []
    has_delivery_map = bool(row_map) and all(
        isinstance(m, dict) and m.get("delivery_row") not in (None, "")
        for m in row_map
    )
    if delivery_rows_added is None or not has_delivery_map:
        add(_check("delivery_rows_added", False,
                   "unverified: row_map carries no delivery_row entries"))
    else:
        add(_check(
            "delivery_rows_added", bool(delivery_rows_added),
            "delivery rows present" if delivery_rows_added else "no delivery rows added",
        ))

    # operation_rows_complete: all inputs incl H..K=OK + computed non-empty.
    if operation_values is None:
        add(_check("operation_rows_complete", False, "unverified"))
    else:
        problems = []
        if len(operation_values) < int(expected_rows or 0):
            problems.append(f"only {len(operation_values)} operation rows, expected {expected_rows}")
        for i, v in enumerate(operation_values):
            def _get(k, _v=v):
                return _v.get(k, _v.get(k.upper()))
            for key in _OPERATION_INPUT_KEYS:
                if _get(key) in (None, ""):
                    problems.append(f"row {i}: input {key.upper()} empty")
                    break
            for key in ("h", "i", "j", "k"):
                if str(_get(key) or "").strip() != "OK":
                    problems.append(f"row {i}: {key.upper()} != OK (got {_get(key)!r})")
                    break
            for key in _OPERATION_COMPUTED_KEYS:
                if _get(key) in (None, ""):
                    problems.append(f"row {i}: computed {key.upper()} empty")
                    break
            if expected_operation_inputs and i < len(expected_operation_inputs):
                exp = expected_operation_inputs[i]
                exp_cells = exp.get("cells", exp) if isinstance(exp, dict) else {}
                for col, exp_val in exp_cells.items():
                    if not values_equal(v.get(col.lower()), exp_val):
                        problems.append(f"row {i}: input {col.upper()} {v.get(col.lower())!r} != expected {exp_val!r}")
                        break
        add(_check("operation_rows_complete", not problems,
                   f"{len(operation_values)} operation row(s) complete" if not problems
                   else "; ".join(problems[:5])))

    # operation_v_formulas_intact: nested-IF shape on new AND old rows.
    if not v_formulas:
        add(_check("operation_v_formulas_intact", False, "unverified"))
    elif not all(is_v_nested_if_shape(f) for f in v_formulas):
        add(_check("operation_v_formulas_intact", False,
                   "a new-row V cell is not a nested-IF formula"))
    elif old_v_formulas is not None and len(old_v_formulas) == 0:
        add(_check("operation_v_formulas_intact", False,
                   "unverified: no old data-row V formulas checked"))
    elif old_v_formulas is not None and not all(is_v_nested_if_shape(f) for f in old_v_formulas):
        add(_check("operation_v_formulas_intact", False,
                   "an old-row V cell is not a nested-IF formula"))
    elif old_v_formulas is None:
        add(_check("operation_v_formulas_intact", False,
                   "unverified: old-row V formulas not checked"))
    else:
        add(_check("operation_v_formulas_intact", True,
                   "new+old V cells hold nested-IF formulas"))

    # calculation_automatic
    if calculation is None:
        add(_check("calculation_automatic", False, "unverified"))
    else:
        ok = int(calculation) == _XL_CALCULATION_AUTOMATIC
        add(_check("calculation_automatic", ok,
                   f"Calculation={calculation}" if ok else f"Calculation={calculation} != -4105"))

    # transit_values_match_operation: B..Y vs Operation + A/Z vs EXPECTED.
    if operation_values is None or transit_values is None:
        add(_check("transit_values_match_operation", False, "unverified"))
    else:
        problems = []
        if len(operation_values) != len(transit_values):
            problems.append(f"count mismatch: {len(operation_values)} vs {len(transit_values)}")
        else:
            letters = [chr(ord("a") + i) for i in range(24)]  # Operation a..x
            for i, (op_row, tr_row) in enumerate(zip(operation_values, transit_values)):
                for offset, letter in enumerate(letters):
                    transit_col = chr(ord("B") + offset)  # Transit B..Y
                    if not values_equal(op_row.get(letter), tr_row.get(transit_col)):
                        problems.append(
                            f"row {i}: Operation {letter.upper()} != Transit {transit_col}"
                        )
                        break
                exp_date, exp_supply = _expected_transit_date_supply(expected_transit_rows, i)
                if exp_date is None and exp_supply is None:
                    problems.append(f"row {i}: unverified: no expected A/Z for this row")
                else:
                    if exp_date is not None and not _dates_equal(tr_row.get("A"), exp_date):
                        problems.append(f"row {i}: Transit A {tr_row.get('A')!r} != expected date {exp_date!r}")
                    if exp_supply is not None and not values_equal(tr_row.get("Z"), exp_supply):
                        problems.append(f"row {i}: Transit Z {tr_row.get('Z')!r} != expected supply {exp_supply!r}")
        add(_check("transit_values_match_operation", not problems,
                   "; ".join(problems[:5]) if problems else "values + A/Z match expected"))

    # transit_layout: merges/heights PLUS border readings (Weight-based).
    if layout is None:
        add(_check("transit_layout", False, "unverified"))
    else:
        layout_check = check_transit_layout_static(
            layout.get("merged_ranges", []), layout.get("row_heights", {}), layout.get("plan")
        )
        plan_obj = layout.get("plan")
        readings = border_readings if border_readings is not None else layout.get("border_readings")
        if layout_check["ok"]:
            if readings is None:
                layout_check = _check("transit_layout", False,
                                      "unverified: border readings not supplied")
            else:
                borders_check = check_borders_static(readings, plan_obj)
                if not borders_check["ok"]:
                    layout_check = _check("transit_layout", False, borders_check["detail"])
                else:
                    layout_check = _check("transit_layout", True,
                                          layout_check["detail"] + "; borders verified")
        add(layout_check)

    # old_rows_unchanged: Operation old rows (+ Transit old rows/merges/borders).
    op_old_check = check_old_rows_unchanged_static(old_before, old_after)
    if old_transit_before is not None or old_transit_after is not None:
        tr_old_check = check_old_transit_unchanged_static(old_transit_before, old_transit_after)
        if not op_old_check["ok"]:
            add(op_old_check)
        elif not tr_old_check["ok"]:
            add(_check("old_rows_unchanged", False, tr_old_check["detail"]))
        else:
            add(_check("old_rows_unchanged", True,
                       "old Operation + Transit rows/merges/borders unchanged"))
    else:
        add(op_old_check)

    # pttlao_untouched
    if pttlao_before is None or pttlao_after is None:
        add(_check("pttlao_untouched", False, "unverified"))
    else:
        same = len(pttlao_before) == len(pttlao_after) and all(
            values_equal(brow.get(k), arow.get(k))
            for brow, arow in zip(pttlao_before, pttlao_after)
            for k in set(brow) | set(arow)
        )
        add(_check("pttlao_untouched", bool(same),
                   "PTT-LAO sheet unchanged" if same else "PTT-LAO sheet changed"))

    # sync_copies_sha256 (contract list[str] supported via normalize)
    if sync_copies:
        pairs = normalize_sync_copies(sync_copies, transit_path, delivery_path)
        add(check_sync_copies(pairs))
    else:
        add(check_sync_copies(sync_copies))

    return {"ok": aggregate_checks(checks), "checks": checks, "errors": errors}


# ---------------------------------------------------------------------------
# COM verification (Windows only)
# ---------------------------------------------------------------------------

def _find_sheet(workbook, wanted: str):
    for ws in workbook.Worksheets:
        try:
            if str(ws.Name).strip().lower() == wanted.strip().lower():
                return ws
        except Exception:
            continue
    return None


def _find_pttlao_sheet(workbook):
    """Locate the PTT-LAO comparison sheet.

    The real workbook names it ``Transit Operation to PTT-LAO``; older
    fixtures used ``PTT-LAO`` / ``PTTLAO``.  Match the exact names first,
    then any sheet containing the PTT-LAO marker (never the TNLD sheet).
    """
    for ws in workbook.Worksheets:
        try:
            name = str(ws.Name).strip().upper()
        except Exception:
            continue
        if name in ("PTT-LAO", "PTTLAO", "PTT LAO"):
            return ws
    for ws in workbook.Worksheets:
        try:
            name = str(ws.Name).strip().upper()
        except Exception:
            continue
        compact = name.replace(" ", "")
        if ("PTT-LAO" in name or "PTTLAO" in compact) and "TNLD" not in name:
            return ws
    return None


def _cell(ws, row, col):
    try:
        return ws.Cells(row, col).Value2
    except Exception:
        return None


def _merged_cell_value(ws, row, col):
    """Value shown for a cell, taking the top-left of a merged area.

    Excel clears every cell of a vertical merge except the top-left one
    (Transit date in A and supply in Z are merged per group), so a raw
    ``Cells.Value2`` read returns None for the covered rows.
    """
    try:
        cell = ws.Cells(row, col)
        if cell.MergeCells:
            return cell.MergeArea.Cells(1, 1).Value2
        return cell.Value2
    except Exception:
        return _cell(ws, row, col)


def _used_last_row(ws) -> int:
    try:
        return int(ws.UsedRange.Row) + int(ws.UsedRange.Rows.Count) - 1
    except Exception:
        return 0


def _grid_values(ws, first_row: int, last_row: int, col_first: int, col_last: int) -> list[list]:
    """Read a rectangular block in ONE COM call (2D list), fast on .xls."""
    nrows = last_row - first_row + 1
    ncols = col_last - col_first + 1
    if nrows <= 0 or ncols <= 0:
        return []
    raw = ws.Range(ws.Cells(first_row, col_first), ws.Cells(last_row, col_last)).Value2
    if nrows == 1 and ncols == 1:
        return [[raw]]
    if nrows == 1:
        if isinstance(raw, (tuple, list)):
            seq = list(raw)
        else:
            seq = [raw]
        # pywin32 wraps a single-row range as a 1-tuple holding the row
        # values, e.g. ((v1, v2, ..., vN),); unwrap it before indexing.
        if len(seq) == 1 and ncols > 1 and isinstance(seq[0], (tuple, list)):
            seq = list(seq[0])
        if len(seq) == 1 and ncols > 1:
            seq = seq * ncols
        return [seq[:ncols]]
    if ncols == 1:
        seq = list(raw) if isinstance(raw, (tuple, list)) else [raw] * nrows
        return [[(seq[i][0] if isinstance(seq[i], (tuple, list)) else seq[i])] for i in range(nrows)]
    return [[raw[i][j] for j in range(ncols)] for i in range(nrows)]


def _vertical_formulas(ws, first_row: int, last_row: int, col: int) -> list:
    if last_row < first_row:
        return []
    raw = ws.Range(ws.Cells(first_row, col), ws.Cells(last_row, col)).Formula
    if not isinstance(raw, (tuple, list)):
        return [raw] * (last_row - first_row + 1)
    seq = list(raw)
    # pywin32 returns a 2D tuple for multi-row ranges: ((f1,), (f2,), ...).
    return [item[0] if isinstance(item, (tuple, list)) and len(item) == 1 else item for item in seq]


def _snapshot(ws, first_row: int, last_row: int, col_first: int, col_last: int) -> list[dict]:
    if last_row < first_row:
        return []
    try:
        grid = _grid_values(ws, first_row, last_row, col_first, col_last)
        return [
            {chr(ord("A") + c - 1): grid[ri][c - col_first] for c in range(col_first, col_last + 1)}
            for ri in range(last_row - first_row + 1)
        ]
    except Exception:
        rows = []
        for r in range(first_row, last_row + 1):
            rows.append({chr(ord("A") + c - 1): _cell(ws, r, c) for c in range(col_first, col_last + 1)})
        return rows


def _merged_ranges(ws) -> list[tuple[int, int, str]]:
    out = []
    try:
        for rng in ws.UsedRange.MergeCells:
            pass
    except Exception:
        pass
    # Iterate cells: a merged area reports MergeArea on its top-left cell.
    try:
        last = _used_last_row(ws)
    except Exception:
        last = 0
    seen = set()
    # Only single-column vertical merges in A (date) and Z (supply) are part
    # of the layout contract; checking two columns is ~13x fewer COM calls
    # than scanning every cell A..Z.
    for r in range(1, last + 1):
        for c in (1, 26):
            try:
                cell = ws.Cells(r, c)
                if not cell.MergeCells:
                    continue
                area = cell.MergeArea
                top = int(area.Cells(1, 1).Row)
                left = int(area.Cells(1, 1).Column)
                if (top, left) in seen:
                    continue
                seen.add((top, left))
                bottom = top + int(area.Rows.Count) - 1
                if left in (1, 26) and int(area.Columns.Count) == 1 and bottom > top:
                    out.append((top, bottom, chr(ord("A") + left - 1)))
            except Exception:
                continue
    return out


def _border_reading(range_obj, edge: int):
    """Read (LineStyle, Weight) for one border edge; None when unreadable.
    Real medium: LineStyle=1, Weight=-4138. Thin: LineStyle=1, Weight=2."""
    try:
        border = range_obj.Borders(edge)
        return (int(border.LineStyle), int(border.Weight))
    except Exception:
        return None


# Back-compat alias name used by older code paths.
def _border_style(range_obj, edge: int):
    reading = _border_reading(range_obj, edge)
    return None if reading is None else reading[0]


def _layout_from_workbook(ws_tr, row_map, rows_hint=None) -> dict:
    """Build layout snapshot (merges/heights/plan) for the new Transit rows."""
    if not row_map:
        return {"merged_ranges": [], "row_heights": {}, "plan": None}
    first = min(int(m["transit_row"]) for m in row_map)
    last = max(int(m["transit_row"]) for m in row_map)
    entries = []
    for r in range(first, last + 1):
        raw_date = _coerce_excel_date(_merged_cell_value(ws_tr, r, 1))
        entries.append({"date": raw_date, "supply": _merged_cell_value(ws_tr, r, 26)})
    plan = plan_transit_groups(entries, first)
    heights = {}
    for r in range(first, last + 1):
        try:
            heights[r] = float(ws_tr.Rows(r).RowHeight)
        except Exception:
            heights[r] = None
    merges = [m for m in _merged_ranges(ws_tr) if first <= m[0] and m[1] <= last]
    return {"merged_ranges": merges, "row_heights": heights, "plan": plan}


def _read_border_readings(ws_tr, plan) -> dict:
    """Read (LineStyle, Weight) for medium box, thin grid and separators."""
    readings: dict = {}
    if plan is None:
        return readings
    for block in plan["borders"]:
        first, last = block["first_row"], block["last_row"]
        box = ws_tr.Range(ws_tr.Cells(first, 1), ws_tr.Cells(last, 26))
        readings[(first, last, "top")] = _border_reading(box, _EDGE_TOP)
        readings[(first, last, "bottom")] = _border_reading(box, _EDGE_BOTTOM)
        readings[(first, last, "left")] = _border_reading(box, _EDGE_LEFT)
        readings[(first, last, "right")] = _border_reading(box, _EDGE_RIGHT)
        if last > first:
            inner = ws_tr.Range(ws_tr.Cells(first, 2), ws_tr.Cells(last, 25))
            readings[(first, last, "inside_vertical")] = _border_reading(inner, _INSIDE_VERTICAL)
            readings[(first, last, "inside_horizontal")] = _border_reading(inner, _INSIDE_HORIZONTAL)
        for sep in block["separators"]:
            row_range = ws_tr.Range(ws_tr.Cells(sep["after_row"], 1), ws_tr.Cells(sep["after_row"], 26))
            readings[(first, last, f"sep:{sep['after_row']}")] = _border_reading(row_range, _EDGE_BOTTOM)
    return readings


def _borders_ok(ws_tr, plan) -> bool:
    """True only when every planned border reading matches by Weight."""
    if plan is None:
        return False
    result = check_borders_static(_read_border_readings(ws_tr, plan), plan)
    return bool(result["ok"])


def _old_transit_snapshot(ws_tr, first_new_row: int) -> dict:
    """Snapshot old Transit values+merges+borders (rows < first_new_row)."""
    last_old = int(first_new_row) - 1
    values = _snapshot(ws_tr, 1, last_old, 1, 26) if last_old >= 1 else []
    merges = [m for m in _merged_ranges(ws_tr) if m[1] <= last_old]
    borders: dict = {}
    # Read the outer/top border of each old date block region row-by-row is
    # expensive; record per-row bottom/left/right readings for old rows so
    # any tampering with old borders is detected.
    for r in range(1, last_old + 1):
        rng = ws_tr.Range(ws_tr.Cells(r, 1), ws_tr.Cells(r, 26))
        borders[(r, r, "bottom")] = _border_reading(rng, _EDGE_BOTTOM)
        borders[(r, r, "left")] = _border_reading(rng, _EDGE_LEFT)
        borders[(r, r, "right")] = _border_reading(rng, _EDGE_RIGHT)
    return {"values": values, "merges": merges, "borders": borders}


def verify_after_write(delivery_path: str, transit_path: str, period: str,
                       expected_rows: int, row_map: list[dict],
                       pre_hashes: dict | None = None,
                       sync_copies: list | None = None,
                       backup_paths: dict | None = None,
                       expected_transit_rows=None) -> dict:
    """Reopen saved files read-only and verify the write (section 8).

    ``row_map`` entries carry ``operation_row``/``transit_row`` (and
    optionally ``delivery_row``).  ``pre_hashes`` maps path -> sha256 taken
    before the write (used for the hashes report and, with
    ``backup_paths``, for old-row comparison).  ``backup_paths`` may map
    ``"transit"``/``"delivery"`` to pre-write backup copies; when a backup
    workbook is given, old rows and PTT-LAO are compared against it,
    otherwise those checks stay ``unverified``.
    """
    checks: list[dict] = []
    errors: list[str] = []
    hashes: dict[str, str] = {}

    def add(check: dict) -> None:
        checks.append(check)
        if not check["ok"]:
            errors.append(f"{check['name']}: {check['detail'] or 'failed'}")

    def unverified(name: str) -> None:
        add(_check(name, False, "unverified"))

    for path in (delivery_path, transit_path):
        if path and os.path.isfile(str(path)):
            try:
                hashes[str(path)] = sha256_file(str(path))
            except OSError as exc:
                errors.append(f"hash {path}: {exc}")
    if pre_hashes:
        for key, value in pre_hashes.items():
            hashes.setdefault(f"pre:{key}", str(value))

    row_map = row_map or []
    if not sys.platform.startswith("win"):
        for name in CHECK_NAMES:
            unverified(name)
        errors.append("Excel COM unavailable off-Windows: verification unverified")
        return {"ok": False, "checks": checks, "errors": errors, "hashes": hashes}

    backup_paths = backup_paths or {}
    delivery_rows_added = None
    operation_values = None
    transit_values = None
    v_formulas = None
    old_v_formulas = None
    calculation = None
    old_before = old_after = None
    old_transit_before = old_transit_after = None
    pttlao_before = pttlao_after = None
    layout = None
    border_readings = None
    expected_transit = expected_transit_rows
    # Accept expected rows carried inside row_map entries as a fallback,
    # but NEVER derive expected A/Z from the actual Transit sheet.
    if expected_transit is None and row_map and all(
        isinstance(m, dict) and ("expected_date" in m or "expected_supply" in m or "date" in m or "supply" in m)
        for m in row_map
    ):
        expected_transit = [
            {"date": m.get("expected_date", m.get("date")),
             "supply": m.get("expected_supply", m.get("supply"))}
            for m in row_map
        ]

    try:
        # Excel can rewrite a few OLE metadata bytes of a .xls file even when
        # it is opened ReadOnly.  Verification must not alter the saved
        # workbooks (that also breaks the sync-copy sha256 check), so COM
        # reads a throwaway copy of each file.
        with tempfile.TemporaryDirectory(prefix="tnld-verify-") as tmp_dir:
            def _copy_for_read(src, tag):
                folder = os.path.join(tmp_dir, tag)
                os.makedirs(folder, exist_ok=True)
                dst = os.path.join(folder, os.path.basename(str(src)))
                shutil.copy2(str(src), dst)
                return dst

            delivery_copy = None
            if delivery_path and os.path.isfile(str(delivery_path)):
                delivery_copy = _copy_for_read(delivery_path, "delivery")
            transit_copy = None
            if transit_path and os.path.isfile(str(transit_path)):
                transit_copy = _copy_for_read(transit_path, "transit")
            backup_transit = backup_paths.get("transit") if isinstance(backup_paths, dict) else None
            backup_copy = None
            if backup_transit and os.path.isfile(str(backup_transit)):
                backup_copy = _copy_for_read(backup_transit, "backup")

            with excel_app(visible=False) as app:
                # --- delivery workbook (read-only copy) ---
                if delivery_copy:
                    wb_d = app.Workbooks.Open(delivery_copy, ReadOnly=True)
                    try:
                        has_delivery_map = bool(row_map) and all(
                            isinstance(m, dict) and m.get("delivery_row") not in (None, "")
                            for m in row_map
                        )
                        # Only pass when row_map actually carries delivery rows;
                        # otherwise stay unverified (None).
                        delivery_rows_added = None
                        if has_delivery_map:
                            target_sheets = [
                                ws for ws in wb_d.Worksheets
                                if str(ws.Name).strip().upper().startswith("TNLD")
                                and "SUMMERY" not in str(ws.Name).upper()
                            ]
                            present = 0
                            for m in row_map:
                                found = False
                                for ws in target_sheets:
                                    if _cell(ws, int(m["delivery_row"]), 1) not in (None, ""):
                                        found = True
                                        break
                                present += 1 if found else 0
                            delivery_rows_added = present == len(row_map)
                    finally:
                        wb_d.Close(SaveChanges=False)

                # --- transit workbook (read-only copy, fresh hidden instance) ---
                if transit_copy:
                    wb_t = app.Workbooks.Open(transit_copy, ReadOnly=True)
                    try:
                        try:
                            calculation = int(app.Calculation)
                        except Exception:
                            calculation = None
                        ws_op = _find_sheet(wb_t, OPERATION_SHEET)
                        ws_tr = _find_sheet(wb_t, TRANSIT_SHEET)
                        if ws_op is not None and row_map:
                            operation_values = []
                            v_formulas = []
                            for m in row_map:
                                r = int(m["operation_row"])
                                values = _grid_values(ws_op, r, r, 1, 24)[0]
                                row_vals = {
                                    chr(ord("a") + c - 1): values[c - 1] for c in range(1, 25)
                                }
                                row_vals["operation_row"] = r
                                operation_values.append(row_vals)
                                try:
                                    v_formulas.append(ws_op.Cells(r, 22).Formula)
                                except Exception:
                                    v_formulas.append(None)
                        if ws_tr is not None and row_map:
                            transit_values = []
                            for m in row_map:
                                r = int(m["transit_row"])
                                values = _grid_values(ws_tr, r, r, 1, 26)[0]
                                row_vals = {
                                    chr(ord("A") + c - 1): values[c - 1] for c in range(1, 27)
                                }
                                # Date (A) and supply (Z) are merged per group: the
                                # value shown for every covered row is the top-left one.
                                row_vals["A"] = _merged_cell_value(ws_tr, r, 1)
                                row_vals["Z"] = _merged_cell_value(ws_tr, r, 26)
                                transit_values.append(row_vals)
                            layout = _layout_from_workbook(ws_tr, row_map)
                            if layout["plan"] is not None:
                                border_readings = _read_border_readings(ws_tr, layout["plan"])
                                layout["border_readings"] = border_readings
                        # PTT-LAO / old rows within the same workbook: compare rows
                        # before the new block against the backup when provided.
                        ws_ptt = _find_pttlao_sheet(wb_t)
                        if ws_ptt is not None:
                            last = _used_last_row(ws_ptt)
                            pttlao_after = _snapshot(ws_ptt, 1, last, 1, 26)
                        if row_map and ws_op is not None:
                            first_new = min(int(m["operation_row"]) for m in row_map)
                            old_after = _snapshot(ws_op, 1, first_new - 1, 1, 24)
                            # Old-row V check: DATA rows only (8..first_new-1).
                            # Rows 1..7 are headers with no V formula on the real
                            # file (only V8:V148 hold the nested IF) -- including
                            # them made operation_v_formulas_intact always fail.
                            # A row counts as a data row when column A is non-empty.
                            data_row_numbers = [
                                r for r in old_data_rows(first_new)
                                if r - 1 < len(old_after) and old_after[r - 1].get("A") not in (None, "")
                            ]
                            old_v_formulas = []
                            if data_row_numbers:
                                base = min(data_row_numbers)
                                seq = _vertical_formulas(ws_op, base, max(data_row_numbers), 22)
                                old_v_formulas = [
                                    seq[r - base] if 0 <= r - base < len(seq) else None
                                    for r in data_row_numbers
                                ]
                        if row_map and ws_tr is not None:
                            first_new_tr = min(int(m["transit_row"]) for m in row_map)
                            old_transit_after = _old_transit_snapshot(ws_tr, first_new_tr)
                    finally:
                        wb_t.Close(SaveChanges=False)

                # --- backup comparison (old rows + PTT-LAO), on a copy ---
                if backup_copy:
                    wb_b = app.Workbooks.Open(backup_copy, ReadOnly=True)
                    try:
                        ws_bop = _find_sheet(wb_b, OPERATION_SHEET)
                        ws_btr = _find_sheet(wb_b, TRANSIT_SHEET)
                        ws_bptt = _find_pttlao_sheet(wb_b)
                        if ws_bop is not None and old_after is not None:
                            old_before = _snapshot(ws_bop, 1, len(old_after), 1, 24)
                        if ws_btr is not None and old_transit_after is not None:
                            n_old = len(old_transit_after.get("values") or [])
                            old_transit_before = _old_transit_snapshot(ws_btr, n_old + 1)
                        if ws_bptt is not None and pttlao_after is not None:
                            pttlao_before = _snapshot(ws_bptt, 1, len(pttlao_after), 1, 26)
                    finally:
                        wb_b.Close(SaveChanges=False)
    except ExcelUnavailableError as exc:
        errors.append(str(exc))
    except Exception as exc:
        errors.append(f"verify COM error: {type(exc).__name__}: {exc}")

    static = verify_static(
        expected_rows=expected_rows,
        row_map=row_map,
        operation_values=operation_values,
        transit_values=transit_values,
        v_formulas=v_formulas,
        calculation=calculation,
        old_before=old_before,
        old_after=old_after,
        pttlao_before=pttlao_before,
        pttlao_after=pttlao_after,
        layout=layout,
        sync_copies=sync_copies,
        delivery_rows_added=delivery_rows_added,
        expected_transit_rows=expected_transit,
        old_transit_before=old_transit_before,
        old_transit_after=old_transit_after,
        old_v_formulas=old_v_formulas,
        border_readings=border_readings,
        transit_path=transit_path,
        delivery_path=delivery_path,
    )
    checks = static["checks"]
    errors.extend(static["errors"])

    # Stable order per contract.
    order = {name: i for i, name in enumerate(CHECK_NAMES)}
    checks.sort(key=lambda c: order.get(c["name"], 99))
    return {
        "ok": aggregate_checks(checks),
        "checks": checks,
        "errors": errors,
        "hashes": hashes,
    }
