"""Post-write verification (INTERFACES section 8).

``verify_after_write`` reopens the saved workbooks read-only in a fresh
hidden Excel instance and runs every check.  A check that cannot run is
reported ``ok=False`` with detail ``"unverified"`` -- ``ok`` is True only
when every check truly passed.  Pure helpers (:func:`aggregate_checks`,
:func:`values_equal`, :func:`check_transit_layout_static`,
:func:`check_sync_copies`) are Excel-free so they are unit-tested on Linux.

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
import sys
from datetime import date, datetime

from .excel import ExcelUnavailableError, excel_app, sha256_file
from .transit import (
    OPERATION_SHEET,
    ROW_HEIGHT_PT,
    TRANSIT_SHEET,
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
    "is_v_formula_intact",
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
_XL_MEDIUM = -4138
_XL_THIN = 1
_EDGE_LEFT, _EDGE_TOP, _EDGE_BOTTOM, _EDGE_RIGHT = 7, 8, 9, 10
_INSIDE_VERTICAL, _INSIDE_HORIZONTAL = 11, 12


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
    """True when a column-V cell still holds a formula (starts with ``=``).

    The exact nested-IF text belongs to the workbook template; the static
    rule enforced here is that V was never overwritten with a typed value.
    """
    return isinstance(formula, str) and formula.strip().startswith("=")


def check_sync_copies(sync_copies) -> dict:
    """Compare sha256 of ``[src, dst]`` pairs (pure file check).

    Accepts a list of ``(src, dst)`` pairs or ``{"src","dst"}`` dicts.
    """
    if not sync_copies:
        return _check("sync_copies_sha256", False, "unverified: no sync copies given")
    problems = []
    for item in sync_copies:
        if isinstance(item, dict):
            src, dst = item.get("src"), item.get("dst")
        else:
            src, dst = item[0], item[1]
        if not src or not dst or not os.path.isfile(str(src)) or not os.path.isfile(str(dst)):
            problems.append(f"missing copy pair: {src!r} -> {dst!r}")
            continue
        if sha256_file(str(src)) != sha256_file(str(dst)):
            problems.append(f"sha256 mismatch: {src} != {dst}")
    if problems:
        return _check("sync_copies_sha256", False, "; ".join(problems))
    return _check("sync_copies_sha256", True, f"{len(sync_copies)} copy pair(s) sha256 match")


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


def verify_static(expected_rows: int = 0, row_map=None, operation_values=None,
                  transit_values=None, v_formulas=None, calculation=None,
                  old_before=None, old_after=None, pttlao_before=None,
                  pttlao_after=None, layout=None, sync_copies=None,
                  delivery_rows_added=None) -> dict:
    """Run every check that can be decided from in-memory snapshots.

    Anything not supplied is reported ``unverified`` (never a fake pass).
    Used by the Linux tests and as the aggregation core of
    :func:`verify_after_write`.
    """
    checks: list[dict] = []
    errors: list[str] = []

    def add(check: dict) -> None:
        checks.append(check)
        if not check["ok"]:
            errors.append(f"{check['name']}: {check['detail'] or 'failed'}")

    # delivery_rows_added
    if delivery_rows_added is None:
        add(_check("delivery_rows_added", False, "unverified"))
    else:
        add(_check(
            "delivery_rows_added", bool(delivery_rows_added),
            "delivery rows present" if delivery_rows_added else "no delivery rows added",
        ))

    # operation_rows_complete
    if operation_values is None:
        add(_check("operation_rows_complete", False, "unverified"))
    else:
        complete = len(operation_values) >= int(expected_rows or 0) and all(
            all(v.get(k) not in (None, "") for k in ("a", "b", "c", "d"))
            for v in operation_values
        )
        add(_check("operation_rows_complete", complete,
                   f"{len(operation_values)} operation row(s)" if complete else "incomplete operation rows"))

    # operation_v_formulas_intact
    if not v_formulas:
        add(_check("operation_v_formulas_intact", False, "unverified"))
    else:
        intact = all(is_v_formula_intact(f) for f in v_formulas)
        add(_check("operation_v_formulas_intact", intact,
                   "all V cells hold formulas" if intact else "a V cell is not a formula"))

    # calculation_automatic
    if calculation is None:
        add(_check("calculation_automatic", False, "unverified"))
    else:
        ok = int(calculation) == _XL_CALCULATION_AUTOMATIC
        add(_check("calculation_automatic", ok,
                   f"Calculation={calculation}" if ok else f"Calculation={calculation} != -4105"))

    # transit_values_match_operation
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
        add(_check("transit_values_match_operation", not problems, "; ".join(problems) or "values match"))

    # transit_layout
    if layout is None:
        add(_check("transit_layout", False, "unverified"))
    else:
        add(check_transit_layout_static(
            layout.get("merged_ranges", []), layout.get("row_heights", {}), layout.get("plan")
        ))

    # old_rows_unchanged
    add(check_old_rows_unchanged_static(old_before, old_after))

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

    # sync_copies_sha256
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


def _cell(ws, row, col):
    try:
        return ws.Cells(row, col).Value2
    except Exception:
        return None


def _used_last_row(ws) -> int:
    try:
        return int(ws.UsedRange.Row) + int(ws.UsedRange.Rows.Count) - 1
    except Exception:
        return 0


def _snapshot(ws, first_row: int, last_row: int, col_first: int, col_last: int) -> list[dict]:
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
    for r in range(1, last + 1):
        for c in range(1, 27):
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


def _border_style(range_obj, edge: int):
    try:
        return int(range_obj.Borders(edge).LineStyle)
    except Exception:
        return None


def _layout_from_workbook(ws_tr, row_map, rows_hint=None) -> dict:
    """Build layout snapshot (merges/heights/plan) for the new Transit rows."""
    if not row_map:
        return {"merged_ranges": [], "row_heights": {}, "plan": None}
    first = min(int(m["transit_row"]) for m in row_map)
    last = max(int(m["transit_row"]) for m in row_map)
    entries = []
    for r in range(first, last + 1):
        raw_date = _cell(ws_tr, r, 1)
        if isinstance(raw_date, datetime):
            raw_date = raw_date.date()
        entries.append({"date": raw_date, "supply": _cell(ws_tr, r, 26)})
    plan = plan_transit_groups(entries, first)
    heights = {}
    for r in range(first, last + 1):
        try:
            heights[r] = float(ws_tr.Rows(r).RowHeight)
        except Exception:
            heights[r] = None
    merges = [m for m in _merged_ranges(ws_tr) if first <= m[0] and m[1] <= last]
    return {"merged_ranges": merges, "row_heights": heights, "plan": plan}


def _borders_ok(ws_tr, plan) -> bool:
    if plan is None:
        return False
    for block in plan["borders"]:
        first, last = block["first_row"], block["last_row"]
        box = ws_tr.Range(ws_tr.Cells(first, 1), ws_tr.Cells(last, 26))
        if _border_style(box, _EDGE_TOP) != _XL_MEDIUM:
            return False
        if _border_style(box, _EDGE_BOTTOM) != _XL_MEDIUM:
            return False
        if _border_style(box, _EDGE_LEFT) != _XL_MEDIUM:
            return False
        if _border_style(box, _EDGE_RIGHT) != _XL_MEDIUM:
            return False
    return True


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
    calculation = None
    old_before = old_after = None
    pttlao_before = pttlao_after = None
    layout = None
    borders_pass = None

    try:
        with excel_app(visible=False) as app:
            # --- delivery workbook (read-only) ---
            if delivery_path and os.path.isfile(str(delivery_path)):
                wb_d = app.Workbooks.Open(str(delivery_path), ReadOnly=True)
                try:
                    delivery_rows_added = bool(row_map) and all(
                        "delivery_row" in m for m in row_map
                    )
                    if row_map and all("delivery_row" in m for m in row_map):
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

            # --- transit workbook (read-only, fresh hidden instance) ---
            wb_t = app.Workbooks.Open(str(transit_path), ReadOnly=True)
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
                        row_vals = {
                            chr(ord("a") + c - 1): _cell(ws_op, r, c) for c in range(1, 25)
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
                        transit_values.append(
                            {chr(ord("A") + c - 1): _cell(ws_tr, r, c) for c in range(1, 27)}
                        )
                    layout = _layout_from_workbook(ws_tr, row_map)
                    if layout["plan"] is not None:
                        borders_pass = _borders_ok(ws_tr, layout["plan"])
                # PTT-LAO / old rows within the same workbook: compare rows
                # before the new block against the backup when provided.
                ws_ptt = _find_sheet(wb_t, "PTT-LAO") or _find_sheet(wb_t, "PTTLAO")
                if ws_ptt is not None:
                    last = _used_last_row(ws_ptt)
                    pttlao_after = _snapshot(ws_ptt, 1, last, 1, 26)
                if row_map and ws_op is not None:
                    first_new = min(int(m["operation_row"]) for m in row_map)
                    old_after = _snapshot(ws_op, 1, first_new - 1, 1, 24)
            finally:
                wb_t.Close(SaveChanges=False)

            # --- backup comparison (old rows + PTT-LAO) ---
            backup_transit = backup_paths.get("transit") if isinstance(backup_paths, dict) else None
            if backup_transit and os.path.isfile(str(backup_transit)):
                wb_b = app.Workbooks.Open(str(backup_transit), ReadOnly=True)
                try:
                    ws_bop = _find_sheet(wb_b, OPERATION_SHEET)
                    ws_bptt = _find_sheet(wb_b, "PTT-LAO") or _find_sheet(wb_b, "PTTLAO")
                    if ws_bop is not None and old_after is not None:
                        old_before = _snapshot(ws_bop, 1, len(old_after), 1, 24)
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
    )
    checks = static["checks"]
    errors.extend(static["errors"])

    if borders_pass is False:
        for c in checks:
            if c["name"] == "transit_layout":
                c["ok"] = False
                c["detail"] = (c["detail"] + "; medium border box missing").strip("; ")
                errors.append("transit_layout: medium border box missing")
                break
    elif borders_pass is None:
        for c in checks:
            if c["name"] == "transit_layout" and c["ok"]:
                c["ok"] = False
                c["detail"] = "unverified: borders not checked"
                errors.append("transit_layout: unverified: borders not checked")
                break

    # Stable order per contract.
    order = {name: i for i, name in enumerate(CHECK_NAMES)}
    checks.sort(key=lambda c: order.get(c["name"], 99))
    return {
        "ok": aggregate_checks(checks),
        "checks": checks,
        "errors": errors,
        "hashes": hashes,
    }
