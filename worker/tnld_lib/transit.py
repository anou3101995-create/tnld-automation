"""Operation fill/recalc + Transit append/layout (INTERFACES section 7).

Two layers:

* Pure planning functions -- :func:`operation_inputs`,
  :func:`transit_rows_from_computed`, :func:`plan_transit_groups`,
  :func:`supply_canonical` -- no Excel, no ``pywin32``; unit-tested on Linux.
* :func:`append_operation_and_transit` -- the real Excel COM writer
  (Windows only; raises/reports via the returned dict off-Windows).

Operation sheet inputs written per row (TxRow -> columns):

======  ============================================================
col     source
======  ============================================================
A       ``truck``
B       product display: ``REGULAR91`` for REGULAR/REGULAR91,
        ``Gasoil`` for Gasoil; fill red RGB(255,0,0) for Regular,
        grey RGB(166,166,166) for Gasoil
C       ``quantity_l``
D       ``lrt30_l``
F       ``temp_orig``
G       ``den_orig``
H..K    literal ``"OK"`` (as existing rows)
L       loss/gain in litres -- **required**, never guessed (see below)
N       ``temp_recv``
O       ``den_recv``
======  ============================================================

Computed columns E, M, P, Q, R, S, T, U, V, W, X are NEVER written; their
existing formulas (including the nested-IF formula in V) are left untouched.
After writing inputs, Calculation is set to Automatic (-4105) and a full
calculation is forced before the computed A..X values are read back.

Loss/gain (column L): the value must be supplied by the caller in the row
dict under ``loss_gain_l`` (aliases ``loss_again_l``/``loss_gain``/
``loss_again`` are also accepted).  This is the loss/gain ("loss/again")
figure from the daily/SUMMERY data; :func:`operation_inputs` raises
``ValueError`` when it is missing or ``None`` -- it is never derived or
guessed here.

Transit sheet ``"Transit operation to TNLD"``: columns B..Y receive the
computed Operation A..X values (1..24 -> 2..25), column A receives the date
(``date_s`` as a real date value, formatted like existing rows) and column Z
the canonical supply point from ``config["supply_map"]`` (unknown supply ->
error, no write).  New rows are 27pt high, styled like the last existing
data row.  Column A is merged once per date group *within the new rows
only* (old merges are never touched); column Z is merged per contiguous
same-supply run *within one date only*, never across a date boundary.
Borders: medium box per date block A..Z, medium left/right edges, thin
inner grid B..Y, thin horizontal separators between different Z runs
within the same date.  Old rows/merges/borders and the ``PTT-LAO``/other
sheets are never altered.
"""

from __future__ import annotations

import sys
from datetime import date, datetime

from .excel import (
    XL_CALCULATION_AUTOMATIC,
    ExcelUnavailableError,
    backup_file,
    ensure_automatic_calculation,
    excel_app,
    file_snapshot,
    open_saved_workbook,
    save_workbook_verified,
)

__all__ = [
    "OPERATION_INPUT_COLUMNS",
    "OPERATION_COMPUTED_COLUMNS",
    "PRODUCT_FILL_RGB",
    "DEFAULT_SUPPLY_MAP",
    "TRANSIT_SHEET",
    "OPERATION_SHEET",
    "ROW_HEIGHT_PT",
    "UnknownSupplyError",
    "operation_inputs",
    "product_display_and_fill",
    "supply_canonical",
    "parse_date_value",
    "transit_rows_from_computed",
    "plan_transit_groups",
    "is_v_nested_if_shape",
    "TEMPLATE_ROW_PASTE_SEQUENCE",
    "append_operation_and_transit",
]

OPERATION_SHEET = "Operation"
TRANSIT_SHEET = "Transit operation to TNLD"
ROW_HEIGHT_PT = 27

#: Operation columns (A=1 .. X=24) this module writes.
OPERATION_INPUT_COLUMNS = frozenset(
    {"A", "B", "C", "D", "F", "G", "H", "I", "J", "K", "L", "N", "O"}
)
#: Operation columns holding formulas -- never written.
OPERATION_COMPUTED_COLUMNS = frozenset(
    {"E", "M", "P", "Q", "R", "S", "T", "U", "V", "W", "X"}
)
ALL_OPERATION_COLUMNS = tuple(chr(ord("A") + i) for i in range(24))  # A..X

#: B-column fills as (R, G, B).
PRODUCT_FILL_RGB = {
    "REGULAR91": (255, 0, 0),
    "REGULAR": (255, 0, 0),
    "GASOIL": (166, 166, 166),
}

DEFAULT_SUPPLY_MAP = {
    "Thailoil": "Thai Oil",
    "Thai Oil": "Thai Oil",
    "PTTGC": "PTTGC",
    "IRPC": "IRPC",
}

_LOSS_GAIN_KEYS = ("loss_gain_l", "loss_again_l", "loss_gain", "loss_again")
_SUPPLY_KEYS = ("supply", "supply_point", "refinery")


class UnknownSupplyError(ValueError):
    """Supply/refinery value has no entry in the supply map."""


def _col_letter(index1: int) -> str:
    return chr(ord("A") + index1 - 1)


def _excel_rgb_int(rgb) -> int:
    r, g, b = rgb
    return int(r) + int(g) * 256 + int(b) * 65536


# ---------------------------------------------------------------------------
# Pure planning functions (Linux-testable)
# ---------------------------------------------------------------------------

def product_display_and_fill(product) -> tuple[str, tuple[int, int, int]]:
    """Return ``(display, (R,G,B))`` for a TxRow ``product`` value.

    REGULAR/REGULAR91 -> ``("REGULAR91", (255,0,0))``;
    Gasoil -> ``("Gasoil", (166,166,166))``.  Unknown/blank -> ValueError.
    """
    if product is None or str(product).strip() == "":
        raise ValueError("product is required (Gasoil / REGULAR / REGULAR91)")
    key = str(product).strip().upper()
    if key in ("REGULAR", "REGULAR91"):
        return "REGULAR91", PRODUCT_FILL_RGB[key]
    if key == "GASOIL":
        return "Gasoil", PRODUCT_FILL_RGB[key]
    raise ValueError(f"unknown product: {product!r} (expected Gasoil/REGULAR/REGULAR91)")


def _require(row: dict, key: str):
    value = row.get(key)
    if value is None or (isinstance(value, str) and value.strip() == ""):
        raise ValueError(f"row is missing required field: {key}")
    return value


def operation_inputs(row: dict) -> dict:
    """Build the Operation input cells for one TxRow (pure, no Excel).

    Returns ``{"cells": {col_letter: value}, "product_display": str,
    "fill_rgb": (R,G,B), "fill_excel": int, "loss_gain_l": float}`` where
    ``cells`` only ever contains :data:`OPERATION_INPUT_COLUMNS`.

    ``loss_gain_l`` is required (see module docstring): it is read from
    ``row["loss_gain_l"]`` (or its documented aliases) and never guessed.
    """
    if not isinstance(row, dict):
        raise ValueError(f"row must be a dict, got {type(row).__name__}")
    loss_gain = None
    for key in _LOSS_GAIN_KEYS:
        if row.get(key) is not None:
            loss_gain = row[key]
            break
    if loss_gain is None or (isinstance(loss_gain, str) and loss_gain.strip() == ""):
        raise ValueError(
            "loss_gain_l is required for Operation column L "
            "(row['loss_gain_l']); refusing to guess a loss/gain value"
        )
    display, fill_rgb = product_display_and_fill(row.get("product"))
    cells = {
        "A": _require(row, "truck"),
        "B": display,
        "C": _require(row, "quantity_l"),
        "D": _require(row, "lrt30_l"),
        "F": _require(row, "temp_orig"),
        "G": _require(row, "den_orig"),
        "H": "OK",
        "I": "OK",
        "J": "OK",
        "K": "OK",
        "L": loss_gain,
        "N": _require(row, "temp_recv"),
        "O": _require(row, "den_recv"),
    }
    assert not (set(cells) & OPERATION_COMPUTED_COLUMNS), "must never write computed columns"
    return {
        "cells": cells,
        "product_display": display,
        "fill_rgb": fill_rgb,
        "fill_excel": _excel_rgb_int(fill_rgb),
        "loss_gain_l": loss_gain,
    }


def _normalized_supply_map(supply_map) -> dict:
    """Lower-cased-key map: defaults overlaid with the caller's map."""
    merged = dict(DEFAULT_SUPPLY_MAP)
    if supply_map:
        merged.update(supply_map)
    return {str(k).strip().lower(): str(v).strip() for k, v in merged.items() if str(k).strip()}


def supply_canonical(value, supply_map=None) -> str:
    """Canonical supply point for *value* (pure).

    Case/whitespace-insensitive lookup in *supply_map* (falling back to
    :data:`DEFAULT_SUPPLY_MAP`, e.g. ``"Thailoil" -> "Thai Oil"``).
    Unknown/blank supply raises :class:`UnknownSupplyError`.
    """
    if value is None or str(value).strip() == "":
        raise UnknownSupplyError(f"unknown supply: {value!r} (blank)")
    table = _normalized_supply_map(supply_map)
    canonical = table.get(str(value).strip().lower())
    if canonical is None:
        raise UnknownSupplyError(
            f"unknown supply: {value!r} (not in supply_map {sorted(table.values())})"
        )
    return canonical


def parse_date_value(value) -> date:
    """Parse a TxRow date (ISO ``YYYY-MM-DD``, ``DD.MM.YYYY`` or date)."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if value is None or str(value).strip() == "":
        raise ValueError("date_s is required for Transit column A")
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"unrecognised date value: {value!r} (expected YYYY-MM-DD)")


def is_v_nested_if_shape(formula) -> bool:
    """True when *formula* has the template column-V nested-IF shape:
    starts with ``=`` and contains at least two ``IF(`` (nested IF).
    Pure helper shared by the writer (seed check) and verify.py."""
    if not isinstance(formula, str):
        return False
    text = formula.strip().upper()
    return text.startswith("=") and text.count("IF(") >= 2


def _computed_value(computed_row, col_index1: int):
    """Read column *col_index1* (1-based, A=1) from a computed row.

    Accepts a dict keyed by lower-case letter (``"a".."x"``), a dict keyed
    by upper-case letter, or a 24-item list/tuple in A..X order.
    """
    if isinstance(computed_row, dict):
        for key in (_col_letter(col_index1).lower(), _col_letter(col_index1)):
            if key in computed_row:
                return computed_row[key]
        raise ValueError(f"computed row dict has no key for column {_col_letter(col_index1)}")
    if isinstance(computed_row, (list, tuple)):
        if len(computed_row) < 24:
            raise ValueError(f"computed row list must have 24 values (A..X), got {len(computed_row)}")
        return computed_row[col_index1 - 1]
    raise ValueError(f"unsupported computed row type: {type(computed_row).__name__}")


def _row_supply_source(row: dict):
    for key in _SUPPLY_KEYS:
        if row.get(key) not in (None, ""):
            return row[key]
    return None


def transit_rows_from_computed(values, rows, supply_map=None) -> list[dict]:
    """Map computed Operation A..X rows to Transit rows (pure).

    *values[i]* is the computed Operation row (dict ``a..x`` or 24-list)
    for input *rows[i]*.  Returns one dict per row::

        {"index": i, "date": date, "date_s": "YYYY-MM-DD",
         "supply": canonical, "cells": {"A": date, "B": .., "Y": .., "Z": supply},
         "values_b_y": [24 values]}

    Unknown supply raises :class:`UnknownSupplyError` before anything is
    returned, so the COM writer can abort with no write.
    """
    if len(values) != len(rows):
        raise ValueError(f"values/rows length mismatch: {len(values)} != {len(rows)}")
    out = []
    for i, (computed, row) in enumerate(zip(values, rows)):
        row_date = parse_date_value(row.get("date_s") or row.get("date") or row.get("received_date"))
        supply = supply_canonical(_row_supply_source(row), supply_map)
        b_y = [_computed_value(computed, c) for c in range(1, 25)]  # Operation A..X
        cells = {"A": row_date}
        for offset, val in enumerate(b_y):
            cells[_col_letter(2 + offset)] = val  # B..Y
        cells["Z"] = supply
        out.append(
            {
                "index": i,
                "date": row_date,
                "date_s": row_date.isoformat(),
                "supply": supply,
                "cells": cells,
                "values_b_y": b_y,
            }
        )
    return out


def _entry_date(entry) -> date:
    if isinstance(entry.get("date"), date):
        d = entry["date"]
        return d.date() if isinstance(d, datetime) else d
    return parse_date_value(entry.get("date_s") or entry.get("date"))


def _entry_supply(entry, supply_map=None) -> str:
    if entry.get("supply") not in (None, ""):
        # Already-canonical supplies still validate against the map.
        return supply_canonical(entry["supply"], supply_map)
    return supply_canonical(_row_supply_source(entry), supply_map)


_EXCEL_EPOCH = date(1899, 12, 30)


def _excel_date_serial(value) -> int:
    """Excel serial day number for a date/ISO string.

    Assigning a ``datetime`` through pywin32 converts it as UTC and shifts
    the serial back by the local timezone offset (Asia/Vientiane = -7h), so
    the date lands on the previous day.  Assigning the serial number itself
    is timezone-independent; the cell number format makes it display as a
    date.
    """
    parsed = None
    if isinstance(value, datetime):
        parsed = value.date()
    elif isinstance(value, date):
        parsed = value
    elif isinstance(value, str) and len(value) == 10 and value[4] == "-" and value[7] == "-":
        try:
            parsed = date.fromisoformat(value)
        except ValueError:
            parsed = None
    if parsed is None:
        raise ValueError(f"unrecognised date value for Transit column A: {value!r}")
    return (parsed - _EXCEL_EPOCH).days


def plan_transit_groups(rows, start_row: int, supply_map=None) -> dict:
    """Plan date/supply groups, merges and borders for new Transit rows.

    *rows* are transit-row dicts as returned by
    :func:`transit_rows_from_computed` (or plain dicts with
    ``date``/``date_s`` + ``supply``/``refinery``).  *start_row* is the
    first new Transit sheet row (1-based).

    Rules: one date group per contiguous equal-date run (new rows only);
    one supply run per contiguous equal-supply run **inside a single date**
    -- a supply run never crosses a date boundary, even when the same
    supply ends one date and starts the next.  Merges are planned only for
    runs of >1 row.  Borders: medium box per date block A..Z with medium
    left/right/top/bottom edges, thin inner grid over B..Y, and a thin
    horizontal separator after each supply run except the last in a date.
    """
    if int(start_row) < 1:
        raise ValueError(f"start_row must be >= 1, got {start_row}")
    entries = []
    for i, entry in enumerate(rows):
        entries.append(
            {
                "row": int(start_row) + i,
                "date": _entry_date(entry),
                "supply": _entry_supply(entry, supply_map),
            }
        )

    date_groups: list[dict] = []
    for e in entries:
        if date_groups and date_groups[-1]["date"] == e["date"]:
            date_groups[-1]["last"] = e["row"]
            date_groups[-1]["count"] += 1
        else:
            date_groups.append(
                {"date": e["date"], "date_s": e["date"].isoformat(),
                 "first": e["row"], "last": e["row"], "count": 1}
            )

    supply_runs: list[dict] = []
    for e in entries:
        if (
            supply_runs
            and supply_runs[-1]["supply"] == e["supply"]
            and supply_runs[-1]["date"] == e["date"]  # never across a date boundary
        ):
            supply_runs[-1]["last"] = e["row"]
            supply_runs[-1]["count"] += 1
        else:
            supply_runs.append(
                {"date": e["date"], "date_s": e["date"].isoformat(),
                 "supply": e["supply"], "first": e["row"], "last": e["row"], "count": 1}
            )

    merges: list[dict] = []
    for g in date_groups:
        if g["count"] > 1:
            merges.append({"kind": "date", "column": "A", "first": g["first"], "last": g["last"],
                           "date": g["date"], "date_s": g["date_s"]})
    for r in supply_runs:
        if r["count"] > 1:
            merges.append({"kind": "supply", "column": "Z", "first": r["first"], "last": r["last"],
                           "date": r["date"], "date_s": r["date_s"], "supply": r["supply"]})

    borders: list[dict] = []
    for g in date_groups:
        separators = [
            r["last"]
            for r in supply_runs
            if r["date"] == g["date"] and r["last"] < g["last"]
        ]
        borders.append(
            {
                "date": g["date"],
                "date_s": g["date_s"],
                "first_row": g["first"],
                "last_row": g["last"],
                "col_first": 1,   # A
                "col_last": 26,   # Z
                "outer": "medium",
                "edges": {
                    "top": {"style": "medium", "col_first": 1, "col_last": 26},
                    "bottom": {"style": "medium", "col_first": 1, "col_last": 26},
                    "left": {"style": "medium", "col_first": 1, "col_last": 1},
                    "right": {"style": "medium", "col_first": 26, "col_last": 26},
                },
                "inner_grid": {"style": "thin", "col_first": 2, "col_last": 25},  # B..Y
                "separators": [
                    {"after_row": r, "style": "thin", "col_first": 1, "col_last": 26}
                    for r in separators
                ],
            }
        )

    return {
        "start_row": int(start_row),
        "row_height": ROW_HEIGHT_PT,
        "entries": entries,
        "date_groups": date_groups,
        "supply_runs": supply_runs,
        "merges": merges,
        "borders": borders,
    }


# ---------------------------------------------------------------------------
# Excel COM writer (Windows only)
# ---------------------------------------------------------------------------

# Whole-template-row copies use xlPasteAll (-4104): values/formulas AND
# number formats, fonts, bold, alignment, fills and borders.  Neither
# xlPasteFormats (-4122, styles only -- formulas in E,M,P..X/V would stay
# blank) nor xlPasteFormulasAndNumberFormats (-4123, formulas+number
# formats but NO cell styles/fonts/fills) is sufficient on its own; the
# re-review proved -4123-only seeding loses template formatting.
_XL_PASTE_FORMATS = -4122
_XL_PASTE_FORMULAS_AND_NUMBER_FORMATS = -4123
_XL_PASTE_ALL = -4104
# Paste sequence for a whole template row: PasteAll in one step (preferred).
# Kept as a named sequence so tests can assert formats are copied too.
TEMPLATE_ROW_PASTE_SEQUENCE = (_XL_PASTE_ALL,)
_XL_CONTINUOUS = 1  # xlContinuous: the ONLY valid LineStyle for a solid border
_XL_WEIGHT_MEDIUM = -4138  # xlMedium goes on Weight, NOT LineStyle
_XL_WEIGHT_THIN = 2  # xlThin weight
_EDGE_LEFT, _EDGE_TOP, _EDGE_BOTTOM, _EDGE_RIGHT = 7, 8, 9, 10
_INSIDE_VERTICAL, _INSIDE_HORIZONTAL = 11, 12

# Back-compat aliases (older private names).
_XL_THIN = _XL_WEIGHT_THIN
_XL_MEDIUM = _XL_WEIGHT_MEDIUM


def _find_sheet(workbook, wanted: str):
    for ws in workbook.Worksheets:
        try:
            if str(ws.Name).strip().lower() == wanted.strip().lower():
                return ws
        except Exception:
            continue
    raise ValueError(f"sheet not found: {wanted!r}")


def _cell_value(ws, row: int, col: int):
    try:
        return ws.Cells(row, col).Value2
    except Exception:
        return None


def _last_data_row(ws, col: int = 1, before_row=None) -> int:
    """Last row (< *before_row* if given) with a non-empty *col* cell."""
    try:
        last = int(ws.UsedRange.Row) + int(ws.UsedRange.Rows.Count) - 1
    except Exception:
        last = 1
    if before_row is not None:
        last = min(last, int(before_row) - 1)
    row = last
    while row >= 1:
        val = _cell_value(ws, row, col)
        if val is not None and str(val).strip() != "":
            return row
        row -= 1
    return 0


def _transit_last_data_row(ws) -> int:
    """Last data row before the footer tables (TOTAL / PRODUCT blocks).

    The Transit sheet keeps blank pre-formatted rows and two footer tables
    below the last data row; scanning upward from UsedRange would pick up a
    footer cell and copy footer merges into the appended rows.
    """
    try:
        last = int(ws.UsedRange.Row) + int(ws.UsedRange.Rows.Count) - 1
    except Exception:
        last = 1
    footer_row = None
    for r in range(1, last + 1):
        val = _cell_value(ws, r, 1)
        if isinstance(val, str) and val.strip().upper().startswith(("TOTAL", "SUMMARY", "PRODUCT")):
            footer_row = r
            break
    last_data = _last_data_row(ws, col=2, before_row=footer_row)
    if last_data <= 1:
        last_data = _last_data_row(ws, col=1, before_row=footer_row)
    return last_data


def _operation_first_new_row(ws) -> int:
    """First appended row: after last data row, before any Summary block."""
    summary_row = None
    try:
        last = int(ws.UsedRange.Row) + int(ws.UsedRange.Rows.Count) - 1
    except Exception:
        last = 1
    for r in range(1, last + 1):
        val = _cell_value(ws, r, 1)
        if isinstance(val, str) and val.strip().lower().startswith("summary"):
            summary_row = r
            break
    last_data = _last_data_row(ws, col=1, before_row=summary_row)
    return last_data + 1


def _set_border(range_obj, edge_index: int, style: str) -> None:
    """Set a solid border: LineStyle=xlContinuous(1) ALWAYS; Weight carries
    the thickness (xlMedium=-4138 / xlThin=2).  Setting LineStyle=-4138
    raises 'Unable to set the LineStyle property of the Border class'."""
    border = range_obj.Borders(edge_index)
    border.LineStyle = _XL_CONTINUOUS
    border.Weight = _XL_WEIGHT_MEDIUM if style == "medium" else _XL_WEIGHT_THIN


def _apply_borders(ws, plan: dict) -> None:
    for block in plan["borders"]:
        first, last = block["first_row"], block["last_row"]
        box = ws.Range(ws.Cells(first, 1), ws.Cells(last, 26))
        _set_border(box, _EDGE_TOP, "medium")
        _set_border(box, _EDGE_BOTTOM, "medium")
        _set_border(box, _EDGE_LEFT, "medium")
        _set_border(box, _EDGE_RIGHT, "medium")
        if last > first:
            inner = ws.Range(ws.Cells(first, 2), ws.Cells(last, 25))
            _set_border(inner, _INSIDE_VERTICAL, "thin")
            _set_border(inner, _INSIDE_HORIZONTAL, "thin")
        for sep in block["separators"]:
            row_range = ws.Range(ws.Cells(sep["after_row"], 1), ws.Cells(sep["after_row"], 26))
            _set_border(row_range, _EDGE_BOTTOM, "thin")


def _cell_formula(ws, row: int, col: int):
    try:
        return ws.Cells(row, col).Formula
    except Exception:
        return None


def _is_nested_if_formula(formula) -> bool:
    return is_v_nested_if_shape(formula)


def _seed_blank_row_formulas(ws, template_row: int, target_row: int) -> None:
    """Seed a blank Operation row from *template_row* (whole row copy).

    Uses xlPasteAll (-4104) -- formulas, number formats AND styles/fonts/
    fills/borders/alignment from the template row.  (-4123 alone loses
    styles; -4122 alone loses formulas.)  Fails loudly (RuntimeError) if
    column V has no nested-IF formula afterwards.
    """
    ws.Rows(template_row).Copy()
    for paste_type in TEMPLATE_ROW_PASTE_SEQUENCE:
        ws.Rows(target_row).PasteSpecial(paste_type)
    v_formula = _cell_formula(ws, target_row, 22)  # V
    if not _is_nested_if_formula(v_formula):
        raise RuntimeError(
            f"Operation row {target_row}: column V formula missing/not nested-IF "
            f"after seeding from template row {template_row} (got {v_formula!r}); "
            "refusing to write rows without their computed formulas"
        )


def _copy_template_row(ws, template_row: int, target_row: int) -> None:
    """Copy a whole template row (values/formulas + all formatting)."""
    ws.Rows(template_row).Copy()
    for paste_type in TEMPLATE_ROW_PASTE_SEQUENCE:
        ws.Rows(target_row).PasteSpecial(paste_type)


def _apply_merges(ws, plan: dict) -> None:
    for merge in plan["merges"]:
        col = 1 if merge["column"] == "A" else 26
        rng = ws.Range(ws.Cells(merge["first"], col), ws.Cells(merge["last"], col))
        rng.Merge()


def append_operation_and_transit(transit_path: str, period: str, rows: list[dict],
                                 config: dict, backup_dir: str) -> dict:
    """Append *rows* to Operation + Transit sheets of *transit_path* via COM.

    Follows INTERFACES section 7 exactly (see module docstring).  All pure
    validation (inputs, dates, supply map) happens before the workbook is
    opened, so an unknown supply/product/date fails with no write.  The
    workbook is backed up first, saved through Excel COM, and only closed
    by us when we opened it.  Returns::

        {"ok", "operation_first", "operation_last", "transit_first",
         "transit_last", "row_map": [{"fingerprint","operation_row",
         "transit_row"}], "values": [{"operation_row","a".."x"}],
         "errors", "warnings", "backup"}
    """
    config = config or {}
    result = {
        "ok": False,
        "operation_first": None,
        "operation_last": None,
        "transit_first": None,
        "transit_last": None,
        "row_map": [],
        "values": [],
        "errors": [],
        "warnings": [],
        "backup": None,
    }
    if not rows:
        result["ok"] = True
        result["warnings"].append("no rows to append")
        return result

    supply_map = config.get("supply_map") or config.get("supplyMap") or DEFAULT_SUPPLY_MAP
    operation_sheet = config.get("operation_sheet", OPERATION_SHEET)
    transit_sheet = config.get("transit_sheet", TRANSIT_SHEET)

    # --- pure validation first: unknown supply etc. => error, no write ---
    try:
        planned_inputs = [operation_inputs(r) for r in rows]
        # Validate dates/supplies now (values are checked again after recalc).
        transit_rows_from_computed(
            [{_col_letter(c).lower(): None for c in range(1, 25)} for _ in rows],
            rows,
            supply_map,
        )
        result["backup"] = backup_file(transit_path, backup_dir)
    except Exception as exc:
        result["errors"].append(str(exc))
        return result

    workbook = None
    opened_by_us = False
    before_snapshot = None
    try:
        with excel_app(visible=False) as app:
            # Excel rejects Application.Calculation before any workbook is
            # open; set it only after the workbook has been opened.
            before_snapshot = file_snapshot(transit_path)
            workbook, opened_by_us = open_saved_workbook(app, transit_path, read_only=False)
            ensure_automatic_calculation(app)
            ws_op = _find_sheet(workbook, operation_sheet)
            ws_tr = _find_sheet(workbook, transit_sheet)

            op_first = _operation_first_new_row(ws_op)
            template_op_row = op_first - 1 if op_first > 1 else None
            for idx, planned in enumerate(planned_inputs):
                r = op_first + idx
                # Prepared rows already carry formulas/styles: leave computed
                # cells alone.  Only when the target row is blank do we copy
                # the template row (formulas + style) before overwriting inputs.
                if template_op_row and _cell_value(ws_op, r, 5) in (None, "") \
                        and _cell_value(ws_op, r, 1) in (None, ""):
                    _seed_blank_row_formulas(ws_op, template_op_row, r)
                for col_letter, value in planned["cells"].items():
                    col = ord(col_letter) - ord("A") + 1
                    ws_op.Cells(r, col).Value2 = value
                ws_op.Cells(r, 2).Interior.Color = planned["fill_excel"]
                # Fail loudly if V lost its nested-IF formula (prepared or seeded).
                v_now = _cell_formula(ws_op, r, 22)
                if not _is_nested_if_formula(v_now):
                    raise RuntimeError(
                        f"Operation row {r}: column V nested-IF formula missing "
                        f"(got {v_now!r}); aborting write"
                    )
            op_last = op_first + len(rows) - 1

            ensure_automatic_calculation(app)
            app.CalculateFull()

            computed_values = []
            for idx in range(len(rows)):
                r = op_first + idx
                vals = {}
                for c in range(1, 25):
                    vals[_col_letter(c).lower()] = _cell_value(ws_op, r, c)
                vals["operation_row"] = r
                computed_values.append(vals)

            transit_plan_rows = transit_rows_from_computed(
                computed_values, rows, supply_map
            )
            tr_last_existing = _transit_last_data_row(ws_tr)
            tr_first = tr_last_existing + 1
            template_tr_row = tr_last_existing if tr_last_existing >= 1 else None
            plan = plan_transit_groups(transit_plan_rows, tr_first, supply_map)

            for entry in transit_plan_rows:
                r = tr_first + entry["index"]
                if template_tr_row:
                    _copy_template_row(ws_tr, template_tr_row, r)
                ws_tr.Cells(r, 1).Value2 = _excel_date_serial(entry["cells"]["A"])  # real date serial
                ws_tr.Cells(r, 1).NumberFormat = "dd.mm.yyyy"
                for col in range(2, 26):  # B..Y <- Operation A..X
                    ws_tr.Cells(r, col).Value2 = entry["values_b_y"][col - 2]
                ws_tr.Cells(r, 26).Value2 = entry["cells"]["Z"]
                ws_tr.Rows(r).RowHeight = ROW_HEIGHT_PT
                # Column A and Z are merged in the template rows, so copying
                # a single template row can lose their 12pt bold style. Set
                # the Owner-approved date/supply style explicitly on new rows.
                for col in (1, 26):
                    cell = ws_tr.Cells(r, col)
                    cell.Font.Name = "Saysettha OT"
                    cell.Font.Size = 12
                    cell.Font.Bold = True
                    cell.Font.Color = 0
                    cell.HorizontalAlignment = -4108
                    cell.VerticalAlignment = -4108
                    cell.WrapText = False
            _apply_merges(ws_tr, plan)
            _apply_borders(ws_tr, plan)

            # Save must really reach disk: a ReadOnly/already-open second
            # copy makes Save() silently no-op.  Verify sha256 changed.
            after_snapshot = save_workbook_verified(workbook, transit_path, before_snapshot)
            tr_last = tr_first + len(rows) - 1
            result.update(
                {
                    "ok": True,
                    "operation_first": op_first,
                    "operation_last": op_last,
                    "transit_first": tr_first,
                    "transit_last": tr_last,
                    "row_map": [
                        {
                            "fingerprint": rows[i].get("source_fingerprint", ""),
                            "operation_row": op_first + i,
                            "transit_row": tr_first + i,
                        }
                        for i in range(len(rows))
                    ],
                    "values": computed_values,
                    "saved_sha256": after_snapshot["sha256"],
                }
            )
    except ExcelUnavailableError as exc:
        result["errors"].append(str(exc))
    except Exception as exc:  # COM errors: report, do not fake success
        result["errors"].append(f"{type(exc).__name__}: {exc}")
    finally:
        if workbook is not None and opened_by_us:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass
    if result["errors"]:
        result["ok"] = False
    return result
