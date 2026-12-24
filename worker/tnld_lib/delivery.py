"""Excel COM writer for appending normalized rows to the Delivery summary.

The layout planner is pure Python so its merge and fill decisions can be tested
on Linux. COM imports and Excel interaction happen only inside functions.
"""
from __future__ import annotations

import os
import re
from contextlib import AbstractContextManager
from datetime import date, datetime
from typing import Any, Iterable, Mapping, Sequence


class ExcelUnavailableError(RuntimeError):
    """Raised when a Windows Excel COM session cannot be created."""


class WorkbookLockedError(RuntimeError):
    """Raised when a workbook is open in Excel with unsaved edits."""


class WorkbookLayoutError(RuntimeError):
    """Raised when the summary template cannot be changed without overwriting data."""


_GROUP_COLUMNS = {"D": "refinery", "Q": "po", "R": "im4", "S": "date_s"}
_COLUMN_NUMBERS = {"D": 4, "Q": 17, "R": 18, "S": 19}
_XL_CALCULATION_AUTOMATIC = -4105
_XL_SOLID = 1
_XL_PASTE_FORMATS = -4122


def find_summary_sheet(wb_sheetnames: list[str], prefix: str = "SUMMERY") -> str:
    """Find exactly one summary sheet, excluding the separate PTTLAO summary."""
    wanted = str(prefix).strip().casefold()
    candidates = []
    for name in wb_sheetnames:
        trimmed = str(name).strip()
        folded = trimmed.casefold()
        if not folded.startswith(wanted):
            continue
        if wanted == "summery" and folded.startswith("summery pttlao"):
            continue
        candidates.append(trimmed)
    if len(candidates) != 1:
        raise ValueError(f"Expected exactly one {prefix!r} summary sheet; found {len(candidates)}: {candidates}")
    return candidates[0]


def _group_key(row: Mapping[str, Any]) -> tuple[Any, Any, Any]:
    return (row.get("refinery"), row.get("po"), row.get("date_s"))


def _column_value(row: Mapping[str, Any], column: str) -> Any:
    return row.get(_GROUP_COLUMNS[column])


def _range_bounds(address: str) -> tuple[str, int, int] | None:
    """Read a vertical Excel merge address such as ``$D$8:$D$12``."""
    text = str(address).replace("$", "").replace("'", "")
    match = re.fullmatch(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", text, flags=re.IGNORECASE)
    if not match or match.group(1).upper() != match.group(3).upper():
        return None
    return match.group(1).upper(), int(match.group(2)), int(match.group(4))


def _range_address(column: str, start: int, end: int) -> str:
    return f"{column}{start}:{column}{end}"


def plan_summary_layout(
    rows: Sequence[Mapping[str, Any]],
    existing_last_row: int,
    merge_cells: Iterable[str] = (),
    preceding_row: Mapping[str, Any] | None = None,
) -> dict:
    """Plan row fills and safe vertical merges without Excel or other side effects.

    ``preceding_row`` contains the normalized values in the final existing data
    row. Existing vertical merge addresses are supplied as A1-style strings.
    """
    if not rows:
        return {
            "first_row": existing_last_row + 1,
            "last_row": existing_last_row,
            "row_map": [],
            "colors": [],
            "merges": [],
            "unmerge": [],
            "restore_merges": [],
        }
    first = existing_last_row + 1
    last = existing_last_row + len(rows)
    row_map = [{"fingerprint": row.get("source_fingerprint"), "summary_row": first + i} for i, row in enumerate(rows)]
    colors = []
    for offset, row in enumerate(rows):
        product = str(row.get("product") or "").strip().casefold()
        if product in {"regular", "regular91"}:
            rgb = (255, 0, 0)
        elif product == "gasoil":
            rgb = (166, 166, 166)
        else:
            rgb = None
        colors.append({"summary_row": first + offset, "rgb": rgb, "excel_color": _excel_rgb(*rgb) if rgb else None})

    old_merges = list(dict.fromkeys(str(item) for item in merge_cells))
    parsed_merges = [(address, _range_bounds(address)) for address in old_merges]
    parsed_merges = [(address, bounds) for address, bounds in parsed_merges if bounds]
    unmerge: list[str] = []
    restore: list[str] = []
    for address, bounds in parsed_merges:
        column, start, end = bounds
        if end < first or start > last:
            continue
        unmerge.append(address)
        if start < first:
            restore.append(_range_address(column, start, first - 1))
        if end > last:
            restore.append(_range_address(column, last + 1, end))

    planned_merges: list[dict] = []
    for column, field in _GROUP_COLUMNS.items():
        # A group boundary includes refinery, PO, and date. This prevents a
        # visually identical field value from joining across a different run.
        sequence: list[tuple[int, Mapping[str, Any]]] = []
        if preceding_row is not None:
            sequence.append((existing_last_row, preceding_row))
        sequence.extend((first + idx, row) for idx, row in enumerate(rows))
        start_idx = 0
        while start_idx < len(sequence):
            start_row, start_data = sequence[start_idx]
            value = _column_value(start_data, column)
            key = _group_key(start_data)
            end_idx = start_idx
            if value not in (None, ""):
                while end_idx + 1 < len(sequence):
                    _, next_data = sequence[end_idx + 1]
                    if _column_value(next_data, column) != value or _group_key(next_data) != key:
                        break
                    end_idx += 1
            end_row = sequence[end_idx][0]
            if value not in (None, "") and end_row > start_row and end_row >= first:
                merge_start = start_row
                # If the immediately preceding row is already merged into a
                # longer equal-value group, extend that existing group too.
                if start_row == existing_last_row and preceding_row is not None:
                    prior_ranges = [
                        (lo, hi) for addr, bounds in parsed_merges
                        if bounds and bounds[0] == column
                        for lo, hi in [(bounds[1], bounds[2])]
                        if lo <= existing_last_row <= hi
                    ]
                    if prior_ranges:
                        merge_start = min(lo for lo, _ in prior_ranges)
                planned_merges.append({
                    "column": column,
                    "start_row": merge_start,
                    "end_row": end_row,
                    "value": value,
                })
            start_idx = end_idx + 1

    # A previous-row extension replaces the old merge. Remove any duplicate
    # planned ranges and sort for deterministic output.
    unique_merges = {
        (item["column"], item["start_row"], item["end_row"]): item
        for item in planned_merges
    }
    planned_merges = sorted(unique_merges.values(), key=lambda item: (item["start_row"], item["column"], item["end_row"]))
    for planned in planned_merges:
        if planned["start_row"] > existing_last_row or planned["end_row"] <= existing_last_row:
            continue
        # An existing merge ending at the preceding data row must be removed
        # before Excel can replace it with the longer range.
        for address, bounds in parsed_merges:
            if (
                bounds
                and bounds[0] == planned["column"]
                and bounds[1] < bounds[2]
                and bounds[1] <= existing_last_row <= bounds[2]
            ):
                unmerge.append(address)
    unmerge = list(dict.fromkeys(unmerge))
    # A planned group extension can reuse an existing merge's upper portion.
    # Do not restore that upper portion separately or it would overlap the new
    # merge. Keep any non-overlapping pieces of all other stale template merges.
    restore_without_overlap: list[str] = []
    for address in restore:
        bounds = _range_bounds(address)
        if not bounds:
            restore_without_overlap.append(address)
            continue
        column, start, end = bounds
        pieces = [(start, end)]
        for planned in planned_merges:
            if planned["column"] != column:
                continue
            next_pieces = []
            for piece_start, piece_end in pieces:
                if planned["end_row"] < piece_start or planned["start_row"] > piece_end:
                    next_pieces.append((piece_start, piece_end))
                else:
                    if planned["start_row"] > piece_start:
                        next_pieces.append((piece_start, planned["start_row"] - 1))
                    if planned["end_row"] < piece_end:
                        next_pieces.append((planned["end_row"] + 1, piece_end))
            pieces = next_pieces
        restore_without_overlap.extend(
            _range_address(column, piece_start, piece_end)
            for piece_start, piece_end in pieces
            if piece_start < piece_end
        )
    return {
        "first_row": first,
        "last_row": last,
        "row_map": row_map,
        "colors": colors,
        "merges": planned_merges,
        "unmerge": unmerge,
        "restore_merges": sorted(set(restore_without_overlap)),
    }


def _excel_rgb(red: int, green: int, blue: int) -> int:
    """Excel COM expects a COLORREF integer (red in the low byte)."""
    return red + (green << 8) + (blue << 16)


class _ExcelSession(AbstractContextManager):
    """Private COM session that reuses a saved open workbook when available."""

    def __init__(self, path: str):
        self.path = os.path.abspath(path)
        self.client = None
        self.app = None
        self.workbook = None
        self.owns_app = False
        self.opened_workbook = False

    def __enter__(self):
        if os.name != "nt":
            raise ExcelUnavailableError("Excel COM is available only on Windows; no workbook was changed.")
        try:
            import win32com.client as client
        except ImportError as exc:
            raise ExcelUnavailableError("pywin32/win32com is required for Excel COM workbook writes.") from exc
        self.client = client
        active = None
        try:
            active = client.GetActiveObject("Excel.Application")
        except Exception:
            active = None
        if active is not None:
            for book in active.Workbooks:
                try:
                    if os.path.normcase(os.path.abspath(book.FullName)) == os.path.normcase(self.path):
                        if not bool(book.Saved):
                            raise WorkbookLockedError(f"Workbook is open in Excel with unsaved edits: {self.path}")
                        if bool(book.ReadOnly):
                            raise WorkbookLockedError(f"Workbook is open in Excel as read-only: {self.path}")
                        self.app = active
                        self.workbook = book
                        break
                except WorkbookLockedError:
                    raise
                except Exception:
                    continue
        if self.app is None:
            try:
                self.app = client.DispatchEx("Excel.Application")
            except Exception as exc:
                raise ExcelUnavailableError(f"Could not start Excel COM automation; verify Excel is installed: {exc}") from exc
            self.owns_app = True
            try:
                self.app.Visible = False
                self.app.DisplayAlerts = False
                self.app.ScreenUpdating = False
                self.app.Calculation = _XL_CALCULATION_AUTOMATIC
            except Exception as exc:
                self.__exit__(None, None, None)
                raise ExcelUnavailableError(f"Excel COM automation is unavailable or could not be configured: {exc}") from exc
            try:
                self.workbook = self.app.Workbooks.Open(self.path, UpdateLinks=0, ReadOnly=False)
                self.opened_workbook = True
                if bool(self.workbook.ReadOnly):
                    self.__exit__(None, None, None)
                    raise WorkbookLockedError(f"Workbook opened read-only; refusing to write: {self.path}")
            except Exception as exc:
                self.__exit__(None, None, None)
                if isinstance(exc, WorkbookLockedError):
                    raise
                raise WorkbookLockedError(f"Could not open workbook for a safe Excel write: {self.path}: {exc}") from exc
        else:
            try:
                self.app.Calculation = _XL_CALCULATION_AUTOMATIC
            except Exception as exc:
                raise WorkbookLayoutError(f"Could not set Excel calculation to Automatic: {exc}") from exc
        return self

    def __exit__(self, exc_type, exc, tb):
        try:
            if self.opened_workbook and self.workbook is not None:
                self.workbook.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if self.owns_app and self.app is not None:
                self.app.Quit()
        except Exception:
            pass
        self.workbook = None
        self.app = None
        return False


def _used_last_row(ws) -> int:
    try:
        used = ws.UsedRange
        return int(used.Row + used.Rows.Count - 1)
    except Exception:
        return 1


def _last_data_row(ws, used_last: int) -> int:
    # A summary detail row has a truck, delivery, or invoice. Styled blank
    # template rows and formula-free placeholders are not considered data.
    # Excel's UsedRange can reach row 65202 on real workbooks because of stray
    # formatting, so find the last populated cell per detail column with
    # End(xlUp) instead of reading every row over COM.
    xl_up = -4162
    last = 0
    try:
        bottom = int(ws.Rows.Count)
        for col in (3, 5, 6):
            row_num = int(ws.Cells(bottom, col).End(xl_up).Row)
            if row_num > last:
                last = row_num
        return last if last else 5
    except Exception:
        last = 0
    for row_num in range(1, max(used_last, 6) + 1):
        values = [ws.Cells(row_num, col).Value for col in (3, 5, 6)]
        if any(value not in (None, "") for value in values):
            last = row_num
    return last if last else 5


def _merge_addresses(ws, columns: Sequence[int], scan_last: int) -> list[str]:
    addresses: set[str] = set()
    for col in columns:
        for row_num in range(1, scan_last + 1):
            cell = ws.Cells(row_num, col)
            try:
                if cell.MergeCells:
                    addresses.add(str(cell.MergeArea.Address).replace("$", ""))
            except Exception:
                continue
    return sorted(addresses)


def _merged_value_at(ws, column: int, row_num: int) -> Any:
    cell = ws.Cells(row_num, column)
    try:
        return cell.MergeArea.Cells(1, 1).Value if cell.MergeCells else cell.Value
    except Exception:
        return cell.Value


def _row_snapshot(ws, row_num: int) -> dict:
    date_value = _merged_value_at(ws, 19, row_num)
    if isinstance(date_value, datetime):
        date_value = date_value.date().isoformat()
    elif isinstance(date_value, date):
        date_value = date_value.isoformat()
    elif isinstance(date_value, str):
        text = date_value.strip()
        day_first = re.fullmatch(r"(\d{1,2})[.](\d{1,2})[.](\d{4})", text)
        if day_first:
            try:
                date_value = date(
                    int(day_first.group(3)), int(day_first.group(2)), int(day_first.group(1))
                ).isoformat()
            except ValueError:
                pass
    return {
        "refinery": _merged_value_at(ws, 4, row_num),
        "po": _merged_value_at(ws, 17, row_num),
        "im4": _merged_value_at(ws, 18, row_num),
        "date_s": date_value,
    }


def _summary_date_text(value: Any) -> Any:
    """Keep SUMMERY dates as day-first text, matching the current detail rows.

    The summary sheet stores dates like ``23.12.2026`` as text. Converting
    them to datetime and assigning through COM lets the timezone shift the
    serial to the previous day, and copied legacy date formats then display
    the wrong date. Returning text keeps the exact source day visible.
    """
    if value is None:
        return value
    if isinstance(value, datetime):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")
    text = str(value).strip()
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", text):
        try:
            return date.fromisoformat(text).strftime("%d.%m.%Y")
        except ValueError:
            return value
    return value


def _next_serial(ws, existing_last: int, count: int) -> list[Any]:
    maximum = 0
    for row_num in range(1, existing_last + 1):
        value = ws.Cells(row_num, 1).Value
        try:
            maximum = max(maximum, int(float(value)))
        except (TypeError, ValueError, OverflowError):
            continue
    return list(range(maximum + 1, maximum + count + 1))


def _summary_values(row: Mapping[str, Any], serial: Any) -> tuple:
    """Map TxRow fields to A:T; optional loss_gain defaults to a blank B cell."""
    fields = (
        serial,
        row.get("loss_gain", ""),
        row.get("truck"),
        row.get("refinery"),
        row.get("delivery_no"),
        row.get("invoice_no"),
        row.get("product"),
        row.get("quantity_l"),
        row.get("lrt30_l"),
        row.get("temp_orig"),
        row.get("den_orig"),
        row.get("loaded_date"),
        row.get("received_date"),
        row.get("temp_recv"),
        row.get("den_recv"),
        row.get("remark"),
        row.get("po"),
        row.get("im4"),
        row.get("date_s"),
        None,
    )
    return tuple(_summary_date_text(value) for value in fields)


def append_summary_rows(
    delivery_path: str,
    period: str,
    rows: list[dict],
    config: dict,
    backup_path: str | None = None,
) -> dict:
    """Append rows to the correct summary sheet through Excel COM and save.

    Rows use the TxRow contract. Optional ``loss_gain`` fills summary column B
    and defaults to blank; optional ``source_fingerprint`` populates row_map.
    """
    result = {"ok": False, "sheet": None, "first_row": None, "last_row": None, "rows_added": 0, "row_map": [], "warnings": [], "errors": []}
    if not rows:
        result.update(ok=True, warnings=["No rows supplied; workbook was not opened."])
        return result
    if not os.path.isfile(delivery_path):
        result["errors"].append(f"Delivery workbook does not exist: {delivery_path}")
        return result
    if not str(delivery_path).lower().endswith(".xlsx"):
        result["errors"].append("Delivery summary writer accepts .xlsx workbooks only.")
        return result

    try:
        from . import excel
    except ImportError as exc:
        raise ExcelUnavailableError("The shared worker.tnld_lib.excel helpers are required for safe workbook writes.") from exc

    wb = None
    opened_by_us = False
    write_verified = False
    try:
        with excel.excel_app(visible=False) as app:
            try:
                wb, opened_by_us = excel.open_saved_workbook(app, delivery_path, read_only=False)
            except excel.WorkbookLockedError as exc:
                raise WorkbookLockedError(str(exc)) from exc
            except excel.ExcelUnavailableError as exc:
                raise ExcelUnavailableError(str(exc)) from exc
            try:
                before = excel.file_snapshot(delivery_path)
                try:
                    writer_app = wb.Application
                except Exception:
                    writer_app = app
                excel.ensure_automatic_calculation(writer_app)

                names = [str(wb.Worksheets(index).Name) for index in range(1, wb.Worksheets.Count + 1)]
                sheet_name = find_summary_sheet(names, str(config.get("summary_sheet_prefix", "SUMMERY")))
                ws = wb.Worksheets(sheet_name)
                used_last = _used_last_row(ws)
                existing_last = _last_data_row(ws, used_last)
                first = existing_last + 1
                last = existing_last + len(rows)

                # Do not overwrite nonblank template or footer cells. The caller can
                # resolve an unexpected populated block before retrying.
                for row_num in range(first, last + 1):
                    occupied = []
                    for col in range(1, 21):
                        cell = ws.Cells(row_num, col)
                        occupied.extend((cell.Value, cell.Formula))
                    if any(value not in (None, "") for value in occupied):
                        raise WorkbookLayoutError(f"Refusing to overwrite nonblank summary template row {row_num}.")

                # Only merges that touch the existing last row or the new block
                # matter to the layout plan. Scanning further (UsedRange can be
                # 65202 rows) means tens of thousands of slow COM property reads.
                merges = _merge_addresses(ws, tuple(_COLUMN_NUMBERS.values()), max(last, existing_last))
                previous = _row_snapshot(ws, existing_last) if existing_last > 5 else None
                plan = plan_summary_layout(rows, existing_last, merges, previous)

                # Copy formats from the last existing data row, which is the
                # current Owner layout. Older template rows may carry legacy
                # date/text formats that display newly appended dates wrong
                # (m/d/yyyy plus timezone shift on real datetime values).
                reference_row = existing_last if existing_last >= 5 else None
                if reference_row is None:
                    for row_num in range(6, max(used_last, 6) + 1):
                        if ws.Cells(row_num, 7).Value not in (None, ""):
                            reference_row = row_num
                            break
                if reference_row is None:
                    reference_row = max(6, min(existing_last, used_last))
                source_range = ws.Range(ws.Cells(reference_row, 1), ws.Cells(reference_row, 20))
                target_range = ws.Range(ws.Cells(first, 1), ws.Cells(last, 20))
                source_range.Copy()
                target_range.PasteSpecial(Paste=_XL_PASTE_FORMATS)
                try:
                    writer_app.CutCopyMode = False
                except Exception:
                    pass

                # Only the summary grouping columns D/Q/R/S are changed.
                for address in plan["unmerge"]:
                    ws.Range(address).UnMerge()
                serials = _next_serial(ws, existing_last, len(rows))
                matrix = tuple(_summary_values(row, serial) for row, serial in zip(rows, serials))
                ws.Range(ws.Cells(first, 1), ws.Cells(last, 20)).Value = matrix

                for color in plan["colors"]:
                    if color["excel_color"] is not None:
                        cell = ws.Cells(color["summary_row"], 7)
                        cell.Interior.Pattern = _XL_SOLID
                        cell.Interior.Color = color["excel_color"]

                for merge in plan["merges"]:
                    ws.Range(_range_address(merge["column"], merge["start_row"], merge["end_row"])).Merge()
                for address in plan["restore_merges"]:
                    try:
                        ws.Range(address).Merge()
                    except Exception as exc:
                        result["warnings"].append(f"Could not restore blank template merge {address}: {exc}")

                try:
                    excel.ensure_automatic_calculation(writer_app)
                    after = excel.save_workbook_verified(wb, delivery_path, before)
                except excel.WorkbookLockedError as exc:
                    raise WorkbookLockedError(str(exc)) from exc
                except Exception as exc:
                    raise WorkbookLayoutError(f"Workbook save or on-disk verification failed: {exc}") from exc
                if not after or after.get("sha256") == before.get("sha256"):
                    raise WorkbookLayoutError("Workbook save verification returned no changed on-disk sha256.")

                write_verified = True
                result.update(
                    ok=True,
                    sheet=sheet_name,
                    first_row=first,
                    last_row=last,
                    rows_added=len(rows),
                    row_map=plan["row_map"],
                )
                if opened_by_us:
                    excel.close_workbook_if_opened(wb, opened_by_us, save=False)
            finally:
                if wb is not None and not write_verified:
                    try:
                        # Even a workbook reused from the user's Excel is closed on
                        # failure to discard partial edits instead of leaving an
                        # unsaved half-write for the user to save later.
                        wb.Close(SaveChanges=False)
                    except Exception as exc:
                        raise WorkbookLayoutError(f"Failed to abandon partial workbook edits: {exc}") from exc
    except excel.WorkbookLockedError as exc:
        raise WorkbookLockedError(str(exc)) from exc
    except excel.ExcelUnavailableError as exc:
        raise ExcelUnavailableError(str(exc)) from exc
    return result
