"""Period routing and guarded month-rollover helpers for TNLD workbooks."""

from __future__ import annotations

from copy import deepcopy
from datetime import date, datetime
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import sqlite3
import stat
from typing import Any


_PERIOD_RE = re.compile(r"^\d{4}-(0[1-9]|1[0-2])$")


class PeriodError(ValueError):
    """Raised when a row or configuration cannot be assigned to a period."""


class ExcelUnavailableError(RuntimeError):
    """Raised when a workbook operation needs Excel COM on a non-Windows host."""


def _validate_period(period: str) -> str:
    if not isinstance(period, str) or not _PERIOD_RE.fullmatch(period):
        raise PeriodError(f"Invalid period {period!r}; expected YYYY-MM")
    return period


def _to_date(value: date | str) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if not isinstance(value, str) or not value.strip():
        raise PeriodError("A received date is required to resolve a period")
    text = value.strip()
    try:
        return date.fromisoformat(text)
    except ValueError:
        for date_format in ("%d.%m.%Y", "%d/%m/%Y"):
            try:
                return datetime.strptime(text, date_format).date()
            except ValueError:
                pass
        raise PeriodError(
            f"Invalid date {value!r}; expected ISO YYYY-MM-DD or day-first DD.MM.YYYY"
        )


def period_for_date(d: date | str) -> str:
    """Return the YYYY-MM period for an ISO, day-first, or date value."""
    resolved = _to_date(d)
    return f"{resolved.year:04d}-{resolved.month:02d}"


def resolve_period(config: dict, received_date: Any) -> str:
    """Route by the row's received/S date, not by the system clock."""
    if isinstance(received_date, dict):
        received_date = received_date.get("date_s") or received_date.get("received_date")
    period = period_for_date(received_date)
    periods = config.get("periods")
    if not isinstance(periods, dict) or period not in periods:
        raise PeriodError(f"Period {period} is not configured; refusing to route to another month")
    # active_period is an operational hint; row date remains authoritative.
    return period


def split_rows_by_period(rows: list[dict]) -> dict[str, list[dict]]:
    """Group rows by date_s; reject any missing or invalid S date."""
    grouped: dict[str, list[dict]] = {}
    for index, row in enumerate(rows):
        if not isinstance(row, dict):
            raise PeriodError(f"Row {index + 1} is not a mapping")
        value = row.get("date_s")
        try:
            period = period_for_date(value)
        except PeriodError as exc:
            raise PeriodError(f"Row {index + 1} has missing or invalid date_s: {exc}") from exc
        grouped.setdefault(period, []).append(row)
    return grouped


def check_template(template_path: str, period: str) -> dict:
    """Check a synthetic JSON manifest or inspect an Excel template read-only."""
    _validate_period(period)
    path = Path(template_path).expanduser()
    errors: list[str] = []
    warnings: list[str] = []
    if not path.is_file():
        errors.append(f"Template not found: {template_path}")
        return {"ok": False, "period": period, "errors": errors, "warnings": warnings}

    suffix = path.suffix.lower()
    try:
        if suffix == ".json":
            manifest = json.loads(path.read_text(encoding="utf-8"))
            _check_manifest(manifest, errors, warnings)
        elif suffix == ".xlsx":
            _check_xlsx(path, errors, warnings)
        elif suffix == ".xls":
            if os.name != "nt":
                raise ExcelUnavailableError(
                    "Excel COM template validation requires Windows with Microsoft Excel installed"
                )
            _check_xls_com(path, errors, warnings)
        else:
            errors.append(
                f"Unsupported template type {suffix or '(no extension)'}; expected .xlsx, .xls, or a test .json manifest"
            )
    except (json.JSONDecodeError, OSError) as exc:
        errors.append(f"Cannot read template: {exc}")
    return {"ok": not errors, "period": period, "errors": errors, "warnings": warnings}


def _check_names(
    sheet_names: list[str],
    errors: list[str],
    *,
    operation_v_formula: bool,
    transit_rows: dict[int, list[Any]],
    calculation: str,
) -> None:
    plain_summary = [
        name for name in sheet_names
        if name.strip().upper().startswith("SUMMERY")
        and not name.strip().upper().startswith("SUMMERY PTTLAO")
    ]
    if not plain_summary:
        errors.append("Missing required sheet starting with 'SUMMERY' (excluding 'SUMMERY PTTLAO')")
    elif len(plain_summary) > 1:
        errors.append("Expected exactly one required plain 'SUMMERY' sheet; found multiple")
    normalized_names = [name.strip() for name in sheet_names]
    if "Operation" not in normalized_names:
        errors.append("Missing required sheet 'Operation'")
    if "Transit operation to TNLD" not in normalized_names:
        errors.append("Missing required sheet 'Transit operation to TNLD'")
    if not operation_v_formula:
        errors.append("Operation column V has no formulas")
    for row_number in (5, 6):
        if not any(value not in (None, "") for value in transit_rows.get(row_number, [])):
            errors.append(f"Transit operation to TNLD headers are missing in row {row_number}")
    if not any(value not in (None, "") for value in transit_rows.get(7, [])):
        errors.append("Transit operation to TNLD template date rows are missing at row 7 or below")
    if str(calculation).strip().lower() not in {"auto", "automatic"}:
        errors.append("Excel calculation mode is not automatic")


def _check_manifest(manifest: Any, errors: list[str], warnings: list[str]) -> None:
    if not isinstance(manifest, dict):
        errors.append("Template manifest must be a JSON object")
        return
    sheets = manifest.get("sheet_names", [])
    if not isinstance(sheets, list) or any(not isinstance(item, str) for item in sheets):
        errors.append("Template manifest 'sheet_names' must be a list of strings")
        return
    transit_rows_raw = manifest.get("transit_rows", {})
    transit_rows: dict[int, list[Any]] = {}
    if isinstance(transit_rows_raw, dict):
        for key, value in transit_rows_raw.items():
            try:
                transit_rows[int(key)] = value if isinstance(value, list) else []
            except (TypeError, ValueError):
                continue
    _check_names(
        sheets,
        errors,
        operation_v_formula=bool(manifest.get("operation_v_formula", False)),
        transit_rows=transit_rows,
        calculation=manifest.get("calculation", ""),
    )
    if not any(name.strip().upper().startswith("SUMMERY PTTLAO") for name in sheets):
        warnings.append("Optional 'SUMMERY PTTLAO' sheet is not present")


def _check_xlsx(path: Path, errors: list[str], warnings: list[str]) -> None:
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise ExcelUnavailableError("openpyxl is required to inspect .xlsx templates off-Windows") from exc
    workbook = load_workbook(path, read_only=True, data_only=False)
    try:
        names = list(workbook.sheetnames)
        operation_formula = False
        if "Operation" in names:
            operation = workbook["Operation"]
            operation_formula = any(
                isinstance(operation.cell(row=row_number, column=22).value, str)
                and operation.cell(row=row_number, column=22).value.startswith("=")
                for row_number in range(1, operation.max_row + 1)
            )
        transit_rows: dict[int, list[Any]] = {}
        if "Transit operation to TNLD" in names:
            transit = workbook["Transit operation to TNLD"]
            for row_number in (5, 6, 7):
                transit_rows[row_number] = list(
                    next(
                        transit.iter_rows(
                            min_row=row_number,
                            max_row=row_number,
                            values_only=True,
                        ),
                        (),
                    )
                )
        calculation = getattr(getattr(workbook, "calculation", None), "calcMode", None) or "auto"
        _check_names(
            names,
            errors,
            operation_v_formula=operation_formula,
            transit_rows=transit_rows,
            calculation=calculation,
        )
        if not any(name.strip().upper().startswith("SUMMERY PTTLAO") for name in names):
            warnings.append("Optional 'SUMMERY PTTLAO' sheet is not present")
    finally:
        workbook.close()


def _check_xls_com(path: Path, errors: list[str], warnings: list[str]) -> None:
    if os.name != "nt":
        raise ExcelUnavailableError(
            "Excel COM template validation requires Windows with Microsoft Excel installed"
        )
    try:
        import win32com.client
    except ImportError as exc:
        raise ExcelUnavailableError("pywin32 and Microsoft Excel are required to inspect .xls templates") from exc
    app = None
    workbook = None
    try:
        app = win32com.client.DispatchEx("Excel.Application")
        app.Visible = False
        app.DisplayAlerts = False
        workbook = app.Workbooks.Open(str(path.resolve()), ReadOnly=True)
        names = [str(workbook.Worksheets(index).Name) for index in range(1, workbook.Worksheets.Count + 1)]
        operation_formula = False
        try:
            operation = workbook.Worksheets("Operation")
            used_rows = operation.UsedRange.Rows.Count
            operation_formula = any(
                str(operation.Cells(row, 22).Formula).startswith("=")
                for row in range(1, used_rows + 1)
            )
        except Exception:
            pass
        transit_rows: dict[int, list[Any]] = {}
        try:
            transit = workbook.Worksheets("Transit operation to TNLD")
            for row_number in (5, 6, 7):
                transit_rows[row_number] = [transit.Cells(row_number, col).Value for col in range(1, 27)]
        except Exception:
            pass
        _check_names(
            names,
            errors,
            operation_v_formula=operation_formula,
            transit_rows=transit_rows,
            calculation="auto" if app.Calculation == -4105 else "manual",
        )
        if not any(name.strip().upper().startswith("SUMMERY PTTLAO") for name in names):
            warnings.append("Optional 'SUMMERY PTTLAO' sheet is not present")
    finally:
        if workbook is not None:
            workbook.Close(SaveChanges=False)
        if app is not None:
            app.Quit()


def _period_path(path_value: str, source_period: str, target_period: str) -> str:
    raw = str(path_value)
    replacements = {
        "{period}": target_period,
        "{year}": target_period[:4],
        "{month}": target_period[5:],
    }
    if any(token in raw for token in replacements):
        for token, replacement in replacements.items():
            raw = raw.replace(token, replacement)
        return raw

    source_token = re.compile(rf"(?<![A-Za-z0-9]){re.escape(source_period)}(?![A-Za-z0-9])")
    if source_token.search(raw):
        return source_token.sub(target_period, raw)
    target_token = re.compile(rf"(?<![A-Za-z0-9]){re.escape(target_period)}(?![A-Za-z0-9])")
    if target_token.search(raw):
        return raw
    raise ValueError(
        f"Cannot derive rollover path from {raw!r}: use {{period}}, {{year}}, or {{month}} "
        f"placeholders, an exact {source_period} period token, or an explicit target-period path"
    )


def new_month(config: dict, period: str, template_path: str) -> dict:
    """Validate first, then return a copied config with a derived new period entry."""
    try:
        _validate_period(period)
    except PeriodError as exc:
        return {"ok": False, "period": period, "config": deepcopy(config), "created": [], "errors": [str(exc)]}
    periods = config.get("periods") if isinstance(config, dict) else None
    if not isinstance(periods, dict) or not periods:
        return {"ok": False, "period": period, "config": deepcopy(config), "created": [], "errors": ["Configuration must contain at least one period entry"]}
    if period in periods:
        return {"ok": False, "period": period, "config": deepcopy(config), "created": [], "errors": [f"Period {period} is already configured"]}

    validation = check_template(template_path, period)
    if not validation["ok"]:
        return {
            "ok": False,
            "period": period,
            "config": deepcopy(config),
            "created": [],
            "errors": validation["errors"],
        }

    earlier = sorted((key for key in periods if _PERIOD_RE.fullmatch(key) and key < period))
    if not earlier:
        return {"ok": False, "period": period, "config": deepcopy(config), "created": [], "errors": [f"No configured source period exists before {period}"]}
    source_period = earlier[-1]
    source_entry = periods[source_period]
    entry: dict[str, Any] = {}
    for key in ("summary_sheet_prefix", "pttlao_sheet_prefix"):
        if key in source_entry:
            entry[key] = source_entry[key]
        elif key in config:
            entry[key] = config[key]

    # The supplied template IS the new delivery workbook path/name (it may be a
    # renamed January copy with no ISO token); other paths must have explicit
    # period tokens rather than guessed filename edits.
    try:
        entry["delivery"] = str(template_path)
        for key in ("transit", "sync_copies", "archive_dir"):
            if key not in source_entry:
                return {"ok": False, "period": period, "config": deepcopy(config), "created": [], "errors": [f"Source period {source_period} is missing required config field {key!r}"]}
            value = source_entry[key]
            if key == "sync_copies":
                if isinstance(value, str):
                    value = [value]
                if not isinstance(value, list):
                    return {"ok": False, "period": period, "config": deepcopy(config), "created": [], "errors": [f"Source period {source_period} field 'sync_copies' must be a string or list"]}
                entry[key] = [_period_path(path, source_period, period) for path in value]
            else:
                entry[key] = _period_path(value, source_period, period)
    except ValueError as exc:
        return {"ok": False, "period": period, "config": deepcopy(config), "created": [], "errors": [str(exc)]}

    updated = deepcopy(config)
    updated["periods"][period] = entry
    created = [entry["delivery"], entry["transit"], *entry["sync_copies"]]
    return {"ok": True, "period": period, "config": updated, "created": created, "errors": []}


def close_month(config: dict, period: str) -> dict:
    """Snapshot configured period files and any local SQLite ledger read-only."""
    try:
        _validate_period(period)
    except PeriodError as exc:
        return {"ok": False, "period": period, "archive_dir": "", "files": [], "errors": [str(exc)]}
    entry = config.get("periods", {}).get(period) if isinstance(config, dict) else None
    if not isinstance(entry, dict):
        return {"ok": False, "period": period, "archive_dir": "", "files": [], "errors": [f"Period {period} is not configured"]}
    archive_value = entry.get("archive_dir")
    if not archive_value:
        return {"ok": False, "period": period, "archive_dir": "", "files": [], "errors": [f"Period {period} is missing archive_dir"]}
    archive_dir = Path(str(archive_value)).expanduser()
    sync_value = entry.get("sync_copies") or []
    if isinstance(sync_value, str):
        sync_value = [sync_value]
    if not isinstance(sync_value, (list, tuple)):
        return {"ok": False, "period": period, "archive_dir": str(archive_dir), "files": [], "errors": ["sync_copies must be a path string or a list of paths"]}
    source_values = [entry.get("delivery"), entry.get("transit"), *sync_value]
    configured_sources = [Path(str(value)).expanduser() for value in source_values if value]
    if not configured_sources:
        return {"ok": False, "period": period, "archive_dir": str(archive_dir), "files": [], "errors": [f"No archive source files configured for period {period}"]}

    ledger_sources = _ledger_paths(config)
    all_sources = configured_sources + [path for path in ledger_sources if path not in configured_sources]
    missing = [path for path in all_sources if not path.is_file()]
    if missing:
        return {
            "ok": False,
            "period": period,
            "archive_dir": str(archive_dir),
            "files": [],
            "errors": [f"Archive source not found: {path}" for path in missing],
        }

    errors: list[str] = []
    archived: list[dict[str, str]] = []
    try:
        archive_dir.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        return {"ok": False, "period": period, "archive_dir": str(archive_dir), "files": [], "errors": [f"Could not create archive directory: {exc}"]}

    for source in all_sources:
        try:
            destination = _archive_destination(archive_dir, source)
            if not destination.exists():
                if source in ledger_sources:
                    _sqlite_snapshot(source, destination)
                else:
                    shutil.copy2(source, destination)
            copied_hash = _sha256(destination)
            if source in ledger_sources:
                snapshot_connection = sqlite3.connect(str(destination))
                try:
                    integrity = snapshot_connection.execute("PRAGMA integrity_check").fetchone()[0]
                finally:
                    snapshot_connection.close()
                if integrity != "ok":
                    errors.append(f"SQLite archive integrity check failed for {source}: {integrity}")
                    continue
            elif copied_hash != _sha256(source):
                errors.append(f"Archive SHA-256 mismatch for {source}")
                continue
            destination.chmod(destination.stat().st_mode & ~stat.S_IWUSR & ~stat.S_IWGRP & ~stat.S_IWOTH)
            archived.append({"path": str(destination), "sha256": copied_hash})
        except (OSError, sqlite3.Error) as exc:
            errors.append(f"Could not archive {source}: {exc}")
    return {
        "ok": not errors and bool(archived),
        "period": period,
        "archive_dir": str(archive_dir),
        "files": archived,
        "errors": errors,
    }


def _ledger_paths(config: dict) -> list[Path]:
    candidates: list[Path] = []
    for key in ("ledger_db", "database_path", "sqlite_path"):
        value = config.get(key)
        if value:
            candidates.append(Path(str(value)).expanduser())
    data_dir = config.get("data_dir")
    if data_dir:
        directory = Path(str(data_dir)).expanduser()
        candidates.extend(directory.glob("*.db"))
        candidates.extend(directory.glob("*.sqlite"))
        candidates.extend(directory.glob("*.sqlite3"))
    unique: list[Path] = []
    seen: set[str] = set()
    for path in candidates:
        key = str(path.resolve())
        if path.is_file() and key not in seen:
            unique.append(path)
            seen.add(key)
    return unique


def _archive_destination(archive_dir: Path, source: Path) -> Path:
    destination = archive_dir / source.name
    suffix = 1
    source_hash = _sha256(source)
    while destination.exists() and _sha256(destination) != source_hash:
        destination = archive_dir / f"{source.stem}-{suffix}{source.suffix}"
        suffix += 1
    return destination


def _sqlite_snapshot(source: Path, destination: Path) -> None:
    source_connection = sqlite3.connect(str(source))
    destination_connection = sqlite3.connect(str(destination))
    try:
        source_connection.backup(destination_connection)
        destination_connection.commit()
    finally:
        destination_connection.close()
        source_connection.close()


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()
