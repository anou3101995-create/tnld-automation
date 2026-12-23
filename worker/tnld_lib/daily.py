"""Parsing and validation for TNLD daily delivery sheets.

This module is intentionally independent of Excel COM and is safe to import on
Linux. Workbook reads use openpyxl only.
"""
from __future__ import annotations

import hashlib
import re
import statistics
from collections import Counter
from datetime import date, datetime
from typing import Any, Iterable, Mapping, Sequence


class StructureError(ValueError):
    """Raised when a daily sheet has an unknown or incomplete header layout."""


_HEADER_ALIASES: dict[str, tuple[str, ...]] = {
    "serial_no": ("no", "serial", "serialno", "number"),
    "truck": ("truckno", "trucknumber", "truck"),
    "refinery": ("refinery",),
    "delivery_no": ("deliveryno", "deliverynumber", "delivery"),
    "invoice_no": ("invoiceno", "invoicenumber", "invoice"),
    "product": ("product",),
    "quantity_l": ("quantityltrs", "quantityltr", "quantityliters", "quantityliter", "quantity"),
    "lrt30_l": ("lrt30c", "lrt30", "lrt30degrees", "lrt30l"),
    "temp_orig": ("temporig", "temporigin", "temperatureorig", "temporiginal", "tempo"),
    "den_orig": ("denobsorigin", "denobsorig", "densityorigin", "densityorig", "denorig"),
    "loaded_date": ("loadeddate", "loadingdate"),
    "received_date": ("receiveddate", "received"),
    "temp_recv": ("tempreceive", "tempreceived", "temprecv", "tempreceivec", "temp", "temperature", "temprev"),
    "den_recv": ("denobsreceive", "denobsreceived", "denobsrecv", "densityreceive", "denrecv"),
    "remark": ("remark", "remarks"),
    "po": ("pono", "po", "purchaseorder"),
    "im4": ("im4no", "im4"),
    "date_s": ("date", "dates"),
    "loss_gain": ("lossagain", "lossgain", "loss", "again"),
}
_REQUIRED_HEADERS = (
    "serial_no", "truck", "refinery", "delivery_no", "invoice_no", "product",
    "quantity_l", "lrt30_l", "temp_orig", "den_orig", "loaded_date",
    "received_date", "temp_recv", "den_recv", "remark", "po", "im4", "date_s",
)
_REQUIRED_FIELDS = (
    "truck", "refinery", "delivery_no", "invoice_no", "product", "quantity_l",
    "lrt30_l", "den_orig", "loaded_date", "received_date", "date_s", "remark",
)
_NUMERIC_FIELDS = ("quantity_l", "lrt30_l", "temp_orig", "den_orig", "temp_recv", "den_recv", "loss_gain")
_DATE_FIELDS = ("loaded_date", "received_date", "date_s")


def _header_key(value: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(value or "").casefold())


def _cell_text(value: Any) -> str:
    return value.strip() if isinstance(value, str) else ("" if value is None else str(value).strip())


def norm_product(v: Any) -> str | None:
    """Return the canonical supported product label, or ``None`` if unknown."""
    if v is None:
        return None
    key = re.sub(r"[^a-z0-9]+", "", str(v).strip().casefold())
    return {"regular": "REGULAR", "regular91": "REGULAR91", "gasoil": "Gasoil"}.get(key)


def to_number(v: Any) -> float | None:
    """Convert a number or a text number with whitespace/tabs/thousands commas."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        try:
            return float(v)
        except (ValueError, OverflowError):
            return None
    text = str(v).strip().replace("\t", "").replace(" ", "")
    if not text:
        return None
    # Workbook numbers use commas as thousands separators, not decimal marks.
    text = text.replace(",", "")
    try:
        return float(text)
    except (ValueError, OverflowError):
        return None


def to_date(v: Any) -> date | None:
    """Parse a date object, Excel serial, ISO date, or known day-first format."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        try:
            from openpyxl.utils.datetime import from_excel
            parsed = from_excel(v)
            if isinstance(parsed, datetime):
                return parsed.date()
            return parsed if isinstance(parsed, date) else None
        except (ImportError, TypeError, ValueError, OverflowError):
            return None
    text = str(v).strip()
    if not text:
        return None
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


def parse_sheet_name(name: str) -> dict:
    """Identify daily tabs named like ``TNLD 21.12.2026 station``."""
    trimmed = str(name or "").strip()
    match = re.match(r"^TNLD\s+", trimmed, flags=re.IGNORECASE)
    day = re.search(r"(?<!\d)(\d{2})[.](\d{2})[.](\d{4})(?!\d)", trimmed)
    sheet_date = None
    if day:
        try:
            sheet_date = date(int(day.group(3)), int(day.group(2)), int(day.group(1)))
        except ValueError:
            sheet_date = None
    is_daily = bool(match and sheet_date and not trimmed.upper().startswith("SUMMERY"))
    station = ""
    if is_daily and day:
        station = (trimmed[day.end():]).strip(" _-\t")
    return {"is_daily": is_daily, "station": station, "sheet_date": sheet_date}


def _map_headers(header_row: Sequence[Any]) -> dict[str, int]:
    aliases = {alias: field for field, names in _HEADER_ALIASES.items() for alias in names}
    mapped: dict[str, int] = {}
    den_obs_seen = 0
    for index, value in enumerate(header_row):
        key = _header_key(value)
        if not key:
            continue
        if key == "denobs":
            den_obs_seen += 1
            field = "den_orig" if den_obs_seen == 1 else "den_recv" if den_obs_seen == 2 else None
        else:
            field = aliases.get(key)
        if field and field not in mapped:
            mapped[field] = index
    missing = [field for field in _REQUIRED_HEADERS if field not in mapped]
    if missing:
        raise StructureError("Missing required daily-sheet headers: " + ", ".join(missing))
    return mapped


def _format_number(value: float | None) -> str:
    return "" if value is None else format(float(value), ".6f")


def fingerprint(row: Mapping[str, Any]) -> str:
    """Compute the contract-defined stable SHA-256 source fingerprint."""
    canonical = [
        str(row.get("source_sheet") or "").strip(),
        str(row.get("source_row") or ""),
        str(row.get("truck") or ""),
        str(row.get("invoice_no") or ""),
        str(row.get("delivery_no") or ""),
        str(row.get("product") or "").upper(),
        _format_number(to_number(row.get("quantity_l"))),
        _format_number(to_number(row.get("lrt30_l"))),
        str(row.get("loaded_date") or ""),
        str(row.get("received_date") or ""),
        str(row.get("date_s") or ""),
    ]
    return hashlib.sha256("|".join(canonical).encode("utf-8")).hexdigest()


def _flag(code: str, field: str, value: Any, message: str) -> dict:
    return {"code": code, "field": field, "value": value, "message": message}


def validate_row(
    row: Mapping[str, Any],
    *,
    period: str | None = None,
    duplicate_serial: bool = False,
    duplicate_invoice: bool = False,
    duplicate_delivery: bool = False,
    summary_existing_invoices: set[str] | None = None,
    density_peers: Iterable[float] | None = None,
) -> list[dict]:
    """Return blocking row flags and the explicitly non-blocking text-number warning."""
    flags: list[dict] = []
    raw = row.get("raw") if isinstance(row.get("raw"), Mapping) else {}
    missing = []
    for field in _REQUIRED_FIELDS:
        value = row.get(field)
        if value is None or (isinstance(value, str) and not value.strip()):
            missing.append(field)
    if missing:
        flags.append(_flag("MISSING_REQUIRED", ",".join(missing), None, "Required value is blank or unavailable; confirm the source row."))

    product = row.get("product")
    if product is None or norm_product(product) is None:
        flags.append(_flag("INVALID_PRODUCT", "product", raw.get("product", product), "Product must be Gasoil, REGULAR, or REGULAR91."))

    invalid_dates = []
    for field in _DATE_FIELDS:
        source = raw.get(field, row.get(field))
        if source not in (None, "") and to_date(source) is None:
            invalid_dates.append(field)
    received = to_date(row.get("received_date"))
    date_s = to_date(row.get("date_s"))
    if received and date_s and (received.year, received.month) != (date_s.year, date_s.month):
        invalid_dates.append("date_s")
    if period and date_s and date_s.strftime("%Y-%m") != period:
        invalid_dates.append("date_s")
    if invalid_dates:
        fields = sorted(set(invalid_dates))
        flags.append(_flag("INVALID_DATE", ",".join(fields), {f: row.get(f) for f in fields}, "Date is invalid or date_s is outside the received-date period."))

    quantity = to_number(row.get("quantity_l"))
    lrt30 = to_number(row.get("lrt30_l"))
    mismatch = False
    if quantity is not None or lrt30 is not None:
        if quantity is None or lrt30 is None:
            mismatch = True
        elif quantity == 0:
            mismatch = lrt30 != 0
        else:
            mismatch = abs(lrt30 - quantity) / abs(quantity) > 0.03
    if mismatch:
        quantity_text = "blank" if quantity is None else f"{quantity:g}"
        lrt30_text = "blank" if lrt30 is None else f"{lrt30:g}"
        flags.append(_flag("LRT30_QTY_MISMATCH", "lrt30_l", lrt30, f"Lrt30 quantity {lrt30_text} differs from quantity {quantity_text} by more than 3%."))

    invoice = _cell_text(row.get("invoice_no")).strip()
    if invoice and not re.fullmatch(r"[0-9]{10}", invoice):
        flags.append(_flag("INVOICE_LENGTH", "invoice_no", invoice, "Invoice number must contain exactly 10 digits."))
    if duplicate_serial:
        flags.append(_flag("DUPLICATE_SERIAL", "serial_no", row.get("serial_no"), "Serial number is repeated in this daily sheet."))
    invoice_key = invoice.casefold()
    existing = {str(value).strip().casefold() for value in (summary_existing_invoices or set())}
    if duplicate_invoice or (invoice_key and invoice_key in existing):
        flags.append(_flag("DUPLICATE_INVOICE", "invoice_no", invoice, "Invoice number is repeated in new rows or already exists in the summary."))
    if duplicate_delivery:
        flags.append(_flag("DUPLICATE_DELIVERY", "delivery_no", row.get("delivery_no"), "Delivery number is repeated in the new rows."))

    density = to_number(row.get("den_orig"))
    peers = [n for n in (to_number(v) for v in (density_peers or ())) if n is not None]
    outlier = density is not None and not 0.70 <= density <= 0.90
    if density is not None and peers:
        median = statistics.median(peers)
        outlier = outlier or abs(density - median) > 0.005
    if outlier:
        flags.append(_flag("DENSITY_OUTLIER", "den_orig", density, "Origin density is outside 0.70..0.90 or differs from same-sheet peers by more than 0.005."))

    for field in _NUMERIC_FIELDS:
        source = raw.get(field)
        if isinstance(source, str) and to_number(source) is not None:
            # This warns when text is converted to a number; the source value remains in raw.
            flags.append(_flag("TEXT_NUMBER_NORMALISED", field, source, "Text-formatted number was normalised for numeric processing."))
    return flags


def parse_daily_sheet(name: str, grid: list[list]) -> list[dict]:
    """Parse a daily worksheet grid with Excel row 5 headers and row 6 onward data."""
    if len(grid) < 5:
        raise StructureError("Daily sheet has fewer than five rows; row 5 headers are required.")
    columns = _map_headers(grid[4])
    rows: list[dict] = []
    data_started = False
    carry = {"refinery": None, "po": None, "im4": None, "date_s": None}
    for offset, source_cells in enumerate(grid[5:], start=6):
        cells = list(source_cells or [])
        if not any(value not in (None, "") and not (isinstance(value, str) and not value.strip()) for value in cells):
            if data_started:
                break
            continue
        first = _cell_text(cells[0] if cells else "").upper()
        if first.startswith("TOTAL") or first.startswith("SUMMY"):
            break
        data_started = True
        raw: dict[str, Any] = {}
        for field, col in columns.items():
            raw[field] = cells[col] if col < len(cells) else None
        values: dict[str, Any] = {}
        for field in ("truck", "refinery", "delivery_no", "invoice_no", "remark", "po", "im4", "serial_no", "loss_gain"):
            val = raw.get(field)
            values[field] = _cell_text(val) if val is not None else None
            if values[field] == "":
                values[field] = None
        values["product"] = norm_product(raw.get("product"))
        for field in _NUMERIC_FIELDS:
            values[field] = to_number(raw.get(field))
        for field in _DATE_FIELDS:
            parsed = to_date(raw.get(field))
            if field == "date_s" and parsed is not None and parsed.year < 2000:
                # A typo such as "10.2026" is read by openpyxl as an Excel
                # serial (1900-01-10); treat it as missing and fall back below.
                parsed = None
            values[field] = parsed.isoformat() if parsed else None
        if not values.get("date_s"):
            fallback = to_date(values.get("received_date"))
            if fallback is None:
                fallback = parse_sheet_name(name).get("sheet_date")
            if fallback is not None:
                values["date_s"] = fallback.isoformat()
        for field in ("refinery", "po", "im4", "date_s"):
            if values.get(field) not in (None, ""):
                carry[field] = values[field]
            elif carry[field] is not None:
                values[field] = carry[field]
        row = {
            **values,
            "source_sheet": name,
            "source_row": offset,
            "raw": raw,
        }
        row["source_fingerprint"] = fingerprint(row)
        rows.append(row)

    serial_counts = Counter(_cell_text(row.get("serial_no")).casefold() for row in rows if row.get("serial_no"))
    invoice_counts = Counter(_cell_text(row.get("invoice_no")).casefold() for row in rows if row.get("invoice_no"))
    delivery_counts = Counter(_cell_text(row.get("delivery_no")).casefold() for row in rows if row.get("delivery_no"))
    densities = [to_number(row.get("den_orig")) for row in rows]
    for index, row in enumerate(rows):
        peers = [value for pos, value in enumerate(densities) if pos != index and value is not None]
        row["flags"] = validate_row(
            row,
            duplicate_serial=bool(row.get("serial_no") and serial_counts[_cell_text(row["serial_no"]).casefold()] > 1),
            duplicate_invoice=bool(row.get("invoice_no") and invoice_counts[_cell_text(row["invoice_no"]).casefold()] > 1),
            duplicate_delivery=bool(row.get("delivery_no") and delivery_counts[_cell_text(row["delivery_no"]).casefold()] > 1),
            density_peers=peers,
        )
    return rows


def read_delivery_rows(
    delivery_path: str,
    period: str,
    summary_existing_invoices: set[str] | None = None,
) -> dict:
    """Read and period-filter TNLD daily sheets from an .xlsx workbook."""
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise RuntimeError("openpyxl is required to read the Delivery workbook.") from exc

    wb = load_workbook(delivery_path, data_only=True, read_only=True)
    all_rows: list[dict] = []
    sheets: list[dict] = []
    errors: list[str] = []
    try:
        for ws in wb.worksheets:
            parsed_name = parse_sheet_name(ws.title)
            if not parsed_name["is_daily"] or "SUMMERY" in ws.title.upper():
                continue
            grid = [list(row) for row in ws.iter_rows(values_only=True)]
            try:
                parsed = parse_daily_sheet(ws.title, grid)
            except StructureError as exc:
                errors.append(f"{ws.title}: {exc}")
                continue
            kept: list[dict] = []
            for row in parsed:
                received = to_date(row.get("date_s")) or to_date(row.get("received_date"))
                if received is None:
                    errors.append(f"{ws.title} row {row['source_row']}: received/date_s is missing or invalid; row retained for review.")
                    kept.append(row)
                elif received.strftime("%Y-%m") != period:
                    errors.append(f"{ws.title} row {row['source_row']}: date_s {received.isoformat()} is outside requested period {period}; row not returned.")
                    continue
                else:
                    row["flags"] = validate_row(
                        row,
                        period=period,
                        summary_existing_invoices=summary_existing_invoices,
                        duplicate_serial=any(f["code"] == "DUPLICATE_SERIAL" for f in row.get("flags", [])),
                        duplicate_invoice=any(f["code"] == "DUPLICATE_INVOICE" for f in row.get("flags", [])),
                        duplicate_delivery=any(f["code"] == "DUPLICATE_DELIVERY" for f in row.get("flags", [])),
                        density_peers=[other.get("den_orig") for other in parsed if other is not row],
                    )
                    kept.append(row)
            all_rows.extend(kept)
            sheets.append({"name": ws.title, "date": parsed_name["sheet_date"], "rows": len(kept)})
    finally:
        wb.close()

    # Detect duplicates across the newly selected period, not only within one sheet.
    invoice_counts = Counter(_cell_text(row.get("invoice_no")).casefold() for row in all_rows if row.get("invoice_no"))
    delivery_counts = Counter(_cell_text(row.get("delivery_no")).casefold() for row in all_rows if row.get("delivery_no"))
    existing = {str(value).strip().casefold() for value in (summary_existing_invoices or set())}
    for row in all_rows:
        if row.get("invoice_no") and (invoice_counts[_cell_text(row["invoice_no"]).casefold()] > 1 or _cell_text(row["invoice_no"]).casefold() in existing):
            if not any(flag["code"] == "DUPLICATE_INVOICE" for flag in row["flags"]):
                row["flags"].append(_flag("DUPLICATE_INVOICE", "invoice_no", row["invoice_no"], "Invoice number is repeated in new rows or already exists in the summary."))
        if row.get("delivery_no") and delivery_counts[_cell_text(row["delivery_no"]).casefold()] > 1:
            if not any(flag["code"] == "DUPLICATE_DELIVERY" for flag in row["flags"]):
                row["flags"].append(_flag("DUPLICATE_DELIVERY", "delivery_no", row["delivery_no"], "Delivery number is repeated in the new rows."))
    return {"rows": all_rows, "sheets": sheets, "errors": errors}
