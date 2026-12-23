#!/usr/bin/env python3
"""TNLD daily Excel automation worker CLI (docs/INTERFACES.md section 9).

Commands: status, precheck, run, verify, export, seed-baseline, new-month,
close-month.
Every command prints ONE JSON object to stdout and supports ``--json``.
``ok=false`` exits with code 1 (the JSON is still printed).

Safety rules implemented here (docs/PLAN.md 7.2/7.3):
- Period routing is ``--period`` (or config ``active_period`` / current month
  in the configured timezone); ledger rows are keyed by the row's date_s.
- Blocking validation flags stop the batch before any backup/write/ledger
  change. ``run --accept-flags`` is the explicit Owner-confirmed override:
  values are never corrected or guessed; accepted rows are stored as
  ``flagged`` with the flags kept in flags_json. ``--hold-sheet NAME``
  (repeatable) keeps the named sheets unwritten even under --accept-flags, so
  those rows stay new/flagged for the Owner instead of being appended.
- Backups of Delivery, Transit and every sync copy are made before writing.
- Any writer or verification failure restores every touched file from those
  backups; rows are recorded as ``failed`` only if the ledger was reached.
- The ledger keeps only rows that were actually written (plus failed rows
  when rollback could not complete), so ``known_fingerprints`` never hides a
  row that is missing from the workbooks.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
from datetime import date, datetime
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from worker.tnld_lib import excel, rollover, transit, verify  # noqa: E402
from worker.tnld_lib.store import Store  # noqa: E402

# daily.py / delivery.py are imported lazily inside the functions that read or
# write daily sheets, so status/verify/export/new-month/close-month work even
# when those modules are not present yet.


def _daily_module():
    from worker.tnld_lib import daily
    return daily


def _delivery_module():
    from worker.tnld_lib import delivery
    return delivery

PERIOD_RE = re.compile(r"^\d{4}-(0[1-9]|1[0-2])$")
NON_BLOCKING_FLAGS = {"TEXT_NUMBER_NORMALISED"}
WRITTEN_STATUSES = ("verified", "flagged", "written")


class WorkerError(RuntimeError):
    """Configuration or invocation problem reported as ok=false JSON."""


# --------------------------------------------------------------------------
# config / small helpers
# --------------------------------------------------------------------------
def _config_path(args) -> Path:
    explicit = getattr(args, "config", None)
    if explicit:
        return Path(explicit).expanduser()
    env = os.environ.get("TNLD_CONFIG")
    if env:
        return Path(env).expanduser()
    return ROOT / "config.json"


def _load_config(path: Path) -> dict:
    if not path.is_file():
        raise WorkerError(f"Config file not found: {path}")
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        raise WorkerError(f"Cannot read config {path}: {exc}") from exc
    if not isinstance(data, dict):
        raise WorkerError(f"Config {path} must be a JSON object")
    return data


def _tz(config: dict):
    name = str(config.get("timezone") or "Asia/Vientiane")
    try:
        return ZoneInfo(name)
    except Exception:
        return ZoneInfo("Asia/Vientiane")


def _now(config: dict) -> datetime:
    return datetime.now(_tz(config))


def _data_dir(config: dict) -> Path:
    value = config.get("data_dir")
    return Path(str(value)).expanduser() if value else ROOT / "data"


def _ledger_path(config: dict) -> Path:
    if config.get("ledger_db"):
        return Path(str(config["ledger_db"])).expanduser()
    return _data_dir(config) / "tnld_register.db"


def _open_store(config: dict) -> Store:
    store = Store(str(_ledger_path(config)))
    store.init_schema()
    return store


def _resolve_period(config: dict, explicit: str | None) -> str:
    periods = config.get("periods")
    if not isinstance(periods, dict) or not periods:
        raise WorkerError("Config has no 'periods' entries")
    if explicit:
        period = str(explicit).strip()
    else:
        active = str(config.get("active_period") or "auto").strip()
        period = _now(config).strftime("%Y-%m") if active.lower() == "auto" else active
    if not PERIOD_RE.match(period):
        raise WorkerError(f"Invalid period {period!r}; expected YYYY-MM")
    if period not in periods:
        raise WorkerError(
            f"Period {period} is not configured in config.json; refusing to route to another month"
        )
    return period


def _entry(config: dict, period: str) -> dict:
    entry = (config.get("periods") or {}).get(period)
    if not isinstance(entry, dict):
        raise WorkerError(f"Period {period} is not configured")
    if not entry.get("delivery") or not entry.get("transit"):
        raise WorkerError(f"Period {period} must define both 'delivery' and 'transit' paths")
    return entry


def _sync_targets(entry: dict) -> list[str]:
    value = entry.get("sync_copies") or []
    if isinstance(value, str):
        value = [value]
    if not isinstance(value, (list, tuple)):
        raise WorkerError("period.sync_copies must be a path string or a list of paths")
    return [str(item) for item in value if str(item).strip()]


def _log_event(config: dict | None, record: dict) -> None:
    if not isinstance(config, dict):
        return
    log_dir = config.get("log_dir")
    if not log_dir:
        return
    try:
        directory = Path(str(log_dir)).expanduser()
        directory.mkdir(parents=True, exist_ok=True)
        payload = {"at": _now(config).isoformat(timespec="seconds"), **record}
        with (directory / "tnld_auto.log").open("a", encoding="utf-8") as fh:
            fh.write(json.dumps(payload, ensure_ascii=False, default=str) + "\n")
    except Exception:
        # Logging must never change the command outcome.
        pass


def _emit(payload: dict) -> None:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False, default=str) + "\n")
    sys.stdout.flush()


# --------------------------------------------------------------------------
# workbook inspection helpers (read-only)
# --------------------------------------------------------------------------
def _lock_messages(paths: list[str]) -> list[str]:
    """Return human-readable reasons why a configured workbook is locked."""
    messages: list[str] = []
    for raw in paths:
        if not raw:
            continue
        path = str(raw)
        if not os.path.isfile(path):
            continue
        wb = None
        try:
            wb = excel.probe_running_excel_workbook(path)
        except Exception:
            wb = None
        if wb is not None:
            try:
                saved = bool(wb.Saved)
            except Exception as exc:
                messages.append(f"{path}: cannot confirm saved state in Excel ({exc}); save and close it")
                continue
            try:
                read_only = bool(wb.ReadOnly)
            except Exception:
                read_only = False
            if not saved:
                messages.append(f"{path}: workbook is open in Excel with unsaved edits; save and close it first")
            elif read_only:
                messages.append(f"{path}: workbook is open in Excel as read-only; close it first")
            continue
        lock_file = Path(path).with_name("~$" + Path(path).name)
        try:
            if lock_file.exists():
                messages.append(f"{path}: Excel lock file exists; save and close the workbook first")
        except OSError:
            pass
    return messages


def _summary_sheet_name(names: list[str], config: dict) -> str | None:
    prefix = str(config.get("summary_sheet_prefix") or "SUMMERY").strip().upper()
    pttlao = str(config.get("pttlao_sheet_prefix") or "SUMMERY PTTLAO").strip().upper()
    matches: list[str] = []
    for name in names:
        text = str(name).strip()
        upper = text.upper()
        if not upper.startswith(prefix):
            continue
        if prefix == "SUMMERY" and upper.startswith(pttlao):
            continue
        matches.append(text)
    if len(matches) == 1:
        return matches[0]
    return matches[0] if matches else None


def _summary_existing_invoices(delivery_path: str, config: dict) -> set[str]:
    """Invoice numbers already present in the period's Delivery summary sheet."""
    try:
        from openpyxl import load_workbook
    except ImportError:
        return set()
    try:
        wb = load_workbook(delivery_path, data_only=True, read_only=True)
    except Exception:
        return set()
    try:
        sheet_name = _summary_sheet_name(list(wb.sheetnames), config)
        if not sheet_name:
            return set()
        ws = wb[sheet_name]
        invoices: set[str] = set()
        for row in ws.iter_rows(min_row=6, min_col=6, max_col=6, values_only=True):
            value = row[0] if row else None
            if value is None:
                continue
            if isinstance(value, float) and value.is_integer():
                value = int(value)
            text = str(value).strip()
            if text:
                invoices.add(text)
        return invoices
    except Exception:
        return set()
    finally:
        try:
            wb.close()
        except Exception:
            pass


def _summary_last_date(delivery_path: str, config: dict):
    """Return the latest date written in the period's summary sheet (col S).

    Used only by ``seed-baseline``: daily rows on or before this date already
    exist in the workbooks and must not be appended again on first deployment.
    """
    from openpyxl import load_workbook

    wb = load_workbook(delivery_path, data_only=True, read_only=False)
    try:
        sheet_name = _summary_sheet_name(list(wb.sheetnames), config)
        if not sheet_name:
            return None
        ws = wb[sheet_name]
        to_date = _daily_module().to_date
        last_date = None
        blanks = 0
        row_index = 6
        max_row = int(ws.max_row or 0)
        while row_index <= max_row:
            serial = ws.cell(row_index, 1).value
            refinery = ws.cell(row_index, 4).value
            invoice = ws.cell(row_index, 6).value
            date_value = ws.cell(row_index, 19).value
            if all(v in (None, "") for v in (serial, refinery, invoice, date_value)):
                blanks += 1
                if blanks >= 80:
                    break
            else:
                blanks = 0
                parsed = to_date(date_value)
                if parsed is not None and (last_date is None or parsed > last_date):
                    last_date = parsed
            row_index += 1
        return last_date
    finally:
        wb.close()


def _enrich_flags(row: dict) -> list[dict]:
    enriched: list[dict] = []
    for flag in row.get("flags") or []:
        item = {
            "source_sheet": row.get("source_sheet"),
            "source_row": row.get("source_row"),
            "code": flag.get("code"),
            "field": flag.get("field"),
            "value": flag.get("value"),
            "message": flag.get("message"),
        }
        enriched.append(item)
    return enriched


def _gather(config: dict, period: str) -> dict:
    """Read the period's daily sheets and compare with the ledger (read-only)."""
    entry = _entry(config, period)
    delivery_path = str(Path(str(entry["delivery"])).expanduser())
    transit_path = str(Path(str(entry["transit"])).expanduser())
    sync_targets = _sync_targets(entry)
    info: dict[str, Any] = {
        "entry": entry,
        "delivery_path": delivery_path,
        "transit_path": transit_path,
        "sync_targets": sync_targets,
        "rows": [],
        "new_rows": [],
        "rows_known": 0,
        "flags": [],
        "blocking_flags": [],
        "errors": [],
        "notes": [],
        "locked": [],
    }
    missing: list[str] = []
    if not os.path.isfile(delivery_path):
        missing.append(f"Delivery workbook not found: {delivery_path}")
    if not os.path.isfile(transit_path):
        missing.append(f"Transit workbook not found: {transit_path}")
    if missing:
        info["errors"].extend(missing)
        return info
    info["locked"] = _lock_messages([delivery_path, transit_path, *sync_targets])
    existing_invoices = _summary_existing_invoices(delivery_path, config)
    try:
        parsed = _daily_module().read_delivery_rows(
            delivery_path, period, summary_existing_invoices=existing_invoices
        )
    except Exception as exc:
        info["errors"].append(f"Cannot read daily sheets: {type(exc).__name__}: {exc}")
        return info
    rows = list(parsed.get("rows") or [])
    for message in parsed.get("errors") or []:
        text = str(message)
        if "outside requested period" in text or "row retained for review" in text:
            info["notes"].append(text)
        else:
            info["errors"].append(text)
    info["rows"] = rows

    store = _open_store(config)
    try:
        known = store.known_fingerprints(period)
    finally:
        store.close()
    new_rows = [row for row in rows if row.get("source_fingerprint") not in known]
    info["new_rows"] = new_rows
    info["rows_known"] = len(rows) - len(new_rows)

    all_flags: list[dict] = []
    blocking: list[dict] = []
    for row in new_rows:
        flags = _enrich_flags(row)
        all_flags.extend(flags)
        blocking.extend(f for f in flags if f.get("code") not in NON_BLOCKING_FLAGS)
    info["flags"] = all_flags
    info["blocking_flags"] = blocking
    return info


def _precheck_payload(ok: bool, status: str, period: str, info: dict, rows_new: int, message: str) -> dict:
    return {
        "ok": ok,
        "command": "precheck",
        "status": status,
        "period": period,
        "rows_new": rows_new,
        "rows_known": info["rows_known"],
        "flags": info["flags"],
        "blocking_flags": len(info["blocking_flags"]),
        "message": message,
    }


# --------------------------------------------------------------------------
# commands
# --------------------------------------------------------------------------
def cmd_status(args, config: dict, cfg_path: Path) -> dict:
    period = _resolve_period(config, getattr(args, "period", None))
    entry = _entry(config, period)
    delivery_path = str(Path(str(entry["delivery"])).expanduser())
    transit_path = str(Path(str(entry["transit"])).expanduser())
    store = _open_store(config)
    try:
        rows = store.get_rows(period=period)
    finally:
        store.close()
    pending = [row for row in rows if row.get("status") == "pending"]
    return {
        "ok": True,
        "command": "status",
        "period": period,
        "delivery_exists": os.path.isfile(delivery_path),
        "transit_exists": os.path.isfile(transit_path),
        "rows_total": len(rows),
        "rows_pending": len(pending),
    }


def cmd_precheck(args, config: dict, cfg_path: Path) -> dict:
    period = _resolve_period(config, getattr(args, "period", None))
    info = _gather(config, period)
    rows_new = len(info["new_rows"])
    if info["errors"]:
        message = "; ".join(str(e) for e in info["errors"][:5])
        return _precheck_payload(False, "error", period, info, rows_new, message)
    if info["locked"]:
        return _precheck_payload(False, "locked", period, info, rows_new, "; ".join(info["locked"]))
    if rows_new == 0:
        return _precheck_payload(
            True, "no_new", period, info, 0, f"No new rows for {period} ({len(info['rows'])} already processed)"
        )
    if info["blocking_flags"]:
        by_code: dict[str, int] = {}
        for flag in info["blocking_flags"]:
            by_code[str(flag["code"])] = by_code.get(str(flag["code"]), 0) + 1
        summary = ", ".join(f"{code} x{count}" for code, count in sorted(by_code.items()))
        return _precheck_payload(
            False,
            "flag",
            period,
            info,
            rows_new,
            f"{len(info['blocking_flags'])} blocking flag(s) in {rows_new} new row(s): {summary}. "
            "Fix the daily sheet and save, or after Owner confirmation run 'run --json --accept-flags'.",
        )
    return _precheck_payload(True, "ok", period, info, rows_new, f"{rows_new} new row(s) ready for {period}")


def _run_failure_result(status: str, batch_id: str, info: dict, flags: list[dict], backup_paths: list[str], message: str, errors: list[str]) -> dict:
    return {
        "ok": False,
        "command": "run",
        "status": status,
        "batch_id": batch_id,
        "rows_in": len(info["rows"]),
        "rows_added": 0,
        "flags": flags,
        "backup_paths": backup_paths,
        "verify_ok": False,
        "message": message,
        "errors": errors,
    }


def _failure_status(text: str) -> str:
    lower = str(text).lower()
    if "workbooklocked" in lower or "unsaved" in lower or "read-only" in lower or "locked" in lower or "lock file" in lower:
        return "locked"
    return "error"


def _restore(backup_dst: str | None, target: str) -> str | None:
    """Copy backup back over target; return error text or None."""
    if not backup_dst or not os.path.isfile(backup_dst):
        return f"no backup available for {target}"
    try:
        shutil.copy2(backup_dst, target)
        if excel.sha256_file(target) != excel.sha256_file(backup_dst):
            return f"restored file hash mismatch: {target}"
        return None
    except Exception as exc:
        return f"restore failed for {target}: {type(exc).__name__}: {exc}"


def _rollback(actions: list[tuple[str | None, str | None, str]]) -> list[str]:
    """Undo writes using a list of (backup_dst, target_path, label).

    ``target_path is None`` means the file did not exist before the run and
    must be removed again.
    """
    problems: list[str] = []
    for backup_dst, target, label in actions:
        if backup_dst is None and target is not None:
            try:
                if os.path.isfile(target):
                    os.remove(target)
            except Exception as exc:
                problems.append(f"rollback {label}: {type(exc).__name__}: {exc}")
            continue
        if target is None:
            continue
        error = _restore(backup_dst, target)
        if error:
            problems.append(f"rollback {label}: {error}")
    return problems


def cmd_run(args, config: dict, cfg_path: Path) -> dict:
    period = _resolve_period(config, getattr(args, "period", None))
    accept_flags = bool(getattr(args, "accept_flags", False))
    trigger = str(getattr(args, "trigger", None) or "cli")
    store = _open_store(config)
    batch_id = store.begin_batch(trigger, period)
    backup_paths: list[str] = []
    try:
        try:
            info = _gather(config, period)
        except Exception as exc:
            message = f"Precheck failed: {type(exc).__name__}: {exc}"
            store.finish_batch(batch_id, "failed", 0, 0, [], False, message)
            return _run_failure_result("error", batch_id, {"rows": []}, [], [], message, [message])

        rows = info["rows"]
        all_new_rows = info["new_rows"]
        flags = info["flags"]
        hold_sheets = {
            str(s).strip().casefold()
            for s in (getattr(args, "hold_sheet", None) or [])
            if str(s).strip()
        }
        held_rows = [
            r for r in all_new_rows if str(r.get("source_sheet") or "").strip().casefold() in hold_sheets
        ]
        held_keys = {(str(r.get("source_sheet")), int(r.get("source_row") or 0)) for r in held_rows}
        held_info = [
            {
                "source_sheet": r.get("source_sheet"),
                "source_row": r.get("source_row"),
                "fingerprint": r.get("source_fingerprint"),
                "codes": sorted({str(f.get("code")) for f in (r.get("flags") or [])}),
            }
            for r in held_rows
        ]
        new_rows = [r for r in all_new_rows if r not in held_rows]
        write_blocking = [
            f
            for f in info["blocking_flags"]
            if (str(f.get("source_sheet")), int(f.get("source_row") or 0)) not in held_keys
        ]

        def finish_failed(status: str, message: str, errors: list[str], rows_added: int = 0) -> dict:
            try:
                store.finish_batch(batch_id, "failed", len(rows), rows_added, backup_paths, False, message)
            except Exception:
                pass
            return _run_failure_result(status, batch_id, info, flags, backup_paths, message, errors)

        if info["errors"]:
            message = "; ".join(str(e) for e in info["errors"][:5])
            return finish_failed("error", message, list(info["errors"]))
        if info["locked"]:
            message = "; ".join(info["locked"])
            try:
                store.finish_batch(batch_id, "locked", len(rows), 0, [], False, message)
            except Exception:
                pass
            return _run_failure_result("locked", batch_id, info, flags, [], message, list(info["locked"]))
        if not new_rows:
            if held_rows:
                message = (
                    f"0 rows written; {len(held_rows)} row(s) from held sheet(s) left for Owner review for {period}"
                )
                try:
                    store.finish_batch(batch_id, "completed", len(rows), 0, [], False, message)
                except Exception:
                    pass
                return {
                    "ok": True,
                    "command": "run",
                    "status": "ok",
                    "batch_id": batch_id,
                    "rows_in": len(rows),
                    "rows_added": 0,
                    "rows_held": len(held_rows),
                    "held_rows": held_info,
                    "flags": flags,
                    "backup_paths": [],
                    "verify_ok": False,
                    "message": message,
                }
            message = f"0 new rows for {period}; nothing to do"
            try:
                store.finish_batch(batch_id, "no_new", len(rows), 0, [], False, message)
            except Exception:
                pass
            return {
                "ok": True,
                "command": "run",
                "status": "no_new",
                "batch_id": batch_id,
                "rows_in": len(rows),
                "rows_added": 0,
                "rows_held": 0,
                "flags": [],
                "backup_paths": [],
                "verify_ok": False,
                "message": message,
            }
        if write_blocking and not accept_flags:
            message = (
                f"Blocked by {len(write_blocking)} blocking flag(s); no workbook was changed. "
                "Fix the daily sheet, or after Owner confirmation run 'run --json --accept-flags'."
            )
            if held_rows:
                message += f" ({len(held_rows)} row(s) from held sheet(s) excluded from this run.)"
            try:
                store.finish_batch(batch_id, "flagged", len(rows), 0, [], False, message)
            except Exception:
                pass
            result = _run_failure_result("flag", batch_id, info, flags, [], message, [])
            result["ok"] = False
            result["rows_held"] = len(held_rows)
            result["held_rows"] = held_info
            return result

        delivery_path = info["delivery_path"]
        transit_path = info["transit_path"]
        sync_targets = info["sync_targets"]
        entry = info["entry"]
        supply_map = config.get("supply_map") or {}

        # ---- 1. backups before any write ---------------------------------
        base_backup = Path(str(config.get("backup_dir") or (ROOT / "backups"))).expanduser()
        run_dir = base_backup / batch_id
        delivery_backup: dict | None = None
        transit_backup: dict | None = None
        sync_prior: list[dict | None] = []
        try:
            delivery_backup = excel.backup_file(delivery_path, str(run_dir / "delivery"))
            transit_backup = excel.backup_file(transit_path, str(run_dir / "transit"))
            for index, target in enumerate(sync_targets):
                if os.path.isfile(target):
                    sync_prior.append(excel.backup_file(target, str(run_dir / f"sync-{index}")))
                else:
                    sync_prior.append(None)
        except Exception as exc:
            message = f"Backup failed; nothing was written: {type(exc).__name__}: {exc}"
            return finish_failed("error", message, [message])
        backup_paths = [delivery_backup["dst"], transit_backup["dst"]]
        backup_paths.extend(item["dst"] for item in sync_prior if item)
        pre_hashes = {
            delivery_path: excel.sha256_file(delivery_path),
            transit_path: excel.sha256_file(transit_path),
        }

        # ---- 2. Delivery summary append ----------------------------------
        try:
            delivery_result = _delivery_module().append_summary_rows(
                delivery_path, period, new_rows, config, backup_path=delivery_backup["dst"]
            )
        except Exception as exc:
            delivery_result = {"ok": False, "errors": [f"{type(exc).__name__}: {exc}"], "row_map": []}

        def undo_actions(include_sync: bool) -> list[tuple[str | None, str | None, str]]:
            actions: list[tuple[str | None, str | None, str]] = [
                (delivery_backup["dst"], delivery_path, "delivery"),
                (transit_backup["dst"], transit_path, "transit"),
            ]
            if include_sync:
                for index, target in enumerate(sync_targets):
                    prior = sync_prior[index] if index < len(sync_prior) else None
                    if prior:
                        actions.append((prior["dst"], target, f"sync copy {index}"))
                    else:
                        actions.append((None, target, f"sync copy {index}"))
            return actions

        if not delivery_result.get("ok"):
            errors = [str(e) for e in (delivery_result.get("errors") or ["Delivery append failed"])]
            text = " ".join(errors)
            status = _failure_status(text)
            rollback_problems = _rollback(undo_actions(False))
            message = "Delivery write failed: " + "; ".join(errors)
            if rollback_problems:
                message += " | ROLLBACK PROBLEMS: " + "; ".join(rollback_problems)
            return finish_failed(status, message, errors + rollback_problems)

        # ---- 3. Operation + Transit append -------------------------------
        transit_run_backup_dir = str(run_dir / "transit")
        try:
            transit_result = transit.append_operation_and_transit(
                transit_path, period, new_rows, config, transit_run_backup_dir
            )
        except Exception as exc:
            transit_result = {"ok": False, "errors": [f"{type(exc).__name__}: {exc}"], "row_map": []}
        writer_backup = (transit_result.get("backup") or {}).get("dst") if isinstance(transit_result, dict) else None
        if writer_backup and writer_backup not in backup_paths:
            backup_paths.append(writer_backup)

        if not transit_result.get("ok"):
            errors = [str(e) for e in (transit_result.get("errors") or ["Transit append failed"])]
            text = " ".join(errors)
            status = _failure_status(text)
            rollback_problems = _rollback(undo_actions(False))
            message = "Transit write failed: " + "; ".join(errors)
            if rollback_problems:
                message += " | ROLLBACK PROBLEMS: " + "; ".join(rollback_problems)
            return finish_failed(status, message, errors + rollback_problems)

        # ---- 4. combine row maps -----------------------------------------
        summary_rows = {
            item.get("fingerprint"): item.get("summary_row")
            for item in (delivery_result.get("row_map") or [])
            if isinstance(item, dict)
        }
        transit_rows = {
            item.get("fingerprint"): item
            for item in (transit_result.get("row_map") or [])
            if isinstance(item, dict)
        }
        combined: list[dict] = []
        map_errors: list[str] = []
        for row in new_rows:
            fingerprint = row.get("source_fingerprint")
            t_item = transit_rows.get(fingerprint) or {}
            summary_row = summary_rows.get(fingerprint)
            if summary_row is None or t_item.get("operation_row") is None or t_item.get("transit_row") is None:
                map_errors.append(f"Missing row-map entry for fingerprint {fingerprint}")
                continue
            try:
                expected_supply = transit.supply_canonical(row.get("refinery"), supply_map)
            except Exception as exc:
                map_errors.append(f"Unknown supply point for {row.get('refinery')!r}: {exc}")
                continue
            combined.append(
                {
                    "fingerprint": fingerprint,
                    "delivery_row": int(row["source_row"]),
                    "summary_row": int(summary_row),
                    "operation_row": int(t_item["operation_row"]),
                    "transit_row": int(t_item["transit_row"]),
                    "expected_date": row.get("date_s"),
                    "expected_supply": expected_supply,
                }
            )
        if map_errors:
            rollback_problems = _rollback(undo_actions(False))
            message = "Row map incomplete: " + "; ".join(map_errors[:5])
            if rollback_problems:
                message += " | ROLLBACK PROBLEMS: " + "; ".join(rollback_problems)
            return finish_failed("error", message, map_errors + rollback_problems)
        expected_transit_rows = [
            {"date": item["expected_date"], "supply": item["expected_supply"]} for item in combined
        ]

        # ---- 5. sync copies ----------------------------------------------
        sync_errors: list[str] = []
        try:
            for index, target in enumerate(sync_targets):
                sync_res = excel.sync_copy(transit_path, target, str(run_dir / f"sync-{index}"))
                extra = (sync_res.get("backup") or {}).get("dst") if isinstance(sync_res, dict) else None
                if extra and extra not in backup_paths:
                    backup_paths.append(extra)
        except Exception as exc:
            sync_errors.append(f"{type(exc).__name__}: {exc}")
        if sync_errors:
            rollback_problems = _rollback(undo_actions(True))
            message = "Sync copy failed: " + "; ".join(sync_errors)
            if rollback_problems:
                message += " | ROLLBACK PROBLEMS: " + "; ".join(rollback_problems)
            return finish_failed("error", message, sync_errors + rollback_problems)

        # ---- 6. verification ---------------------------------------------
        try:
            verify_result = verify.verify_after_write(
                delivery_path,
                transit_path,
                period,
                expected_rows=len(new_rows),
                row_map=combined,
                pre_hashes=pre_hashes,
                sync_copies=list(sync_targets) if sync_targets else None,
                backup_paths={"delivery": delivery_backup["dst"], "transit": transit_backup["dst"]},
                expected_transit_rows=expected_transit_rows,
            )
        except Exception as exc:
            verify_result = {"ok": False, "checks": [], "errors": [f"{type(exc).__name__}: {exc}"]}
        if not verify_result.get("ok"):
            verify_errors = [str(e) for e in (verify_result.get("errors") or ["Verification failed"])]
            rollback_problems = _rollback(undo_actions(True))
            message = "Verification failed; workbooks restored from backup: " + "; ".join(verify_errors[:5])
            if rollback_problems:
                message += " | ROLLBACK PROBLEMS: " + "; ".join(rollback_problems)
            result = finish_failed("error", message, verify_errors + rollback_problems)
            result["verify_checks"] = verify_result.get("checks", [])
            return result

        # ---- 7. ledger + CSV (rows become known only after verified save) -
        warnings: list[str] = []
        csv_path = _data_dir(config) / "register.csv"
        try:
            ledger_rows: list[dict] = []
            blocked_fingerprints: set[str] = set()
            for row in new_rows:
                fingerprint = row.get("source_fingerprint")
                row_flags = _enrich_flags(row)
                has_blocking = any(f.get("code") not in NON_BLOCKING_FLAGS for f in row_flags)
                if has_blocking:
                    blocked_fingerprints.add(fingerprint)
                ledger_rows.append(
                    {
                        **row,
                        "source_workbook": delivery_path,
                        "status": "flagged" if has_blocking else "verified",
                    }
                )
            store.put_rows(batch_id, period, ledger_rows, status=None)
            for item in combined:
                fingerprint = item["fingerprint"]
                store.set_status(
                    fingerprint,
                    "flagged" if fingerprint in blocked_fingerprints else "verified",
                    summary_row=item["summary_row"],
                    operation_row=item["operation_row"],
                    transit_row=item["transit_row"],
                )
            csv_count = store.export_csv(str(csv_path), period=period)
        except Exception as exc:
            ledger_error = f"Ledger/CSV update failed: {type(exc).__name__}: {exc}"
            rollback_problems = _rollback(undo_actions(True))
            message = ledger_error + "; workbooks restored from backup"
            if rollback_problems:
                message += " | ROLLBACK PROBLEMS: " + "; ".join(rollback_problems)
            return finish_failed("error", message, [ledger_error] + rollback_problems)

        accepted = len(write_blocking)
        message = f"{len(new_rows)} row(s) written and verified for {period}"
        if accepted:
            message += f" ({accepted} Owner-accepted flag(s) recorded as flagged)"
        if held_rows:
            message += f"; {len(held_rows)} row(s) held for Owner review (not written)"
        store.finish_batch(
            batch_id,
            "completed",
            len(rows),
            len(new_rows),
            backup_paths,
            True,
            message,
        )
        return {
            "ok": True,
            "command": "run",
            "status": "ok",
            "batch_id": batch_id,
            "rows_in": len(rows),
            "rows_added": len(new_rows),
            "rows_held": len(held_rows),
            "held_rows": held_info,
            "flags": flags,
            "backup_paths": backup_paths,
            "verify_ok": True,
            "message": message,
            "accepted_flags": accepted,
            "csv": str(csv_path),
            "csv_rows": csv_count,
            "verify_checks": verify_result.get("checks", []),
            "warnings": warnings,
        }
    finally:
        store.close()


def _latest_completed_batch(store: Store, period: str) -> dict | None:
    """Latest completed batch with verify_ok=1 for the period (read-only SQL)."""
    try:
        row = store._connection.execute(  # noqa: SLF001 - Store exposes no batch list API
            "SELECT batch_id, backup_paths, finished_at, rows_added FROM batches "
            "WHERE period = ? AND status = 'completed' AND verify_ok = 1 "
            "ORDER BY finished_at DESC, rowid DESC LIMIT 1",
            (period,),
        ).fetchone()
    except Exception:
        return None
    if row is None:
        return None
    data = dict(row)
    try:
        data["backup_paths"] = json.loads(data.get("backup_paths") or "[]")
    except Exception:
        data["backup_paths"] = []
    return data


def _pick_backup(paths: list[str], delivery_path: str, transit_path: str) -> dict[str, str]:
    """Find pre-write backups in a batch's backup_paths list.

    The run command stores the backups under ``<batch>/delivery`` and
    ``<batch>/transit`` folders, which is unambiguous even when the transit
    file and a sync copy share the same file name.
    """
    result: dict[str, str] = {}

    def same_file(candidate: Path, target: Path) -> bool:
        stem, suffix = target.stem, target.suffix
        return candidate.suffix.lower() == suffix.lower() and (
            candidate.name == target.name or candidate.stem.startswith(stem + "-")
        )

    delivery_target = Path(delivery_path)
    transit_target = Path(transit_path)
    for raw in paths or []:
        candidate = Path(str(raw))
        parent = candidate.parent.name.lower()
        if parent == "delivery" and "delivery" not in result and same_file(candidate, delivery_target):
            result["delivery"] = str(candidate)
        elif parent == "transit" and "transit" not in result and same_file(candidate, transit_target):
            result["transit"] = str(candidate)
    if "delivery" not in result:
        for raw in paths or []:
            candidate = Path(str(raw))
            if same_file(candidate, delivery_target) and candidate.parent.name.lower() != "sync-0":
                result["delivery"] = str(candidate)
                break
    if "transit" not in result:
        for raw in paths or []:
            candidate = Path(str(raw))
            if same_file(candidate, transit_target) and candidate.parent.name.lower() != "delivery":
                result["transit"] = str(candidate)
                break
    return result


def cmd_verify(args, config: dict, cfg_path: Path) -> dict:
    period = _resolve_period(config, getattr(args, "period", None))
    entry = _entry(config, period)
    delivery_path = str(Path(str(entry["delivery"])).expanduser())
    transit_path = str(Path(str(entry["transit"])).expanduser())
    sync_targets = _sync_targets(entry)
    store = _open_store(config)
    try:
        batch = _latest_completed_batch(store, period)
        rows = [row for row in store.get_rows(period=period) if row.get("status") in WRITTEN_STATUSES]
        if batch is not None:
            batch_rows = [row for row in rows if row.get("batch_id") == batch["batch_id"]]
            if batch_rows:
                rows = batch_rows
    finally:
        store.close()
    rows = [
        row for row in rows
        if row.get("operation_row") is not None and row.get("transit_row") is not None
    ]
    rows.sort(key=lambda row: int(row["transit_row"]))
    if not rows:
        return {
            "ok": False,
            "command": "verify",
            "period": period,
            "checks": [],
            "errors": [f"No written rows are recorded in the ledger for {period}"],
        }
    row_map: list[dict] = []
    expected_transit: list[dict] = []
    for row in rows:
        row_map.append(
            {
                "fingerprint": row["source_fingerprint"],
                "delivery_row": int(row["source_row"]),
                "summary_row": row.get("summary_row"),
                "operation_row": int(row["operation_row"]),
                "transit_row": int(row["transit_row"]),
            }
        )
        try:
            supply = transit.supply_canonical(row.get("refinery"), config.get("supply_map") or {})
        except Exception:
            supply = row.get("refinery")
        expected_transit.append({"date": row.get("date_s"), "supply": supply})
    backups: dict[str, str] = {}
    if batch is not None:
        backups = _pick_backup(list(batch.get("backup_paths") or []), delivery_path, transit_path)
    try:
        result = verify.verify_after_write(
            delivery_path,
            transit_path,
            period,
            expected_rows=len(rows),
            row_map=row_map,
            pre_hashes=None,
            sync_copies=list(sync_targets) if sync_targets else None,
            backup_paths=backups or None,
            expected_transit_rows=expected_transit,
        )
    except Exception as exc:
        result = {"ok": False, "checks": [], "errors": [f"{type(exc).__name__}: {exc}"], "hashes": {}}
    return {
        "ok": bool(result.get("ok")),
        "command": "verify",
        "period": period,
        "rows": len(rows),
        "checks": result.get("checks", []),
        "errors": result.get("errors", []),
        "hashes": result.get("hashes", {}),
        "backup_paths_used": backups,
    }


def cmd_seed_baseline(args, config: dict, cfg_path: Path) -> dict:
    """Record daily rows already present in the workbooks as ledger baseline.

    Nothing is written to Excel. Daily rows dated on or before the latest date
    already in the Delivery summary sheet are recorded as ``verified`` so the
    first automated run only picks up rows that are genuinely new.
    """
    period = _resolve_period(config, getattr(args, "period", None))
    entry = _entry(config, period)
    delivery_path = str(Path(str(entry["delivery"])).expanduser())
    base = {
        "ok": False,
        "command": "seed-baseline",
        "period": period,
        "status": "error",
        "through": None,
        "rows_total": 0,
        "baseline_rows": 0,
        "seeded": 0,
        "already_known": 0,
        "future_rows": 0,
        "batch_id": None,
        "csv_rows": 0,
        "errors": [],
    }
    if not os.path.isfile(delivery_path):
        base["errors"] = [f"Delivery workbook not found: {delivery_path}"]
        return base
    daily_mod = _daily_module()
    try:
        last_date = _summary_last_date(delivery_path, config)
    except Exception as exc:
        base["errors"] = [f"Cannot read the summary sheet: {type(exc).__name__}: {exc}"]
        return base
    if last_date is None:
        base["errors"] = ["No dated row was found in the Delivery summary; cannot decide which daily rows are already written"]
        return base
    base["through"] = last_date.isoformat()
    try:
        parsed = daily_mod.read_delivery_rows(delivery_path, period)
    except Exception as exc:
        base["errors"] = [f"Cannot read daily sheets: {type(exc).__name__}: {exc}"]
        return base
    rows = list(parsed.get("rows") or [])
    base["rows_total"] = len(rows)
    to_date = daily_mod.to_date
    baseline: list[dict] = []
    for row in rows:
        received = to_date(row.get("date_s")) or to_date(row.get("received_date"))
        if received is not None and received <= last_date:
            baseline.append(row)
    base["baseline_rows"] = len(baseline)
    base["future_rows"] = len(rows) - len(baseline)

    store = _open_store(config)
    try:
        known = store.known_fingerprints(period)
        seeds = [row for row in baseline if row.get("source_fingerprint") not in known]
        base["already_known"] = len(baseline) - len(seeds)
        if seeds:
            batch_id = store.begin_batch("baseline", period)
            base["batch_id"] = batch_id
            try:
                ledger_rows = [
                    {**row, "source_workbook": delivery_path, "status": "verified"}
                    for row in seeds
                ]
                store.put_rows(batch_id, period, ledger_rows, status=None)
                csv_path = _data_dir(config) / "register.csv"
                base["csv_rows"] = store.export_csv(str(csv_path), period=period)
                store.finish_batch(
                    batch_id,
                    "completed",
                    len(rows),
                    len(seeds),
                    [],
                    False,
                    f"Baseline: {len(seeds)} existing daily row(s) through {last_date.isoformat()} recorded as already written; no workbook was changed",
                )
            except Exception as exc:
                try:
                    store.finish_batch(
                        batch_id, "failed", len(rows), 0, [], False, f"Baseline failed: {type(exc).__name__}: {exc}"
                    )
                except Exception:
                    pass
                base["errors"] = [f"Baseline failed: {type(exc).__name__}: {exc}"]
                return base
            base["seeded"] = len(seeds)
    except Exception as exc:
        base["errors"] = [f"Baseline failed: {type(exc).__name__}: {exc}"]
        return base
    finally:
        store.close()
    base["ok"] = True
    base["status"] = "ok"
    return base


def cmd_export(args, config: dict, cfg_path: Path) -> dict:
    period = _resolve_period(config, getattr(args, "period", None))
    csv_arg = getattr(args, "csv", None)
    csv_path = Path(str(csv_arg)).expanduser() if csv_arg else _data_dir(config) / "register.csv"
    store = _open_store(config)
    try:
        count = store.export_csv(str(csv_path), period=period)
    finally:
        store.close()
    return {"ok": True, "command": "export", "period": period, "csv": str(csv_path), "rows": count}


def cmd_new_month(args, config: dict, cfg_path: Path) -> dict:
    period = str(getattr(args, "period", None) or "").strip()
    template = str(getattr(args, "template", None) or "").strip()
    result = rollover.new_month(config, period, template) if template else {
        "ok": False, "period": period, "created": [], "errors": ["--template PATH is required"]
    }
    payload = {
        "ok": bool(result.get("ok")),
        "command": "new-month",
        "period": period,
        "created": list(result.get("created") or []),
        "errors": list(result.get("errors") or []),
    }
    if result.get("ok"):
        try:
            backup_dir = Path(str(config.get("backup_dir") or (cfg_path.parent / "backups"))).expanduser()
            backup_dir.mkdir(parents=True, exist_ok=True)
            stamp = _now(config).strftime("%Y%m%d-%H%M%S")
            cfg_backup = backup_dir / f"{cfg_path.name}.bak-{stamp}"
            shutil.copy2(cfg_path, cfg_backup)
            tmp = cfg_path.with_name(cfg_path.name + ".tmp")
            tmp.write_text(
                json.dumps(result["config"], ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
            )
            os.replace(tmp, cfg_path)
            payload["config_written"] = str(cfg_path)
            payload["config_backup"] = str(cfg_backup)
        except Exception as exc:
            payload["ok"] = False
            payload["errors"] = list(payload["errors"]) + [
                f"Config write failed: {type(exc).__name__}: {exc}"
            ]
    return payload


def cmd_close_month(args, config: dict, cfg_path: Path) -> dict:
    period = str(getattr(args, "period", None) or "").strip()
    result = rollover.close_month(config, period)
    return {
        "ok": bool(result.get("ok")),
        "command": "close-month",
        "period": period,
        "archive_dir": result.get("archive_dir", ""),
        "files": result.get("files", []),
        "errors": result.get("errors", []),
    }


COMMANDS = {
    "status": cmd_status,
    "precheck": cmd_precheck,
    "run": cmd_run,
    "verify": cmd_verify,
    "export": cmd_export,
    "seed-baseline": cmd_seed_baseline,
    "new-month": cmd_new_month,
    "close-month": cmd_close_month,
}


# --------------------------------------------------------------------------
# argument parsing / entry point
# --------------------------------------------------------------------------
def _add_common(parser: argparse.ArgumentParser, suppress: bool = False) -> None:
    default = argparse.SUPPRESS if suppress else None
    parser.add_argument("--config", default=default, help="path to config.json (default: TNLD_CONFIG or <repo>/config.json)")
    parser.add_argument("--period", default=default, help="period YYYY-MM (default: config active_period or current month)")
    parser.add_argument("--json", action="store_true", default=argparse.SUPPRESS if suppress else False, help="print one JSON object (always on)")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="tnld_auto.py", description="TNLD daily Excel automation worker")
    _add_common(parser)
    sub = parser.add_subparsers(dest="command", required=True)

    p = sub.add_parser("status", help="show period, file presence and ledger counts")
    _add_common(p, suppress=True)
    p.set_defaults(handler=cmd_status)

    p = sub.add_parser("precheck", help="read daily sheets and report ok/no_new/flag/locked/error")
    _add_common(p, suppress=True)
    p.set_defaults(handler=cmd_precheck)

    p = sub.add_parser("run", help="backup, write Delivery/Transit, sync, verify and update the ledger")
    _add_common(p, suppress=True)
    p.add_argument("--accept-flags", action="store_true", help="Owner-confirmed: write flagged rows unchanged and record them as flagged")
    p.add_argument("--hold-sheet", action="append", default=[], help="repeatable: leave rows from this source sheet unwritten for Owner review (even with --accept-flags)")
    p.add_argument("--trigger", default="cli", help="batch trigger label recorded in the ledger (default: cli)")
    p.set_defaults(handler=cmd_run)

    p = sub.add_parser("verify", help="re-verify the latest written batch from the saved workbooks")
    _add_common(p, suppress=True)
    p.set_defaults(handler=cmd_verify)

    p = sub.add_parser("export", help="export the ledger to CSV")
    _add_common(p, suppress=True)
    p.add_argument("--csv", default=None, help="CSV destination (default: <data_dir>/register.csv)")
    p.set_defaults(handler=cmd_export)

    p = sub.add_parser("seed-baseline", help="record daily rows already present in the workbooks as ledger baseline (read-only on Excel)")
    _add_common(p, suppress=True)
    p.set_defaults(handler=cmd_seed_baseline)

    p = sub.add_parser("new-month", help="validate a template and add the next period to config.json")
    _add_common(p, suppress=True)
    p.add_argument("--template", default=None, help="path of the new month's copied Delivery template")
    p.set_defaults(handler=cmd_new_month)

    p = sub.add_parser("close-month", help="archive the period's files read-only with sha256")
    _add_common(p, suppress=True)
    p.set_defaults(handler=cmd_close_month)
    return parser


def _error_defaults(payload: dict, command: str | None) -> dict:
    payload.setdefault("ok", False)
    payload["command"] = payload.get("command") or command or "tnld_auto"
    payload.setdefault("errors", [])
    payload.setdefault("message", "; ".join(str(e) for e in payload.get("errors") or []))
    if payload.get("status") is None and command in ("precheck", "run"):
        payload["status"] = "error"
    if command == "precheck":
        payload.setdefault("period", None)
        payload.setdefault("rows_new", 0)
        payload.setdefault("rows_known", 0)
        payload.setdefault("flags", [])
    if command == "run":
        payload.setdefault("batch_id", None)
        payload.setdefault("rows_in", 0)
        payload.setdefault("rows_added", 0)
        payload.setdefault("rows_held", 0)
        payload.setdefault("flags", [])
        payload.setdefault("backup_paths", [])
        payload.setdefault("verify_ok", False)
    if command == "status":
        payload.setdefault("period", None)
        payload.setdefault("delivery_exists", False)
        payload.setdefault("transit_exists", False)
        payload.setdefault("rows_total", 0)
        payload.setdefault("rows_pending", 0)
    if command == "verify":
        payload.setdefault("checks", [])
    if command == "export":
        payload.setdefault("csv", None)
        payload.setdefault("rows", 0)
    if command == "seed-baseline":
        payload.setdefault("period", None)
        payload.setdefault("status", "error")
        payload.setdefault("through", None)
        payload.setdefault("seeded", 0)
    if command == "new-month":
        payload.setdefault("period", None)
        payload.setdefault("created", [])
    if command == "close-month":
        payload.setdefault("period", None)
        payload.setdefault("archive_dir", "")
        payload.setdefault("files", [])
    return payload


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    command = args.command
    config: dict | None = None
    try:
        cfg_path = _config_path(args)
        config = _load_config(cfg_path)
        handler = args.handler
        payload = handler(args, config, cfg_path)
    except Exception as exc:
        message = f"{type(exc).__name__}: {exc}"
        payload = {"ok": False, "command": command, "errors": [message], "message": message}
        if command in ("precheck", "run"):
            payload["status"] = "error"
    payload = _error_defaults(payload, command)
    _log_event(
        config,
        {
            "command": payload.get("command"),
            "ok": payload.get("ok"),
            "status": payload.get("status"),
            "period": payload.get("period"),
            "rows_added": payload.get("rows_added"),
            "message": payload.get("message"),
        },
    )
    _emit(payload)
    return 0 if payload.get("ok") else 1


if __name__ == "__main__":
    sys.exit(main())
