"""Excel COM helpers for the TNLD automation worker (INTERFACES section 6).

This module must import cleanly on Linux/cloud (unit tests run there).
``pywin32`` is therefore imported lazily, inside functions only, and every
COM entry point raises :class:`ExcelUnavailableError` with a clear message
when Excel/pywin32 is not available.  Pure file helpers (``sha256_file``,
``backup_file``, ``sync_copy``, lock-file check in ``is_open_in_excel``)
work on any platform.

Safety rules implemented here:

* Never overwrite the disk file behind a workbook that is open in a running
  Excel instance with unsaved edits: ``open_saved_workbook`` reuses an
  already-open workbook only when ``Saved`` is True, otherwise it raises
  :class:`WorkbookLockedError`.
* The caller closes only workbooks it opened itself.  ``open_saved_workbook``
  returns ``(workbook, opened_by_us)`` so callers can honour that rule.
* ``excel_app`` always quits Excel in ``finally`` and sets
  ``DisplayAlerts=False`` / ``ScreenUpdating=False``.
"""

from __future__ import annotations

import hashlib
import os
import shutil
import sys
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path

__all__ = [
    "ExcelUnavailableError",
    "WorkbookLockedError",
    "sha256_file",
    "backup_file",
    "sync_copy",
    "is_open_in_excel",
    "excel_usable",
    "excel_app",
    "open_saved_workbook",
    "ensure_automatic_calculation",
    "close_workbook_if_opened",
    "XL_CALCULATION_AUTOMATIC",
]

#: xlCalculationAutomatic (Excel XlCalculation enum).
XL_CALCULATION_AUTOMATIC = -4105


class ExcelUnavailableError(RuntimeError):
    """Excel COM (pywin32) is not available on this machine."""


class WorkbookLockedError(RuntimeError):
    """Workbook is open in Excel with unsaved edits (or otherwise locked)."""


# ---------------------------------------------------------------------------
# Pure file helpers (work on Linux too)
# ---------------------------------------------------------------------------

def sha256_file(path: str) -> str:
    """Return the sha256 hex digest of the file at *path*."""
    digest = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _unique_backup_dst(dst: Path) -> Path:
    """Return *dst*, or a timestamped variant if *dst* already exists."""
    if not dst.exists():
        return dst
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    candidate = dst.with_name(f"{dst.stem}-{stamp}{dst.suffix}")
    counter = 2
    while candidate.exists():
        candidate = dst.with_name(f"{dst.stem}-{stamp}-{counter}{dst.suffix}")
        counter += 1
    return candidate


def backup_file(src: str, backup_dir: str) -> dict:
    """Copy *src* into *backup_dir* (``shutil.copy2``) and verify the hash.

    Returns ``{"src": ..., "dst": ..., "sha256": ...}``.  Raises
    ``FileNotFoundError`` if *src* does not exist and ``RuntimeError`` if the
    copy's sha256 does not match the source.
    """
    src_path = Path(src)
    if not src_path.is_file():
        raise FileNotFoundError(f"backup source not found: {src}")
    dst_dir = Path(backup_dir)
    dst_dir.mkdir(parents=True, exist_ok=True)
    dst = _unique_backup_dst(dst_dir / src_path.name)
    shutil.copy2(src_path, dst)
    src_hash = sha256_file(str(src_path))
    dst_hash = sha256_file(str(dst))
    if src_hash != dst_hash:
        raise RuntimeError(
            f"backup hash mismatch: {src} ({src_hash}) != {dst} ({dst_hash})"
        )
    return {"src": str(src_path), "dst": str(dst), "sha256": dst_hash}


def sync_copy(src: str, dst: str, backup_dir: str) -> dict:
    """Sync *src* -> *dst*: back up any old *dst* first, then copy and verify.

    Returns ``{"src", "dst", "sha256", "backup"}`` where ``backup`` is the
    :func:`backup_file` result for the previous *dst* content, or ``None``
    when *dst* did not exist.
    """
    src_path = Path(src)
    dst_path = Path(dst)
    if not src_path.is_file():
        raise FileNotFoundError(f"sync source not found: {src}")
    backup_info = None
    if dst_path.exists():
        backup_info = backup_file(str(dst_path), backup_dir)
    dst_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src_path, dst_path)
    src_hash = sha256_file(str(src_path))
    dst_hash = sha256_file(str(dst_path))
    if src_hash != dst_hash:
        raise RuntimeError(
            f"sync hash mismatch: {src} ({src_hash}) != {dst} ({dst_hash})"
        )
    return {
        "src": str(src_path),
        "dst": str(dst_path),
        "sha256": dst_hash,
        "backup": backup_info,
    }


def _lock_file_path(path: str) -> Path:
    p = Path(path)
    return p.with_name("~$" + p.name)


def is_open_in_excel(path: str) -> bool:
    """Best-effort check whether *path* is open in a running Excel instance.

    Checks the Excel lock file (``~$<name>`` next to the workbook) and, on
    Windows, the workbooks of a running Excel COM instance.  Returns
    ``False`` when unknown (e.g. off-Windows without a lock file).
    """
    try:
        if _lock_file_path(path).exists():
            return True
    except OSError:
        pass
    if not sys.platform.startswith("win"):
        return False
    try:
        import win32com.client  # guarded: only on Windows at runtime
    except Exception:
        return False
    try:
        app = win32com.client.GetObject(class_="Excel.Application")
    except Exception:
        return False
    target = os.path.normcase(os.path.abspath(str(path)))
    try:
        for wb in app.Workbooks:
            try:
                full = wb.FullName
            except Exception:
                continue
            if full and os.path.normcase(os.path.abspath(str(full))) == target:
                return True
    except Exception:
        return False
    return False


# ---------------------------------------------------------------------------
# COM helpers (Windows only; raise ExcelUnavailableError elsewhere)
# ---------------------------------------------------------------------------

def _import_win32com():
    if not sys.platform.startswith("win"):
        raise ExcelUnavailableError(
            "Excel COM unavailable: pywin32/Excel only run on Windows "
            f"(current platform: {sys.platform})"
        )
    try:
        import win32com.client
    except ImportError as exc:  # pragma: no cover - Windows-only branch
        raise ExcelUnavailableError(
            "Excel COM unavailable: pywin32 is not installed "
            f"({exc}). Install with: pip install pywin32"
        ) from exc
    return win32com.client


def excel_usable() -> bool:
    """True when Excel COM can be used on this machine (Windows + pywin32)."""
    if not sys.platform.startswith("win"):
        return False
    try:
        import win32com.client  # noqa: F401  (import-only probe)
    except Exception:
        return False
    return True


@contextmanager
def excel_app(visible: bool = False):
    """Yield a fresh hidden Excel application; always ``Quit`` in finally.

    Sets ``DisplayAlerts=False`` and ``ScreenUpdating=False``.  Raises
    :class:`ExcelUnavailableError` off-Windows / without pywin32.
    """
    win32com_client = _import_win32com()
    app = None
    try:
        try:
            app = win32com_client.DispatchEx("Excel.Application")
        except Exception as exc:
            raise ExcelUnavailableError(
                f"Excel COM unavailable: cannot start Excel ({exc})"
            ) from exc
        app.DisplayAlerts = False
        app.ScreenUpdating = False
        app.Visible = bool(visible)
        yield app
    finally:
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass


def ensure_automatic_calculation(app) -> None:
    """Set calculation to Automatic (xlCalculationAutomatic = -4105)."""
    app.Calculation = XL_CALCULATION_AUTOMATIC


def open_saved_workbook(app, path: str, read_only: bool = False):
    """Open *path* for writing/reading without clobbering unsaved work.

    Returns ``(workbook, opened_by_us)``:

    * If *path* is already open in a running Excel instance (any instance
      reachable through *app*'s ``Workbooks`` collection), that workbook is
      reused **only** when ``Saved`` is True.  With unsaved edits this raises
      :class:`WorkbookLockedError` -- the disk file is never overwritten
      behind an open unsaved workbook.
    * Otherwise the workbook is opened from disk.

    The caller saves (when writing) and closes the workbook **only if**
    ``opened_by_us`` is True (see :func:`close_workbook_if_opened`); a
    workbook that was already open belongs to the user and must be left open.
    """
    if not Path(path).is_file():
        raise FileNotFoundError(f"workbook not found: {path}")
    target = os.path.normcase(os.path.abspath(str(path)))
    try:
        workbooks = list(app.Workbooks)
    except Exception:
        workbooks = []
    for wb in workbooks:
        try:
            full = wb.FullName
        except Exception:
            continue
        if full and os.path.normcase(os.path.abspath(str(full))) == target:
            if not bool(getattr(wb, "Saved", True)):
                raise WorkbookLockedError(
                    f"workbook is open in Excel with unsaved edits: {path} "
                    "(save or close it in Excel, then retry)"
                )
            return wb, False
    wb = app.Workbooks.Open(str(path), ReadOnly=bool(read_only))
    return wb, True


def close_workbook_if_opened(workbook, opened_by_us: bool, save: bool = False) -> None:
    """Close *workbook* only when we opened it (``opened_by_us``)."""
    if not opened_by_us or workbook is None:
        return
    try:
        workbook.Close(SaveChanges=bool(save))
    except Exception:
        pass
