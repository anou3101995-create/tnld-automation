"""Excel COM helpers for the TNLD automation worker (INTERFACES section 6).

This module must import cleanly on Linux/cloud (unit tests run there).
``pywin32`` is therefore imported lazily, inside functions only, and every
COM entry point raises :class:`ExcelUnavailableError` with a clear message
when Excel/pywin32 is not available.  Pure file helpers (``sha256_file``,
``backup_file``, ``sync_copy``, lock-file check in ``is_open_in_excel``)
work on any platform.

Safety rules implemented here:

* Never overwrite the disk file behind a workbook that is open in a running
  Excel instance with unsaved edits: ``open_saved_workbook`` FIRST probes the
  already-running Excel instance (``GetObject(Class="Excel.Application")``)
  because the ``DispatchEx`` instance used for writing cannot see a workbook
  the user has open in their own Excel.  If the path is open there and
  (``Saved`` is False or ``ReadOnly``) it raises
  :class:`WorkbookLockedError`; only a saved, writable open workbook is
  reused.  Otherwise it opens from disk via ``DispatchEx`` (a second
  ReadOnly copy of an already-open file would make ``Save()`` silently
  no-op -- that failure mode is explicitly guarded).
* After saving, callers must verify the on-disk file actually changed:
  ``verify_saved_on_disk`` compares sha256 (and mtime/size) against the
  pre-save snapshot and raises if ``Save()`` silently did nothing.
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
    "probe_running_excel_workbook",
    "file_snapshot",
    "verify_saved_on_disk",
    "save_workbook_verified",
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
    return probe_running_excel_workbook(path) is not None


def _norm_path(path) -> str:
    return os.path.normcase(os.path.abspath(str(path)))


def probe_running_excel_workbook(path: str):
    """Return the workbook object for *path* in the RUNNING Excel instance.

    Uses ``GetObject(Class="Excel.Application")`` (the user's Excel), NOT
    the ``DispatchEx`` instance used for writing -- a ``DispatchEx`` app
    cannot see workbooks open in another Excel process.  Returns ``None``
    when no running Excel is reachable or the path is not open there.
    Off-Windows always ``None``.
    """
    if not sys.platform.startswith("win"):
        return None
    try:
        import win32com.client  # guarded: only on Windows at runtime
    except Exception:
        return None
    try:
        running = win32com.client.GetObject(Class="Excel.Application")
    except Exception:
        return None
    target = _norm_path(path)
    try:
        for wb in running.Workbooks:
            try:
                full = wb.FullName
            except Exception:
                continue
            if full and _norm_path(full) == target:
                return wb
    except Exception:
        return None
    return None


def file_snapshot(path: str) -> dict:
    """Snapshot ``{path, sha256, mtime_ns, size}`` for save verification."""
    p = Path(path)
    st = p.stat()
    return {
        "path": str(p),
        "sha256": sha256_file(str(p)),
        "mtime_ns": st.st_mtime_ns,
        "size": st.st_size,
    }


def verify_saved_on_disk(path: str, before: dict) -> dict:
    """Verify *path* on disk changed vs the *before* :func:`file_snapshot`.

    Raises ``RuntimeError`` when sha256 is unchanged (Save() silently did
    nothing -- e.g. a ReadOnly second copy) -- unless mtime/size changed AND
    sha256 changed; sha256 is authoritative.  Returns the after snapshot.
    """
    after = file_snapshot(path)
    if before is not None and after["sha256"] == before.get("sha256"):
        raise RuntimeError(
            "workbook was not saved to disk (sha256 unchanged): "
            f"{path} (before mtime_ns={before.get('mtime_ns')} size={before.get('size')}; "
            f"after mtime_ns={after['mtime_ns']} size={after['size']}). "
            "Save() may have silently no-oped on a ReadOnly/already-open copy."
        )
    return after


def save_workbook_verified(workbook, path: str, before: dict | None = None) -> dict:
    """``Save()`` then verify the on-disk sha256/mtime/size actually changed.

    *before* is a :func:`file_snapshot` taken before editing; when omitted
    it is taken from the current disk state at call time only if the
    workbook is still unsaved -- callers should pass *before* explicitly.
    Raises ``WorkbookLockedError``/``RuntimeError`` on failure; returns the
    after-snapshot on success.
    """
    if before is None:
        before = file_snapshot(path)
    workbook.Save()
    return verify_saved_on_disk(path, before)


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

    * FIRST probes the already-running Excel instance
      (``GetObject(Class="Excel.Application")``) -- the user's Excel.
      A ``DispatchEx`` app cannot see workbooks open in another process,
      and opening a second copy of an already-open file yields a ReadOnly
      workbook whose ``Save()`` silently does nothing.  If the path is
      open there and (``Saved`` is False or ``ReadOnly``) this raises
      :class:`WorkbookLockedError`.  If it is open, saved and writable,
      that workbook is reused (``opened_by_us=False``).
    * Also checks *app*'s own ``Workbooks`` (same rule).
    * Otherwise opens from disk via *app* (the ``DispatchEx`` instance).
      For a writable open, a lock file without a reachable running Excel
      also raises :class:`WorkbookLockedError` (another process holds it).

    The caller saves (when writing) and closes the workbook **only if**
    ``opened_by_us`` is True (see :func:`close_workbook_if_opened`); a
    workbook that was already open belongs to the user and must be left open.
    After saving, verify with :func:`save_workbook_verified` /
    :func:`verify_saved_on_disk` that the disk file really changed.
    """
    if not Path(path).is_file():
        raise FileNotFoundError(f"workbook not found: {path}")
    target = _norm_path(path)

    def _check_open(wb, where: str):
        saved = bool(getattr(wb, "Saved", True))
        readonly = bool(getattr(wb, "ReadOnly", False))
        if not saved or readonly:
            raise WorkbookLockedError(
                f"workbook is open in Excel ({where}) with Saved={saved} "
                f"ReadOnly={readonly}: {path} "
                "(save/close it in Excel, then retry; refusing to open a "
                "second copy whose Save() would silently no-op)"
            )
        return wb

    # 1) Probe the user's already-running Excel FIRST.
    running_wb = probe_running_excel_workbook(path)
    if running_wb is not None:
        if read_only:
            return running_wb, False
        return _check_open(running_wb, "running Excel instance"), False

    # 2) Same-instance workbooks (e.g. reopened by this DispatchEx app).
    try:
        workbooks = list(app.Workbooks)
    except Exception:
        workbooks = []
    for wb in workbooks:
        try:
            full = wb.FullName
        except Exception:
            continue
        if full and _norm_path(full) == target:
            if read_only:
                return wb, False
            return _check_open(wb, "this Excel instance"), False

    # 3) Lock file present but no reachable running Excel -> held elsewhere.
    if not read_only:
        try:
            if _lock_file_path(path).exists():
                raise WorkbookLockedError(
                    f"workbook lock file present (open in another Excel?): {path}"
                )
        except WorkbookLockedError:
            raise
        except OSError:
            pass
    wb = app.Workbooks.Open(str(path), ReadOnly=bool(read_only))
    if not read_only:
        try:
            if bool(getattr(wb, "ReadOnly", False)):
                try:
                    wb.Close(SaveChanges=False)
                except Exception:
                    pass
                raise WorkbookLockedError(
                    f"workbook opened ReadOnly (already open elsewhere): {path}"
                )
        except WorkbookLockedError:
            raise
        except Exception:
            pass
    return wb, True


def close_workbook_if_opened(workbook, opened_by_us: bool, save: bool = False) -> None:
    """Close *workbook* only when we opened it (``opened_by_us``)."""
    if not opened_by_us or workbook is None:
        return
    try:
        workbook.Close(SaveChanges=bool(save))
    except Exception:
        pass
