"""Shared Windows COM / Running Object Table (ROT) helpers for Microsoft Office."""

from __future__ import annotations

import argparse
from contextlib import contextmanager
import datetime as dt
import json
import os
import sys
import time
from typing import Any, Callable, Iterable, TypeVar

IS_WINDOWS = sys.platform == "win32"
IS_MACOS = sys.platform == "darwin"

if IS_WINDOWS:
    import pythoncom
    import pywintypes
    import win32com.client
else:
    pythoncom = None  # type: ignore[assignment]
    pywintypes = None  # type: ignore[assignment]
    win32com = None  # type: ignore[assignment]

T = TypeVar("T")

RPC_E_CALL_REJECTED = -2147418111
RPC_E_SERVERCALL_RETRYLATER = -2147417846
RETRYABLE_HRESULTS = {RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER}

OFFICE_EXTENSIONS = {
    "excel": (".xlsx", ".xlsm", ".xlsb", ".xls", ".csv"),
    "word": (".docx", ".docm", ".doc", ".rtf"),
    "powerpoint": (".pptx", ".pptm", ".ppt"),
}

APP_PROGIDS = {
    "excel": "Excel.Application",
    "word": "Word.Application",
    "powerpoint": "PowerPoint.Application",
}


def configure_utf8_stdio() -> None:
    """Reconfigure stdout and stderr to UTF-8 so Vietnamese text renders cleanly."""
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if stream is not None and hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")


def print_json(data: Any) -> None:
    """Print data as formatted UTF-8 JSON."""
    print(json.dumps(data, ensure_ascii=False, indent=2, default=json_default))


def json_default(obj: Any) -> Any:
    """Serialize COM datetime/path values cleanly for JSON output."""
    if isinstance(obj, (dt.datetime, dt.date, dt.time)):
        return obj.isoformat()
    return str(obj)


@contextmanager
def com_context():
    """Initialize and uninitialize the COM apartment cleanly on Windows."""
    if not IS_WINDOWS:
        yield
        return
    pythoncom.CoInitialize()
    try:
        yield
    finally:
        pythoncom.CoUninitialize()


def com_retry(fn: Callable[[], T], retries: int = 8, delay: float = 0.4) -> T:
    """Retry transient COM busy errors (e.g., Excel cell edit mode)."""
    if not IS_WINDOWS:
        return fn()
    last_exc: Exception | None = None
    for attempt in range(retries):
        try:
            return fn()
        except pywintypes.com_error as exc:
            hresult = exc.hresult
            if hresult not in RETRYABLE_HRESULTS or attempt == retries - 1:
                if hresult in RETRYABLE_HRESULTS:
                    raise RuntimeError(
                        "Office application is busy (e.g. a cell is being edited or a modal dialog is open). "
                        "Finish editing / close the dialog and retry."
                    ) from exc
                raise
            last_exc = exc
            time.sleep(delay)
    raise RuntimeError("COM call failed after retries") from last_exc


def rgb_to_ole(color: str | tuple[int, int, int] | list[int] | int) -> int:
    """Convert '#RRGGBB' hex or (R, G, B) tuple to Windows OLE BGR integer."""
    if isinstance(color, int):
        return color
    if isinstance(color, str):
        s = color.strip().lstrip("#")
        if len(s) != 6:
            raise ValueError(f"Invalid hex color: {color!r}. Expected #RRGGBB.")
        r = int(s[0:2], 16)
        g = int(s[2:4], 16)
        b = int(s[4:6], 16)
    elif isinstance(color, (tuple, list)) and len(color) == 3:
        r, g, b = (int(c) for c in color)
    else:
        raise ValueError(f"Unsupported color format: {color!r}")

    for channel in (r, g, b):
        if not 0 <= channel <= 255:
            raise ValueError(f"RGB channel out of range 0..255: {color!r}")
    return r + (g << 8) + (b << 16)


def _normalize_path(path: str | None) -> str:
    if not path:
        return ""
    try:
        return os.path.normcase(os.path.abspath(path))
    except OSError:
        return os.path.normcase(path)


def _matches_target(name: str, full_name: str, target: str) -> bool:
    t = target.strip().lower()
    if not t:
        return False
    norm_t = _normalize_path(target)
    return (
        name.lower() == t
        or full_name.lower() == t
        or _normalize_path(full_name) == norm_t
        or t in name.lower()
        or t in full_name.lower()
    )


def _classify_display_name(display_name: str) -> str | None:
    lower = display_name.lower()
    for app_key, exts in OFFICE_EXTENSIONS.items():
        if lower.endswith(exts):
            return app_key
    return None


def _wrap_dispatch(obj: Any) -> Any:
    try:
        return win32com.client.Dispatch(obj)
    except Exception:
        return obj


def _iter_rot_entries() -> Iterable[tuple[str, Any]]:
    """Yield (display_name, dispatch_obj) for Office-like items in the ROT."""
    rot = pythoncom.GetRunningObjectTable(0)
    bind_ctx = pythoncom.CreateBindCtx(0)
    enum_moniker = rot.EnumRunning()
    while True:
        monikers = enum_moniker.Next(1)
        if not monikers:
            break
        moniker = monikers[0]
        try:
            display_name = moniker.GetDisplayName(bind_ctx, None)
        except Exception:
            continue
        if not display_name:
            continue
        app_key = _classify_display_name(display_name)
        if not app_key:
            continue
        try:
            unk = rot.GetObject(moniker)
            disp = _wrap_dispatch(unk.QueryInterface(pythoncom.IID_IDispatch))
            yield display_name, disp
        except Exception:
            continue


def _get_active_app(prog_id: str) -> Any | None:
    try:
        return win32com.client.GetActiveObject(prog_id)
    except Exception:
        return None


def _get_or_launch_app(app_key: str) -> tuple[Any, bool]:
    """Attach to an active Office application, or launch a visible one."""
    prog_id = APP_PROGIDS[app_key]
    app = _get_active_app(prog_id)
    if app is not None:
        return app, False

    app = win32com.client.Dispatch(prog_id)
    if app_key in ("excel", "word"):
        com_retry(lambda: setattr(app, "Visible", True))
        try:
            com_retry(lambda: setattr(app, "UserControl", True))
        except Exception:
            pass
    elif app_key == "powerpoint":
        try:
            com_retry(lambda: setattr(app, "Visible", True))
        except Exception:
            pass
    return app, True


def _doc_key(name: str, full_name: str) -> str:
    return _normalize_path(full_name) if full_name else f"unsaved::{name.lower()}"


def list_rot_office_objects() -> dict[str, list[dict[str, Any]]]:
    """List open Excel, Word, and PowerPoint files via ROT/COM (Windows) or AppleScript (macOS)."""
    if IS_MACOS:
        import mac_osa
        return mac_osa.list_office_objects()
    if not IS_WINDOWS:
        raise RuntimeError(f"Unsupported platform {sys.platform!r}. Supports Windows (win32) and macOS (darwin).")

    results: dict[str, list[dict[str, Any]]] = {
        "excel": [],
        "word": [],
        "powerpoint": [],
    }
    seen: dict[str, set[str]] = {"excel": set(), "word": set(), "powerpoint": set()}

    for display_name, obj in _iter_rot_entries():
        app_key = _classify_display_name(display_name)
        if not app_key:
            continue
        try:
            name = com_retry(lambda: str(obj.Name))
            full_name = com_retry(lambda: str(obj.FullName))
            key = _doc_key(name, full_name or display_name)
            if key in seen[app_key]:
                continue
            seen[app_key].add(key)
            entry: dict[str, Any] = {
                "name": name,
                "full_name": full_name or display_name,
                "source": "rot",
            }
            if app_key == "excel":
                entry["active_sheet"] = com_retry(lambda: str(obj.ActiveSheet.Name))
                entry["sheet_count"] = com_retry(lambda: int(obj.Worksheets.Count))
            elif app_key == "word":
                entry["paragraphs"] = com_retry(lambda: int(obj.Paragraphs.Count))
            elif app_key == "powerpoint":
                entry["slides"] = com_retry(lambda: int(obj.Slides.Count))
            results[app_key].append(entry)
        except Exception:
            continue

    app_collections = (
        ("excel", "Excel.Application", "Workbooks", "ActiveWorkbook"),
        ("word", "Word.Application", "Documents", "ActiveDocument"),
        ("powerpoint", "PowerPoint.Application", "Presentations", "ActivePresentation"),
    )
    for app_key, prog_id, coll_attr, active_attr in app_collections:
        app = _get_active_app(prog_id)
        if app is None:
            continue
        try:
            active_obj = getattr(app, active_attr, None)
            active_full = str(active_obj.FullName) if active_obj else ""
            active_name = str(active_obj.Name) if active_obj else ""
            coll = getattr(app, coll_attr)
            count = com_retry(lambda: int(coll.Count))
            for idx in range(1, count + 1):
                item = coll.Item(idx)
                name = com_retry(lambda: str(item.Name))
                full_name = com_retry(lambda: str(item.FullName))
                key = _doc_key(name, full_name)
                if key in seen[app_key]:
                    continue
                seen[app_key].add(key)
                entry = {
                    "name": name,
                    "full_name": full_name,
                    "saved": bool(full_name and os.path.isabs(full_name)),
                    "is_active": (name == active_name and full_name == active_full),
                    "source": "active_app",
                }
                if app_key == "excel":
                    entry["active_sheet"] = com_retry(lambda: str(item.ActiveSheet.Name))
                    entry["sheet_count"] = com_retry(lambda: int(item.Worksheets.Count))
                elif app_key == "word":
                    entry["paragraphs"] = com_retry(lambda: int(item.Paragraphs.Count))
                elif app_key == "powerpoint":
                    entry["slides"] = com_retry(lambda: int(item.Slides.Count))
                results[app_key].append(entry)
        except Exception:
            continue

    return results


def _find_in_rot(app_key: str, target: str) -> Any | None:
    for display_name, obj in _iter_rot_entries():
        if _classify_display_name(display_name) != app_key:
            continue
        try:
            name = com_retry(lambda: str(obj.Name))
            full_name = com_retry(lambda: str(obj.FullName)) or display_name
            if _matches_target(name, full_name, target):
                return obj
        except Exception:
            continue
    return None


def _find_first_in_rot(app_key: str) -> Any | None:
    for display_name, obj in _iter_rot_entries():
        if _classify_display_name(display_name) == app_key:
            return obj
    return None


def _get_office_document(
    app_key: str,
    coll_attr: str,
    active_attr: str,
    add_fn: Callable[[Any], Any],
    open_fn: Callable[[Any, str], Any],
    target: str | None = None,
    open_path: str | None = None,
    create_new: bool = False,
) -> tuple[Any, Any]:
    """Resolve a target open document in ROT/active app, open a path, or create new."""
    prog_id = APP_PROGIDS[app_key]
    label = app_key.capitalize()

    if open_path:
        abs_path = os.path.abspath(open_path)
        if not os.path.exists(abs_path):
            raise FileNotFoundError(f"File not found: {abs_path}")
        existing = _find_in_rot(app_key, abs_path)
        if existing is not None:
            return existing.Application, existing
        app = _get_active_app(prog_id)
        if app is not None:
            coll = getattr(app, coll_attr)
            for idx in range(1, com_retry(lambda: int(coll.Count)) + 1):
                item = coll.Item(idx)
                if _matches_target(str(item.Name), str(item.FullName), abs_path):
                    return app, item
        app, _ = _get_or_launch_app(app_key)
        doc = com_retry(lambda: open_fn(app, abs_path))
        return app, doc

    if create_new:
        app, _ = _get_or_launch_app(app_key)
        doc = com_retry(lambda: add_fn(app))
        return app, doc

    if target:
        rot_doc = _find_in_rot(app_key, target)
        if rot_doc is not None:
            return rot_doc.Application, rot_doc
        app = _get_active_app(prog_id)
        if app is not None:
            coll = getattr(app, coll_attr)
            for idx in range(1, com_retry(lambda: int(coll.Count)) + 1):
                item = coll.Item(idx)
                if _matches_target(str(item.Name), str(item.FullName), target):
                    return app, item
        raise LookupError(f"No open {label} document matching {target!r} was found in ROT or active {label}.")

    app = _get_active_app(prog_id)
    if app is not None:
        active_doc = getattr(app, active_attr, None)
        if active_doc is not None:
            return app, active_doc
        coll = getattr(app, coll_attr)
        if com_retry(lambda: int(coll.Count)) > 0:
            return app, coll.Item(1)

    rot_doc = _find_first_in_rot(app_key)
    if rot_doc is not None:
        return rot_doc.Application, rot_doc

    raise LookupError(f"No open {label} document found. Open one first, or pass --open <path> / --new.")


def get_excel_workbook(
    target: str | None = None,
    open_path: str | None = None,
    create_new: bool = False,
) -> tuple[Any, Any]:
    """Return (Excel.Application, Workbook) attached via ROT or active app."""
    return _get_office_document(
        app_key="excel",
        coll_attr="Workbooks",
        active_attr="ActiveWorkbook",
        add_fn=lambda app: app.Workbooks.Add(),
        open_fn=lambda app, path: app.Workbooks.Open(path),
        target=target,
        open_path=open_path,
        create_new=create_new,
    )


def get_word_document(
    target: str | None = None,
    open_path: str | None = None,
    create_new: bool = False,
) -> tuple[Any, Any]:
    """Return (Word.Application, Document) attached via ROT or active app."""
    return _get_office_document(
        app_key="word",
        coll_attr="Documents",
        active_attr="ActiveDocument",
        add_fn=lambda app: app.Documents.Add(),
        open_fn=lambda app, path: app.Documents.Open(path),
        target=target,
        open_path=open_path,
        create_new=create_new,
    )


def get_ppt_presentation(
    target: str | None = None,
    open_path: str | None = None,
    create_new: bool = False,
) -> tuple[Any, Any]:
    """Return (PowerPoint.Application, Presentation) attached via ROT or active app."""
    return _get_office_document(
        app_key="powerpoint",
        coll_attr="Presentations",
        active_attr="ActivePresentation",
        add_fn=lambda app: app.Presentations.Add(WithWindow=True),
        open_fn=lambda app, path: app.Presentations.Open(path, WithWindow=True),
        target=target,
        open_path=open_path,
        create_new=create_new,
    )


@contextmanager
def excel_batch_mode(app: Any, realtime: bool = True):
    """Manage Excel ScreenUpdating/Calculation/EnableEvents safely."""
    if realtime:
        try:
            com_retry(lambda: setattr(app, "ScreenUpdating", True))
        except Exception:
            pass
        yield
        return

    prev_screen = True
    prev_calc = -4105  # xlCalculationAutomatic
    prev_events = True
    try:
        prev_screen = bool(com_retry(lambda: app.ScreenUpdating))
        prev_calc = int(com_retry(lambda: app.Calculation))
        prev_events = bool(com_retry(lambda: app.EnableEvents))
        com_retry(lambda: setattr(app, "ScreenUpdating", False))
        com_retry(lambda: setattr(app, "EnableEvents", False))
        com_retry(lambda: setattr(app, "Calculation", -4135))  # xlCalculationManual
    except Exception:
        pass
    try:
        yield
    finally:
        for attr, val in (
            ("Calculation", prev_calc),
            ("EnableEvents", prev_events),
            ("ScreenUpdating", prev_screen),
        ):
            try:
                com_retry(lambda a=attr, v=val: setattr(app, a, v))
            except Exception:
                pass


def main() -> int:
    configure_utf8_stdio()
    parser = argparse.ArgumentParser(description="Inspect open Microsoft Office objects (Windows COM/ROT or macOS AppleScript).")
    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("list", help="List open Excel, Word, and PowerPoint files.")
    args = parser.parse_args()

    if args.command == "list":
        if IS_MACOS:
            import mac_osa
            print_json(mac_osa.list_office_objects())
            return 0
        if not IS_WINDOWS:
            print(f"Unsupported platform {sys.platform!r}. Supports Windows (win32) and macOS (darwin).", file=sys.stderr)
            return 1
        with com_context():
            print_json(list_rot_office_objects())
        return 0
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
