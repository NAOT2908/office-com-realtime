"""Shared Windows COM / Running Object Table (ROT) helpers for Microsoft Office."""

from __future__ import annotations

import argparse
from contextlib import contextmanager
import datetime as dt
import hashlib
import json
import os
import re
import shutil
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

APP_COLLECTIONS = {
    "excel": "Workbooks",
    "word": "Documents",
    "powerpoint": "Presentations",
}

DEFAULT_EXTENSIONS = {
    "excel": ".xlsx",
    "word": ".docx",
    "powerpoint": ".pptx",
}

# Excel's hidden personal macro workbook must never count as a "user" document.
_HIDDEN_DOC_NAMES = {"personal.xlsb", "personal.xls"}


class AmbiguousTargetError(LookupError):
    """Raised when a target name matches more than one open document."""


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


MATCH_EXACT_PATH = 4
MATCH_EXACT_NAME = 3
MATCH_NAME_NO_EXT = 2
MATCH_SUBSTRING = 1


def _match_score(name: str, full_name: str, target: str) -> int:
    """Score how well an open document matches a target (0 = no match).

    Exact path > exact file name > file name without extension > substring.
    Only the best score wins, and a tie at the best score is ambiguous.
    """
    t = target.strip()
    if not t:
        return 0
    tl = t.lower()
    nl = name.lower()
    fl = full_name.lower()
    if fl == tl or (os.path.isabs(t) and _normalize_path(full_name) == _normalize_path(t)):
        return MATCH_EXACT_PATH
    if nl == tl:
        return MATCH_EXACT_NAME
    if os.path.splitext(nl)[0] == tl:
        return MATCH_NAME_NO_EXT
    if tl in nl or tl in fl:
        return MATCH_SUBSTRING
    return 0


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


def _is_user_document(app_key: str, name: str, obj: Any) -> bool:
    """False for hidden helper documents (e.g. Excel PERSONAL.XLSB) that users never edit."""
    if name.lower() in _HIDDEN_DOC_NAMES:
        return False
    if app_key == "excel":
        try:
            windows = obj.Windows
            count = int(windows.Count)
            if count == 0:
                return False
            return any(bool(windows.Item(i).Visible) for i in range(1, count + 1))
        except Exception:
            return True
    return True


def _iter_candidates(app_key: str) -> Iterable[tuple[str, str, Any]]:
    """Yield unique (name, full_name, document) for every open document of an app (ROT + active app)."""
    seen: set[str] = set()
    for display_name, obj in _iter_rot_entries():
        if _classify_display_name(display_name) != app_key:
            continue
        try:
            name = com_retry(lambda: str(obj.Name))
            full_name = com_retry(lambda: str(obj.FullName)) or display_name
        except Exception:
            continue
        key = _doc_key(name, full_name)
        if key in seen:
            continue
        seen.add(key)
        yield name, full_name, obj

    app = _get_active_app(APP_PROGIDS[app_key])
    if app is None:
        return
    try:
        coll = getattr(app, APP_COLLECTIONS[app_key])
        count = com_retry(lambda: int(coll.Count))
    except Exception:
        return
    for idx in range(1, count + 1):
        try:
            item = coll.Item(idx)
            name = com_retry(lambda: str(item.Name))
            full_name = com_retry(lambda: str(item.FullName))
        except Exception:
            continue
        key = _doc_key(name, full_name)
        if key in seen:
            continue
        seen.add(key)
        yield name, full_name, item


def _select_by_target(app_key: str, target: str, min_score: int = MATCH_SUBSTRING) -> Any | None:
    """Return the single best-matching open document, None if nothing matches.

    Raises AmbiguousTargetError when several documents tie for the best score, so
    a vague target such as "Book" never silently edits the wrong file.
    """
    scored: list[tuple[int, str, str, Any]] = []
    for name, full_name, obj in _iter_candidates(app_key):
        score = _match_score(name, full_name, target)
        if score >= min_score:
            scored.append((score, name, full_name, obj))
    if not scored:
        return None
    best = max(s[0] for s in scored)
    top = [s for s in scored if s[0] == best]
    if len(top) > 1:
        names = ", ".join(repr(s[2]) for s in top)
        raise AmbiguousTargetError(
            f"Target {target!r} matches {len(top)} open {app_key} documents: {names}. "
            "Pass the exact file name or full path."
        )
    return top[0][3]


def _get_office_document(
    app_key: str,
    coll_attr: str,
    active_attr: str,
    add_fn: Callable[[Any], Any],
    open_fn: Callable[[Any, str], Any],
    target: str | None = None,
    open_path: str | None = None,
    create_new: bool = False,
    strict: bool = False,
) -> tuple[Any, Any]:
    """Resolve a target open document in ROT/active app, open a path, or create new.

    strict=True (used for every write): when no target is given and more than one
    user document is open, raise instead of guessing from the active window, because
    the user may switch windows while the agent is working.
    """
    prog_id = APP_PROGIDS[app_key]
    label = app_key.capitalize()

    if open_path:
        abs_path = os.path.abspath(open_path)
        if not os.path.exists(abs_path):
            raise FileNotFoundError(f"File not found: {abs_path}")
        existing = _select_by_target(app_key, abs_path, min_score=MATCH_EXACT_PATH)
        if existing is not None:
            return existing.Application, existing
        app, _ = _get_or_launch_app(app_key)
        doc = com_retry(lambda: open_fn(app, abs_path))
        return app, doc

    if create_new:
        app, _ = _get_or_launch_app(app_key)
        doc = com_retry(lambda: add_fn(app))
        return app, doc

    if target:
        doc = _select_by_target(app_key, target)
        if doc is not None:
            return doc.Application, doc
        raise LookupError(f"No open {label} document matching {target!r} was found in ROT or active {label}.")

    if strict:
        user_docs = [(n, f, o) for n, f, o in _iter_candidates(app_key) if _is_user_document(app_key, n, o)]
        if len(user_docs) == 1:
            doc = user_docs[0][2]
            return doc.Application, doc
        if len(user_docs) > 1:
            names = ", ".join(repr(n) for n, _, _ in user_docs)
            raise AmbiguousTargetError(
                f"{len(user_docs)} {label} documents are open ({names}). "
                "Pass the target document name explicitly for write operations."
            )

    app = _get_active_app(prog_id)
    if app is not None:
        active_doc = getattr(app, active_attr, None)
        if active_doc is not None:
            return app, active_doc
        coll = getattr(app, coll_attr)
        if com_retry(lambda: int(coll.Count)) > 0:
            return app, coll.Item(1)

    for _, _, doc in _iter_candidates(app_key):
        return doc.Application, doc

    raise LookupError(f"No open {label} document found. Open one first, or pass --open <path> / --new.")


def _backup_dir() -> str:
    return os.environ.get("OFFICE_RT_BACKUP_DIR") or os.path.join(
        os.path.expanduser("~"), ".office-com-realtime", "backups"
    )


def _env_int(name: str, default: int) -> int:
    try:
        return int(os.environ.get(name, default))
    except ValueError:
        return default


def backup_document(app_key: str, doc: Any, force: bool = False) -> dict[str, Any] | None:
    """Save a copy of an open document before the agent edits it (COM edits clear Undo).

    The live document is never re-pointed or modified. Backups are throttled to one per
    document every OFFICE_RT_BACKUP_INTERVAL seconds (default 600) and only the newest
    OFFICE_RT_BACKUP_KEEP (default 20) per document are kept. Set OFFICE_RT_BACKUP=off
    to disable. Returns None when disabled.
    """
    if os.environ.get("OFFICE_RT_BACKUP", "on").strip().lower() in ("0", "off", "false", "no"):
        return None

    name = com_retry(lambda: str(doc.Name))
    full_name = com_retry(lambda: str(doc.FullName))
    stem, ext = os.path.splitext(name)
    if ext.lower() not in OFFICE_EXTENSIONS[app_key]:
        stem, ext = name, DEFAULT_EXTENSIONS[app_key]
    tag = hashlib.sha1(_doc_key(name, full_name).encode("utf-8")).hexdigest()[:8]
    safe_stem = re.sub(r"[^\w\-. ]", "_", stem)[:60] or "document"
    prefix = f"{safe_stem}__{tag}__"

    bdir = _backup_dir()
    os.makedirs(bdir, exist_ok=True)
    existing = sorted(
        (os.path.join(bdir, f) for f in os.listdir(bdir) if f.startswith(prefix)),
        key=os.path.getmtime,
    )
    interval = _env_int("OFFICE_RT_BACKUP_INTERVAL", 600)
    if not force and existing and time.time() - os.path.getmtime(existing[-1]) < interval:
        return {"status": "recent_backup_exists", "path": existing[-1]}

    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    path = os.path.join(bdir, f"{prefix}{stamp}{ext.lower()}")
    n = 1
    while os.path.exists(path) or os.path.exists(os.path.splitext(path)[0] + ".docx"):
        path = os.path.join(bdir, f"{prefix}{stamp}-{n}{ext.lower()}")
        n += 1

    if app_key in ("excel", "powerpoint"):
        com_retry(lambda: doc.SaveCopyAs(path))
        method = "SaveCopyAs"
    else:
        # Word has no SaveCopyAs. Copy the file when disk matches the document,
        # otherwise export the whole body (unsaved edits included) as .docx.
        method = ""
        if os.path.isabs(full_name) and os.path.isfile(full_name):
            try:
                if bool(com_retry(lambda: doc.Saved)):
                    shutil.copy2(full_name, path)
                    method = "file_copy"
            except Exception:
                method = ""
        if not method:
            path = os.path.splitext(path)[0] + ".docx"
            com_retry(lambda: doc.Content.ExportFragment(path, 16))  # wdFormatDocumentDefault
            method = "ExportFragment (body only; headers/footers not included)"

    keep = max(1, _env_int("OFFICE_RT_BACKUP_KEEP", 20))
    existing.append(path)
    for old in existing[:-keep]:
        try:
            os.remove(old)
        except OSError:
            pass
    return {"status": "created", "path": path, "method": method}


def safe_backup(app_key: str, doc: Any, force: bool = False) -> dict[str, Any] | None:
    """backup_document() that reports failures instead of raising, so an edit is never blocked silently."""
    try:
        return backup_document(app_key, doc, force=force)
    except Exception as exc:  # noqa: BLE001
        return {"status": "failed", "error": str(exc)}


def get_excel_workbook(
    target: str | None = None,
    open_path: str | None = None,
    create_new: bool = False,
    strict: bool = False,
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
        strict=strict,
    )


def get_word_document(
    target: str | None = None,
    open_path: str | None = None,
    create_new: bool = False,
    strict: bool = False,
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
        strict=strict,
    )


def get_ppt_presentation(
    target: str | None = None,
    open_path: str | None = None,
    create_new: bool = False,
    strict: bool = False,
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
        strict=strict,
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
