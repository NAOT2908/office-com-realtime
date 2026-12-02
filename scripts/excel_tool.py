"""Realtime Microsoft Excel COM/ROT automation CLI."""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from typing import Any

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from com_rot import (  # noqa: E402
    com_context,
    com_retry,
    configure_utf8_stdio,
    excel_batch_mode,
    get_excel_workbook,
    print_json,
    rgb_to_ole,
    safe_backup,
)

ALIGN_MAP = {
    "left": -4131,    # xlLeft
    "center": -4108,  # xlCenter
    "right": -4152,   # xlRight
}

BORDER_EDGES = (7, 8, 9, 10, 11, 12)  # Left, Top, Bottom, Right, InsideV, InsideH

# Commands that change the workbook: they require an unambiguous target and take a backup first.
MUTATING_COMMANDS = {
    "write",
    "formula",
    "format",
    "add-sheet",
    "insert-image",
    "insert-rows",
    "delete-rows",
    "insert-columns",
    "delete-columns",
    "add-comment",
    "add-hyperlink",
}

PT_PER_CM = 28.3464567

# excel_write returns the overwritten cells (as formulas) when the range is at most this big.
PREVIOUS_VALUES_CELL_LIMIT = 2000

DISP_E_UNKNOWNNAME = -2147352570
DISP_E_MEMBERNOTFOUND = -2147352573

_RISKY_PATTERNS = (
    (re.compile(r"^0\d+$"), "leading zero will be dropped (Excel converts it to a number)"),
    (re.compile(r"^\d{16,}$"), "more than 15 digits: Excel keeps only 15 significant digits"),
    (re.compile(r"^\d{1,4}[/\-.]\d{1,2}([/\-.]\d{1,4})?$"), "may be auto-converted to a date"),
)


def _col_index(letters: str) -> int:
    letters = letters.strip().upper()
    if not letters.isalpha():
        raise ValueError(f"Invalid column letter: {letters!r}")
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - 64)
    return idx


def _col_letter(idx: int) -> str:
    out = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        out = chr(65 + rem) + out
    return out


def _parse_col_spec(col_spec: str) -> int:
    s = col_spec.strip()
    if s.isdigit():
        idx = int(s)
        if idx < 1:
            raise ValueError(f"Column index must be >= 1 (got {idx}).")
        return idx
    return _col_index(s)


def _parse_text_columns(spec: str | None) -> set[int]:
    if not spec:
        return set()
    return {_col_index(p) for p in spec.split(",") if p.strip()}


def _to_text(value: Any) -> Any:
    if value is None or isinstance(value, str):
        return value
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _is_unknown_member(exc: Exception) -> bool:
    if isinstance(exc, AttributeError):
        return True
    return getattr(exc, "hresult", None) in (DISP_E_UNKNOWNNAME, DISP_E_MEMBERNOTFOUND)


def _get_formulas(rng: Any) -> Any:
    """Read Formula2 (dynamic-array aware) and fall back to Formula on older Excel."""
    try:
        return com_retry(lambda: rng.Formula2)
    except Exception as exc:  # noqa: BLE001
        if not _is_unknown_member(exc):
            raise
        return com_retry(lambda: rng.Formula)


def _resolve_sheet(wb: Any, sheet_name: str | None) -> Any:
    if not sheet_name:
        return com_retry(lambda: wb.ActiveSheet)
    return com_retry(lambda: wb.Worksheets(sheet_name))


def _range_address(rng: Any) -> str:
    return com_retry(lambda: str(rng.Address)).replace("$", "")


def _normalize_2d_values(raw: Any) -> list[list[Any]]:
    if raw is None:
        return []
    if not isinstance(raw, tuple):
        return [[raw]]
    rows: list[list[Any]] = []
    for row in raw:
        if isinstance(row, tuple):
            rows.append(list(row))
        else:
            rows.append([row])
    return rows


def _load_json_payload(json_str: str | None, json_file: str | None) -> list[list[Any]]:
    if json_file:
        with open(json_file, "r", encoding="utf-8") as fh:
            data = json.load(fh)
    elif json_str is not None:
        data = json.loads(json_str)
    else:
        raise ValueError("Provide either --json or --json-file.")

    if not isinstance(data, list) or not data:
        raise ValueError("JSON payload must be a non-empty 2D list of rows.")
    if not all(isinstance(r, list) for r in data):
        raise ValueError("Each row in the JSON payload must be a list.")
    width = max(len(r) for r in data)
    return [r + [None] * (width - len(r)) for r in data]


def cmd_inspect(app: Any, wb: Any, args: argparse.Namespace) -> dict[str, Any]:
    sheets_info: list[dict[str, Any]] = []
    count = com_retry(lambda: int(wb.Worksheets.Count))
    for idx in range(1, count + 1):
        ws = wb.Worksheets(idx)
        used = ws.UsedRange
        sheets_info.append(
            {
                "index": idx,
                "name": com_retry(lambda: str(ws.Name)),
                "used_range": _range_address(used),
                "rows": com_retry(lambda: int(used.Rows.Count)),
                "cols": com_retry(lambda: int(used.Columns.Count)),
            }
        )
    selection_addr = None
    try:
        selection_addr = _range_address(app.Selection)
    except Exception:
        pass
    return {
        "workbook": com_retry(lambda: str(wb.Name)),
        "full_name": com_retry(lambda: str(wb.FullName)),
        "active_sheet": com_retry(lambda: str(wb.ActiveSheet.Name)),
        "active_selection": selection_addr,
        "sheets": sheets_info,
    }


def cmd_read(app: Any, wb: Any, args: argparse.Namespace) -> dict[str, Any]:
    ws = _resolve_sheet(wb, args.sheet)
    if args.range:
        rng = com_retry(lambda: ws.Range(args.range))
    else:
        rng = com_retry(lambda: ws.UsedRange)

    total_rows = com_retry(lambda: int(rng.Rows.Count))
    total_cols = com_retry(lambda: int(rng.Columns.Count))
    single_area = com_retry(lambda: int(rng.Areas.Count)) == 1
    truncated = single_area and (total_rows > args.max_rows or total_cols > args.max_cols)
    if truncated:
        rng = ws.Range(rng.Cells(1, 1), rng.Cells(min(total_rows, args.max_rows), min(total_cols, args.max_cols)))

    addr = _range_address(rng)
    raw = _get_formulas(rng) if args.formulas else com_retry(lambda: rng.Value)
    result: dict[str, Any] = {
        "workbook": com_retry(lambda: str(wb.Name)),
        "sheet": com_retry(lambda: str(ws.Name)),
        "range": addr,
        "mode": "formulas" if args.formulas else "values",
        "truncated": truncated,
        "data": _normalize_2d_values(raw),
    }
    if truncated:
        result["total_rows"] = total_rows
        result["total_cols"] = total_cols
        result["hint"] = "Data was cut to max_rows/max_cols. Read the rest with an explicit range."
    return result


def _scan_risky_values(
    rows: list[list[Any]], r1: int, c1: int, text_cols: set[int], as_text: bool
) -> list[str]:
    """Warn about strings Excel will silently convert when written as Value."""
    if as_text:
        return []
    warnings: list[str] = []
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            col = c1 + j
            if col in text_cols or not isinstance(val, str):
                continue
            for pattern, reason in _RISKY_PATTERNS:
                if pattern.match(val.strip()):
                    warnings.append(f"{_col_letter(col)}{r1 + i} {val!r}: {reason}")
                    break
            if len(warnings) >= 10:
                warnings.append("... more risky values omitted. Use as_text or text_columns for code/ID columns.")
                return warnings
    return warnings


def cmd_write(app: Any, wb: Any, args: argparse.Namespace) -> dict[str, Any]:
    ws = _resolve_sheet(wb, args.sheet)
    rows = _load_json_payload(args.json, args.json_file)
    n_rows = len(rows)
    n_cols = len(rows[0])
    as_text = bool(getattr(args, "as_text", False))
    text_cols = _parse_text_columns(getattr(args, "text_columns", None))

    start_cell = com_retry(lambda: ws.Range(args.start))
    r1 = com_retry(lambda: int(start_cell.Row))
    c1 = com_retry(lambda: int(start_cell.Column))
    target_rng = ws.Range(start_cell, ws.Cells(r1 + n_rows - 1, c1 + n_cols - 1))

    if as_text or text_cols:
        rows = [
            [_to_text(v) if (as_text or c1 + j in text_cols) else v for j, v in enumerate(row)]
            for row in rows
        ]
    warnings = _scan_risky_values(rows, r1, c1, text_cols, as_text)

    previous = None
    if n_rows * n_cols <= PREVIOUS_VALUES_CELL_LIMIT:
        try:
            previous = _normalize_2d_values(_get_formulas(target_rng))
        except Exception:
            previous = None

    with excel_batch_mode(app, realtime=not args.fast):
        if as_text:
            com_retry(lambda: setattr(target_rng, "NumberFormat", "@"))
        else:
            for col in sorted(c for c in text_cols if c1 <= c < c1 + n_cols):
                col_rng = ws.Range(ws.Cells(r1, col), ws.Cells(r1 + n_rows - 1, col))
                com_retry(lambda r=col_rng: setattr(r, "NumberFormat", "@"))
        payload = tuple(tuple(r) for r in rows)
        com_retry(lambda: setattr(target_rng, "Value", payload[0][0] if (n_rows == 1 and n_cols == 1) else payload))
        if not args.no_select:
            try:
                com_retry(lambda: ws.Activate())
                com_retry(lambda: target_rng.Select())
            except Exception:
                pass
        addr = _range_address(target_rng)

    result: dict[str, Any] = {
        "status": "ok",
        "workbook": com_retry(lambda: str(wb.Name)),
        "sheet": com_retry(lambda: str(ws.Name)),
        "written_range": addr,
        "rows": n_rows,
        "cols": n_cols,
    }
    if warnings:
        result["warnings"] = warnings
    if previous is not None:
        result["previous"] = previous
        result["previous_hint"] = "To undo, write 'previous' back to written_range (Excel Undo does not cover COM edits)."
    else:
        result["previous"] = None
        result["previous_hint"] = f"Range larger than {PREVIOUS_VALUES_CELL_LIMIT} cells; use the backup file to undo."
    return result


def cmd_formula(app: Any, wb: Any, args: argparse.Namespace) -> dict[str, Any]:
    ws = _resolve_sheet(wb, args.sheet)
    target_ref = args.range or args.cell
    if not target_ref:
        raise ValueError("Provide --cell or --range.")
    rng = com_retry(lambda: ws.Range(target_ref))

    # Formula2 keeps dynamic-array semantics (FILTER/UNIQUE/SORT spill).
    # Plain .Formula adds implicit intersection '@' and returns a single value.
    prop = "Formula2"
    try:
        com_retry(lambda: setattr(rng, "Formula2", args.expr))
    except Exception as exc:  # noqa: BLE001
        if not _is_unknown_member(exc):
            raise
        prop = "Formula"
        com_retry(lambda: setattr(rng, "Formula", args.expr))
    try:
        com_retry(lambda: app.Calculate())
    except Exception:
        pass
    val = com_retry(lambda: rng.Value)
    result: dict[str, Any] = {
        "status": "ok",
        "sheet": com_retry(lambda: str(ws.Name)),
        "range": _range_address(rng),
        "formula": args.expr,
        "property": prop,
        "value": _normalize_2d_values(val) if isinstance(val, tuple) else val,
    }
    try:
        first = rng.Cells(1, 1)
        if bool(first.HasSpill):
            result["spill_range"] = _range_address(first.SpillingToRange)
    except Exception:
        pass
    return result


def _apply_freeze(app: Any, wb: Any, ws: Any, freeze_cell: str) -> None:
    """Freeze panes at freeze_cell, then restore the user's sheet, selection and scroll."""
    prev_sheet = com_retry(lambda: wb.ActiveSheet)
    prev_sel = None
    try:
        prev_sel = app.Selection
        _ = prev_sel.Address  # only restore when the selection is a Range
    except Exception:
        prev_sel = None

    com_retry(lambda: wb.Activate())
    com_retry(lambda: ws.Activate())
    win = app.ActiveWindow
    prev_scroll = (int(win.ScrollRow), int(win.ScrollColumn))
    if bool(win.FreezePanes):
        win.FreezePanes = False
    # FreezePanes is relative to the visible top-left cell, so scroll home first.
    win.ScrollRow = 1
    win.ScrollColumn = 1
    com_retry(lambda: ws.Range(freeze_cell).Select())
    win.FreezePanes = True

    try:
        com_retry(lambda: prev_sheet.Activate())
        if prev_sel is not None and str(prev_sel.Worksheet.Name) == str(prev_sheet.Name):
            prev_sel.Select()
        win.ScrollRow = max(prev_scroll[0], 1)
        win.ScrollColumn = max(prev_scroll[1], 1)
    except Exception:
        pass


def cmd_format(app: Any, wb: Any, args: argparse.Namespace) -> dict[str, Any]:
    ws = _resolve_sheet(wb, args.sheet)
    rng = com_retry(lambda: ws.Range(args.range))
    bold = getattr(args, "bold", None)
    italic = getattr(args, "italic", None)
    border_color = getattr(args, "border_color", None)
    row_height = getattr(args, "row_height", None) or 0
    autofit_padding = getattr(args, "autofit_padding", None) or 0
    autofilter = bool(getattr(args, "autofilter", False))
    freeze_cell = getattr(args, "freeze_cell", None)

    with excel_batch_mode(app, realtime=not args.fast):
        # None = leave unchanged, True/False = set (so bold can also be removed).
        if bold is not None:
            com_retry(lambda: setattr(rng.Font, "Bold", bool(bold)))
        if italic is not None:
            com_retry(lambda: setattr(rng.Font, "Italic", bool(italic)))
        if args.font_name:
            com_retry(lambda: setattr(rng.Font, "Name", args.font_name))
        if args.font_size:
            com_retry(lambda: setattr(rng.Font, "Size", args.font_size))
        if args.font_color:
            com_retry(lambda: setattr(rng.Font, "Color", rgb_to_ole(args.font_color)))
        if args.fill_color:
            com_retry(lambda: setattr(rng.Interior, "Color", rgb_to_ole(args.fill_color)))
        if args.number_format:
            com_retry(lambda: setattr(rng, "NumberFormat", args.number_format))
        if args.align:
            com_retry(lambda: setattr(rng, "HorizontalAlignment", ALIGN_MAP[args.align]))
        if args.borders:
            ole_border = rgb_to_ole(border_color) if border_color else None
            for edge in BORDER_EDGES:
                try:
                    border = rng.Borders(edge)
                    border.LineStyle = 1  # xlContinuous
                    border.Weight = 2     # xlThin
                    if ole_border is not None:
                        border.Color = ole_border
                except Exception:
                    pass
        if args.autofit:
            com_retry(lambda: rng.EntireColumn.AutoFit())
            if autofit_padding > 0:
                for col_idx in range(1, int(rng.Columns.Count) + 1):
                    col = rng.Columns(col_idx)
                    col.ColumnWidth = float(col.ColumnWidth) + autofit_padding
        if row_height > 0:
            com_retry(lambda: setattr(rng.Rows, "RowHeight", row_height))
        if autofilter:
            try:
                if not bool(ws.AutoFilterMode):  # AutoFilter() toggles, so only call it when off
                    rng.AutoFilter()
            except Exception:
                pass

    if freeze_cell:
        _apply_freeze(app, wb, ws, freeze_cell)

    return {
        "status": "ok",
        "sheet": com_retry(lambda: str(ws.Name)),
        "range": _range_address(rng),
    }


def cmd_add_sheet(app: Any, wb: Any, args: argparse.Namespace) -> dict[str, Any]:
    existing = None
    for idx in range(1, com_retry(lambda: int(wb.Worksheets.Count)) + 1):
        ws = wb.Worksheets(idx)
        if str(ws.Name).lower() == args.name.lower():
            existing = ws
            break

    if existing is not None:
        if not args.if_exists:
            raise ValueError(f"Worksheet {args.name!r} already exists.")
        ws = existing
    else:
        last_ws = wb.Worksheets(wb.Worksheets.Count)
        ws = com_retry(lambda: wb.Worksheets.Add(After=last_ws))
        com_retry(lambda: setattr(ws, "Name", args.name))

    if args.activate or existing is None:
        com_retry(lambda: ws.Activate())

    return {
        "status": "ok",
        "workbook": com_retry(lambda: str(wb.Name)),
        "sheet": com_retry(lambda: str(ws.Name)),
        "created": existing is None,
    }


def cmd_insert_image(app: Any, wb: Any, args: argparse.Namespace) -> dict[str, Any]:
    abs_path = os.path.abspath(args.image_path)
    if not os.path.isfile(abs_path):
        raise FileNotFoundError(f"Image file not found: {abs_path}")

    ws = _resolve_sheet(wb, args.sheet)
    cell_addr = args.cell or "A1"
    rng = com_retry(lambda: ws.Range(cell_addr))
    left = com_retry(lambda: float(rng.Left))
    top = com_retry(lambda: float(rng.Top))

    width_cm = float(getattr(args, "width_cm", 0) or 0)
    height_cm = float(getattr(args, "height_cm", 0) or 0)

    sh = com_retry(lambda: ws.Shapes.AddPicture(abs_path, False, True, left, top, -1, -1))
    if width_cm > 0 and height_cm > 0:
        com_retry(lambda: setattr(sh, "LockAspectRatio", False))
        com_retry(lambda: setattr(sh, "Width", width_cm * PT_PER_CM))
        com_retry(lambda: setattr(sh, "Height", height_cm * PT_PER_CM))
    elif width_cm > 0:
        com_retry(lambda: setattr(sh, "LockAspectRatio", True))
        com_retry(lambda: setattr(sh, "Width", width_cm * PT_PER_CM))
    elif height_cm > 0:
        com_retry(lambda: setattr(sh, "LockAspectRatio", True))
        com_retry(lambda: setattr(sh, "Height", height_cm * PT_PER_CM))

    return {
        "status": "ok",
        "workbook": com_retry(lambda: str(wb.Name)),
        "sheet": com_retry(lambda: str(ws.Name)),
        "shape": com_retry(lambda: str(sh.Name)),
        "cell": cell_addr,
        "width_pt": com_retry(lambda: float(sh.Width)),
        "height_pt": com_retry(lambda: float(sh.Height)),
    }


def cmd_insert_rows(app: Any, wb: Any, args: argparse.Namespace) -> dict[str, Any]:
    if args.row < 1 or args.count < 1:
        raise ValueError("row and count must both be >= 1.")
    ws = _resolve_sheet(wb, args.sheet)
    end_row = args.row + args.count - 1
    com_retry(lambda: ws.Rows(f"{args.row}:{end_row}").Insert(Shift=-4121))  # xlDown
    return {
        "status": "ok",
        "workbook": com_retry(lambda: str(wb.Name)),
        "sheet": com_retry(lambda: str(ws.Name)),
        "inserted_at": args.row,
        "count": args.count,
    }


def cmd_delete_rows(app: Any, wb: Any, args: argparse.Namespace) -> dict[str, Any]:
    if args.row < 1 or args.count < 1:
        raise ValueError("row and count must both be >= 1.")
    ws = _resolve_sheet(wb, args.sheet)
    end_row = args.row + args.count - 1
    com_retry(lambda: ws.Rows(f"{args.row}:{end_row}").Delete(Shift=-4162))  # xlUp
    return {
        "status": "ok",
        "workbook": com_retry(lambda: str(wb.Name)),
        "sheet": com_retry(lambda: str(ws.Name)),
        "deleted_from": args.row,
        "count": args.count,
    }


def cmd_insert_columns(app: Any, wb: Any, args: argparse.Namespace) -> dict[str, Any]:
    if args.count < 1:
        raise ValueError("count must be >= 1.")
    c1 = _parse_col_spec(args.col)
    c2 = c1 + args.count - 1
    l1, l2 = _col_letter(c1), _col_letter(c2)
    ws = _resolve_sheet(wb, args.sheet)
    com_retry(lambda: ws.Columns(f"{l1}:{l2}").Insert(Shift=-4161))  # xlToRight
    return {
        "status": "ok",
        "workbook": com_retry(lambda: str(wb.Name)),
        "sheet": com_retry(lambda: str(ws.Name)),
        "inserted_at": l1,
        "count": args.count,
    }


def cmd_delete_columns(app: Any, wb: Any, args: argparse.Namespace) -> dict[str, Any]:
    if args.count < 1:
        raise ValueError("count must be >= 1.")
    c1 = _parse_col_spec(args.col)
    c2 = c1 + args.count - 1
    l1, l2 = _col_letter(c1), _col_letter(c2)
    ws = _resolve_sheet(wb, args.sheet)
    com_retry(lambda: ws.Columns(f"{l1}:{l2}").Delete(Shift=-4159))  # xlToLeft
    return {
        "status": "ok",
        "workbook": com_retry(lambda: str(wb.Name)),
        "sheet": com_retry(lambda: str(ws.Name)),
        "deleted_from": l1,
        "count": args.count,
    }


def cmd_add_comment(app: Any, wb: Any, args: argparse.Namespace) -> dict[str, Any]:
    ws = _resolve_sheet(wb, args.sheet)
    rng = com_retry(lambda: ws.Range(args.cell))
    try:
        com_retry(lambda: rng.ClearComments())
    except Exception:
        pass
    com_retry(lambda: rng.AddComment(args.text))
    return {
        "status": "ok",
        "workbook": com_retry(lambda: str(wb.Name)),
        "sheet": com_retry(lambda: str(ws.Name)),
        "cell": args.cell,
        "text": args.text,
    }


def cmd_add_hyperlink(app: Any, wb: Any, args: argparse.Namespace) -> dict[str, Any]:
    ws = _resolve_sheet(wb, args.sheet)
    rng = com_retry(lambda: ws.Range(args.cell))
    display = args.display_text or args.url
    com_retry(lambda: ws.Hyperlinks.Add(Anchor=rng, Address=args.url, TextToDisplay=display))
    return {
        "status": "ok",
        "workbook": com_retry(lambda: str(wb.Name)),
        "sheet": com_retry(lambda: str(ws.Name)),
        "cell": args.cell,
        "url": args.url,
        "display_text": display,
    }


def cmd_save(app: Any, wb: Any, args: argparse.Namespace) -> dict[str, Any]:
    if args.save_as:
        abs_path = os.path.abspath(args.save_as)
        os.makedirs(os.path.dirname(abs_path), exist_ok=True)
        com_retry(lambda: wb.SaveAs(abs_path))
    else:
        com_retry(lambda: wb.Save())
    return {
        "status": "ok",
        "workbook": com_retry(lambda: str(wb.Name)),
        "full_name": com_retry(lambda: str(wb.FullName)),
    }


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Realtime Excel COM/ROT automation CLI.")
    parser.add_argument("--workbook", help="Name or path substring of an open workbook.")
    parser.add_argument("--open", dest="open_path", help="Open a workbook file in Excel.")
    parser.add_argument("--new", action="store_true", help="Create a new visible workbook.")
    parser.add_argument("--sheet", help="Target worksheet name (defaults to ActiveSheet).")
    parser.add_argument("--fast", action="store_true", help="Temporarily disable ScreenUpdating/AutoCalc during operation.")

    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("inspect", help="Inspect workbook sheets and selection.")

    p_read = sub.add_parser("read", help="Read cell values or formulas.")
    p_read.add_argument("--range", help="Excel range e.g. A1:F20 (defaults to UsedRange).")
    p_read.add_argument("--formulas", action="store_true", help="Return formulas instead of values.")
    p_read.add_argument("--max-rows", type=int, default=200)
    p_read.add_argument("--max-cols", type=int, default=50)

    p_write = sub.add_parser("write", help="Write a 2D JSON array starting at a cell.")
    p_write.add_argument("--start", default="A1", help="Top-left cell e.g. A1.")
    p_write.add_argument("--json", help="2D JSON array string.")
    p_write.add_argument("--json-file", help="Path to JSON file containing 2D array.")
    p_write.add_argument("--no-select", action="store_true", help="Do not select written range.")
    p_write.add_argument("--as-text", action="store_true", help="Write every cell as text (NumberFormat '@').")
    p_write.add_argument("--text-columns", help="Sheet column letters to keep as text, e.g. 'A,D' (codes, barcodes, IDs).")

    p_formula = sub.add_parser("formula", help="Write an Excel formula to a cell or range.")
    p_formula.add_argument("--cell", help="Target cell e.g. C2.")
    p_formula.add_argument("--range", help="Target range e.g. C2:C10.")
    p_formula.add_argument("--expr", required=True, help="Formula string starting with '='.")

    p_fmt = sub.add_parser("format", help="Format a cell range realtime.")
    p_fmt.add_argument("--range", required=True, help="Range e.g. A1:D1.")
    p_fmt.add_argument("--bold", action=argparse.BooleanOptionalAction, default=None, help="--bold / --no-bold")
    p_fmt.add_argument("--italic", action=argparse.BooleanOptionalAction, default=None, help="--italic / --no-italic")
    p_fmt.add_argument("--font-name")
    p_fmt.add_argument("--font-size", type=float)
    p_fmt.add_argument("--font-color", help="Hex #RRGGBB.")
    p_fmt.add_argument("--fill-color", help="Hex #RRGGBB.")
    p_fmt.add_argument("--number-format")
    p_fmt.add_argument("--align", choices=tuple(ALIGN_MAP.keys()))
    p_fmt.add_argument("--borders", action="store_true")
    p_fmt.add_argument("--autofit", action="store_true")
    p_fmt.add_argument("--autofit-padding", type=float, default=0, help="Extra column width added after AutoFit.")
    p_fmt.add_argument("--border-color", help="Hex #RRGGBB for --borders.")
    p_fmt.add_argument("--row-height", type=float, default=0)
    p_fmt.add_argument("--autofilter", action="store_true")
    p_fmt.add_argument("--freeze-cell", help="Freeze panes above/left of this cell, e.g. A2.")

    p_sheet = sub.add_parser("add-sheet", help="Add or activate a worksheet.")
    p_sheet.add_argument("--name", required=True)
    p_sheet.add_argument("--activate", action="store_true")
    p_sheet.add_argument("--if-exists", action="store_true", help="Reuse existing sheet instead of raising an error.")

    p_eimg = sub.add_parser("insert-image", help="Insert an image anchored at a cell.")
    p_eimg.add_argument("--image-path", required=True)
    p_eimg.add_argument("--cell", default="A1")
    p_eimg.add_argument("--width-cm", type=float, default=0.0)
    p_eimg.add_argument("--height-cm", type=float, default=0.0)

    p_ir = sub.add_parser("insert-rows", help="Insert blank rows at a 1-based row index.")
    p_ir.add_argument("--row", type=int, required=True)
    p_ir.add_argument("--count", type=int, default=1)

    p_dr = sub.add_parser("delete-rows", help="Delete rows starting at a 1-based row index.")
    p_dr.add_argument("--row", type=int, required=True)
    p_dr.add_argument("--count", type=int, default=1)

    p_ic = sub.add_parser("insert-columns", help="Insert blank columns at a column letter or 1-based index.")
    p_ic.add_argument("--col", required=True)
    p_ic.add_argument("--count", type=int, default=1)

    p_dc = sub.add_parser("delete-columns", help="Delete columns starting at a column letter or 1-based index.")
    p_dc.add_argument("--col", required=True)
    p_dc.add_argument("--count", type=int, default=1)

    p_cmt = sub.add_parser("add-comment", help="Add or replace a cell note/comment.")
    p_cmt.add_argument("--cell", required=True)
    p_cmt.add_argument("--text", required=True)

    p_lnk = sub.add_parser("add-hyperlink", help="Add a hyperlink to a cell.")
    p_lnk.add_argument("--cell", required=True)
    p_lnk.add_argument("--url", required=True)
    p_lnk.add_argument("--display-text")

    p_save = sub.add_parser("save", help="Save or SaveAs the workbook.")
    p_save.add_argument("--as", dest="save_as", help="Target path for SaveAs.")

    return parser


def main() -> int:
    configure_utf8_stdio()
    args = build_parser().parse_args()
    if sys.platform == "darwin":
        import mac_osa

        mac_handlers = {
            "inspect": mac_osa.excel_inspect,
            "read": mac_osa.excel_read,
            "write": mac_osa.excel_write,
            "formula": mac_osa.excel_formula,
            "format": mac_osa.excel_format,
            "add-sheet": mac_osa.excel_add_sheet,
            "save": mac_osa.excel_save,
        }
        print_json(mac_handlers[args.command](args))
        return 0
    if sys.platform != "win32":
        print(f"Unsupported platform {sys.platform!r}. Supports Windows (win32) and macOS (darwin).", file=sys.stderr)
        return 1

    handlers = {
        "inspect": cmd_inspect,
        "read": cmd_read,
        "write": cmd_write,
        "formula": cmd_formula,
        "format": cmd_format,
        "add-sheet": cmd_add_sheet,
        "insert-image": cmd_insert_image,
        "insert-rows": cmd_insert_rows,
        "delete-rows": cmd_delete_rows,
        "insert-columns": cmd_insert_columns,
        "delete-columns": cmd_delete_columns,
        "add-comment": cmd_add_comment,
        "add-hyperlink": cmd_add_hyperlink,
        "save": cmd_save,
    }
    mutating = args.command in MUTATING_COMMANDS
    with com_context():
        app, wb = get_excel_workbook(
            target=args.workbook,
            open_path=args.open_path,
            create_new=args.new,
            strict=mutating or args.command == "save",
        )
        backup = safe_backup("excel", wb) if mutating and not args.new else None
        result = handlers[args.command](app, wb, args)
        if backup:
            result["backup"] = backup
        print_json(result)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
