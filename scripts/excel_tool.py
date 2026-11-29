"""Realtime Microsoft Excel COM/ROT automation CLI."""

from __future__ import annotations

import argparse
import json
import os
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
)

ALIGN_MAP = {
    "left": -4131,    # xlLeft
    "center": -4108,  # xlCenter
    "right": -4152,   # xlRight
}

BORDER_EDGES = (7, 8, 9, 10, 11, 12)  # Left, Top, Bottom, Right, InsideV, InsideH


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
        used = com_retry(lambda: ws.UsedRange)
        max_rows = min(int(used.Rows.Count), args.max_rows)
        max_cols = min(int(used.Columns.Count), args.max_cols)
        top_left = used.Cells(1, 1)
        bottom_right = used.Cells(max_rows, max_cols)
        rng = ws.Range(top_left, bottom_right)

    addr = _range_address(rng)
    raw = com_retry(lambda: rng.Formula if args.formulas else rng.Value)
    return {
        "workbook": com_retry(lambda: str(wb.Name)),
        "sheet": com_retry(lambda: str(ws.Name)),
        "range": addr,
        "mode": "formulas" if args.formulas else "values",
        "data": _normalize_2d_values(raw),
    }


def cmd_write(app: Any, wb: Any, args: argparse.Namespace) -> dict[str, Any]:
    ws = _resolve_sheet(wb, args.sheet)
    rows = _load_json_payload(args.json, args.json_file)
    n_rows = len(rows)
    n_cols = len(rows[0])

    with excel_batch_mode(app, realtime=not args.fast):
        start_cell = com_retry(lambda: ws.Range(args.start))
        end_cell = ws.Cells(start_cell.Row + n_rows - 1, start_cell.Column + n_cols - 1)
        target_rng = ws.Range(start_cell, end_cell)
        payload = tuple(tuple(r) for r in rows)
        com_retry(lambda: setattr(target_rng, "Value", payload[0][0] if (n_rows == 1 and n_cols == 1) else payload))
        if not args.no_select:
            try:
                com_retry(lambda: ws.Activate())
                com_retry(lambda: target_rng.Select())
            except Exception:
                pass
        addr = _range_address(target_rng)

    return {
        "status": "ok",
        "workbook": com_retry(lambda: str(wb.Name)),
        "sheet": com_retry(lambda: str(ws.Name)),
        "written_range": addr,
        "rows": n_rows,
        "cols": n_cols,
    }


def cmd_formula(app: Any, wb: Any, args: argparse.Namespace) -> dict[str, Any]:
    ws = _resolve_sheet(wb, args.sheet)
    target_ref = args.range or args.cell
    if not target_ref:
        raise ValueError("Provide --cell or --range.")
    rng = com_retry(lambda: ws.Range(target_ref))
    com_retry(lambda: setattr(rng, "Formula", args.expr))
    try:
        com_retry(lambda: app.Calculate())
    except Exception:
        pass
    val = com_retry(lambda: rng.Value)
    return {
        "status": "ok",
        "sheet": com_retry(lambda: str(ws.Name)),
        "range": _range_address(rng),
        "formula": args.expr,
        "value": _normalize_2d_values(val) if isinstance(val, tuple) else val,
    }


def cmd_format(app: Any, wb: Any, args: argparse.Namespace) -> dict[str, Any]:
    ws = _resolve_sheet(wb, args.sheet)
    rng = com_retry(lambda: ws.Range(args.range))

    with excel_batch_mode(app, realtime=not args.fast):
        if args.bold:
            com_retry(lambda: setattr(rng.Font, "Bold", True))
        if args.italic:
            com_retry(lambda: setattr(rng.Font, "Italic", True))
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
            for edge in BORDER_EDGES:
                try:
                    border = rng.Borders(edge)
                    border.LineStyle = 1  # xlContinuous
                    border.Weight = 2     # xlThin
                except Exception:
                    pass
        if args.autofit:
            com_retry(lambda: rng.EntireColumn.AutoFit())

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

    p_formula = sub.add_parser("formula", help="Write an Excel formula to a cell or range.")
    p_formula.add_argument("--cell", help="Target cell e.g. C2.")
    p_formula.add_argument("--range", help="Target range e.g. C2:C10.")
    p_formula.add_argument("--expr", required=True, help="Formula string starting with '='.")

    p_fmt = sub.add_parser("format", help="Format a cell range realtime.")
    p_fmt.add_argument("--range", required=True, help="Range e.g. A1:D1.")
    p_fmt.add_argument("--bold", action="store_true")
    p_fmt.add_argument("--italic", action="store_true")
    p_fmt.add_argument("--font-name")
    p_fmt.add_argument("--font-size", type=float)
    p_fmt.add_argument("--font-color", help="Hex #RRGGBB.")
    p_fmt.add_argument("--fill-color", help="Hex #RRGGBB.")
    p_fmt.add_argument("--number-format")
    p_fmt.add_argument("--align", choices=tuple(ALIGN_MAP.keys()))
    p_fmt.add_argument("--borders", action="store_true")
    p_fmt.add_argument("--autofit", action="store_true")

    p_sheet = sub.add_parser("add-sheet", help="Add or activate a worksheet.")
    p_sheet.add_argument("--name", required=True)
    p_sheet.add_argument("--activate", action="store_true")
    p_sheet.add_argument("--if-exists", action="store_true", help="Reuse existing sheet instead of raising an error.")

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
        "save": cmd_save,
    }
    with com_context():
        app, wb = get_excel_workbook(
            target=args.workbook,
            open_path=args.open_path,
            create_new=args.new,
        )
        result = handlers[args.command](app, wb, args)
        print_json(result)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
