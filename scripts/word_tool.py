"""Realtime Microsoft Word COM/ROT automation CLI."""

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
    get_word_document,
    print_json,
    safe_backup,
    rgb_to_ole,
)


def _clean_word_text(text: str) -> str:
    return text.replace("\r\x07", "").replace("\x07", "").rstrip("\r\n")


def _load_table_rows(json_str: str | None, json_file: str | None) -> list[list[Any]]:
    if json_file:
        with open(json_file, "r", encoding="utf-8") as fh:
            data = json.load(fh)
    elif json_str is not None:
        data = json.loads(json_str)
    else:
        raise ValueError("Provide either --json or --json-file.")

    if not isinstance(data, list) or not data or not all(isinstance(r, list) for r in data):
        raise ValueError("JSON payload must be a non-empty 2D list of rows.")
    width = max(len(r) for r in data)
    return [r + [""] * (width - len(r)) for r in data]


def cmd_inspect(app: Any, doc: Any, args: argparse.Namespace) -> dict[str, Any]:
    return {
        "document": com_retry(lambda: str(doc.Name)),
        "full_name": com_retry(lambda: str(doc.FullName)),
        "paragraphs": com_retry(lambda: int(doc.Paragraphs.Count)),
        "tables": com_retry(lambda: int(doc.Tables.Count)),
        "sections": com_retry(lambda: int(doc.Sections.Count)),
        "words": com_retry(lambda: int(doc.Words.Count)),
    }


def cmd_read(app: Any, doc: Any, args: argparse.Namespace) -> dict[str, Any]:
    para_count = com_retry(lambda: int(doc.Paragraphs.Count))
    limit = min(para_count, args.max_paragraphs)
    paragraphs: list[dict[str, Any]] = []
    for idx in range(1, limit + 1):
        p = doc.Paragraphs(idx)
        text = _clean_word_text(com_retry(lambda: str(p.Range.Text)))
        style_name = ""
        try:
            style_name = str(p.Style.NameLocal)
        except Exception:
            pass
        paragraphs.append({"index": idx, "style": style_name, "text": text})

    tables_summary: list[dict[str, Any]] = []
    table_count = com_retry(lambda: int(doc.Tables.Count))
    for t_idx in range(1, table_count + 1):
        tbl = doc.Tables(t_idx)
        n_rows = com_retry(lambda: int(tbl.Rows.Count))
        n_cols = com_retry(lambda: int(tbl.Columns.Count))
        preview: list[list[str]] = []
        for r in range(1, min(n_rows, 5) + 1):
            row_vals: list[str] = []
            for c in range(1, min(n_cols, 10) + 1):
                try:
                    row_vals.append(_clean_word_text(str(tbl.Cell(r, c).Range.Text)))
                except Exception:
                    row_vals.append("")
            preview.append(row_vals)
        tables_summary.append({"index": t_idx, "rows": n_rows, "cols": n_cols, "preview": preview})

    return {
        "document": com_retry(lambda: str(doc.Name)),
        "paragraphs_total": para_count,
        "paragraphs": paragraphs,
        "tables": tables_summary,
    }


def cmd_append(app: Any, doc: Any, args: argparse.Namespace) -> dict[str, Any]:
    end_pos = com_retry(lambda: max(0, int(doc.Content.End) - 1))
    rng = doc.Range(end_pos, end_pos)
    if end_pos > 0:
        existing_tail = str(doc.Range(end_pos - 1, end_pos).Text)
        if existing_tail != "\r":
            com_retry(lambda: rng.InsertAfter("\r"))
            end_pos = int(doc.Content.End) - 1
            rng = doc.Range(end_pos, end_pos)

    com_retry(lambda: rng.InsertAfter(args.text + "\r"))
    para = doc.Paragraphs(doc.Paragraphs.Count - 1 if doc.Paragraphs.Count > 1 else 1)
    if args.style:
        try:
            com_retry(lambda: setattr(para, "Style", args.style))
        except Exception:
            com_retry(lambda: setattr(para.Range, "Style", args.style))
    try:
        para.Range.Select()
    except Exception:
        pass

    return {
        "status": "ok",
        "document": com_retry(lambda: str(doc.Name)),
        "paragraphs": com_retry(lambda: int(doc.Paragraphs.Count)),
    }


def cmd_replace(app: Any, doc: Any, args: argparse.Namespace) -> dict[str, Any]:
    find = doc.Content.Find
    find.ClearFormatting()
    find.Replacement.ClearFormatting()
    replace_mode = 2 if args.replace_all else 1  # wdReplaceAll=2, wdReplaceOne=1
    matched = com_retry(
        lambda: bool(
            find.Execute(
                FindText=args.find,
                MatchCase=args.match_case,
                MatchWholeWord=False,
                MatchWildcards=False,
                ReplaceWith=args.replace,
                Replace=replace_mode,
            )
        )
    )
    return {
        "status": "ok",
        "document": com_retry(lambda: str(doc.Name)),
        "matched": matched,
        "replace_all": args.replace_all,
    }


def cmd_add_table(app: Any, doc: Any, args: argparse.Namespace) -> dict[str, Any]:
    rows = _load_table_rows(args.json, args.json_file)
    n_rows = len(rows)
    n_cols = len(rows[0])

    end_pos = com_retry(lambda: max(0, int(doc.Content.End) - 1))
    rng = doc.Range(end_pos, end_pos)
    table = com_retry(lambda: doc.Tables.Add(rng, n_rows, n_cols))
    try:
        table.Borders.Enable = True
    except Exception:
        pass

    for r_idx, row in enumerate(rows, start=1):
        for c_idx, val in enumerate(row, start=1):
            cell = table.Cell(r_idx, c_idx)
            com_retry(lambda cell=cell, val=val: setattr(cell.Range, "Text", "" if val is None else str(val)))
            if r_idx == 1 and args.header_fill:
                cell.Shading.BackgroundPatternColor = rgb_to_ole(args.header_fill)
                cell.Range.Font.Bold = True

    try:
        table.Range.Select()
    except Exception:
        pass

    return {
        "status": "ok",
        "document": com_retry(lambda: str(doc.Name)),
        "table_index": com_retry(lambda: int(doc.Tables.Count)),
        "rows": n_rows,
        "cols": n_cols,
    }


def cmd_read_table(app: Any, doc: Any, args: argparse.Namespace) -> dict[str, Any]:
    table_count = com_retry(lambda: int(doc.Tables.Count))
    if args.table < 1 or args.table > table_count:
        raise ValueError(f"table must be between 1 and {table_count} (got {args.table}).")

    tbl = doc.Tables(args.table)
    n_rows = com_retry(lambda: int(tbl.Rows.Count))
    n_cols = com_retry(lambda: int(tbl.Columns.Count))
    max_rows = min(n_rows, args.max_rows)
    max_cols = min(n_cols, args.max_cols)

    rows: list[list[str]] = []
    for r in range(1, max_rows + 1):
        row_vals: list[str] = []
        for c in range(1, max_cols + 1):
            try:
                val = _clean_word_text(com_retry(lambda r=r, c=c: str(tbl.Cell(r, c).Range.Text)))
            except Exception:
                val = ""
            row_vals.append(val)
        rows.append(row_vals)

    return {
        "document": com_retry(lambda: str(doc.Name)),
        "table_index": args.table,
        "rows_total": n_rows,
        "cols_total": n_cols,
        "rows": rows,
    }


def _parse_table_updates(
    cells_json: str | None,
    rows_json: str | None,
    json_file: str | None,
    start_row: int,
    start_col: int,
) -> list[tuple[int, int, str]]:
    updates: list[tuple[int, int, str]] = []
    if cells_json:
        raw = json.loads(cells_json)
        if not isinstance(raw, list) or not raw:
            raise ValueError("cells_json must be a non-empty JSON list of {row, col, text} or [row, col, text].")
        for item in raw:
            if isinstance(item, dict):
                r = int(item["row"])
                c = int(item["col"])
                val = "" if item.get("text") is None else str(item.get("text"))
            elif isinstance(item, list) and len(item) >= 3:
                r = int(item[0])
                c = int(item[1])
                val = "" if item[2] is None else str(item[2])
            else:
                raise ValueError(f"Invalid cell update entry: {item!r}")
            updates.append((r, c, val))
        return updates

    rows = _load_table_rows(rows_json, json_file)
    for r_off, row in enumerate(rows):
        for c_off, val in enumerate(row):
            updates.append((start_row + r_off, start_col + c_off, "" if val is None else str(val)))
    return updates


def cmd_write_table(app: Any, doc: Any, args: argparse.Namespace) -> dict[str, Any]:
    table_count = com_retry(lambda: int(doc.Tables.Count))
    if args.table < 1 or args.table > table_count:
        raise ValueError(f"table must be between 1 and {table_count} (got {args.table}).")

    tbl = doc.Tables(args.table)
    n_rows = com_retry(lambda: int(tbl.Rows.Count))
    n_cols = com_retry(lambda: int(tbl.Columns.Count))

    updates = _parse_table_updates(
        cells_json=args.cells_json,
        rows_json=args.json,
        json_file=args.json_file,
        start_row=args.start_row,
        start_col=args.start_col,
    )

    previous: list[dict[str, Any]] = []
    last_cell = None
    for r, c, text in updates:
        if r < 1 or r > n_rows or c < 1 or c > n_cols:
            raise ValueError(f"Cell ({r}, {c}) out of bounds for table {args.table} ({n_rows}x{n_cols}).")
        cell = com_retry(lambda r=r, c=c: tbl.Cell(r, c))
        old_text = _clean_word_text(com_retry(lambda cell=cell: str(cell.Range.Text)))
        previous.append({"row": r, "col": c, "previous": old_text, "text": text})
        com_retry(lambda cell=cell, text=text: setattr(cell.Range, "Text", text))
        last_cell = cell

    if last_cell is not None and not getattr(args, "no_select", False):
        try:
            last_cell.Range.Select()
        except Exception:
            pass

    return {
        "status": "ok",
        "document": com_retry(lambda: str(doc.Name)),
        "table_index": args.table,
        "updated": len(updates),
        "cells": previous,
    }


def cmd_save(app: Any, doc: Any, args: argparse.Namespace) -> dict[str, Any]:
    if args.save_as:
        abs_path = os.path.abspath(args.save_as)
        os.makedirs(os.path.dirname(abs_path), exist_ok=True)
        com_retry(lambda: doc.SaveAs2(abs_path))
    else:
        com_retry(lambda: doc.Save())
    return {
        "status": "ok",
        "document": com_retry(lambda: str(doc.Name)),
        "full_name": com_retry(lambda: str(doc.FullName)),
    }


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Realtime Word COM/ROT automation CLI.")
    parser.add_argument("--doc", help="Name or path substring of an open Word document.")
    parser.add_argument("--open", dest="open_path", help="Open a Word document file.")
    parser.add_argument("--new", action="store_true", help="Create a new visible Word document.")

    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("inspect", help="Inspect document stats.")

    p_read = sub.add_parser("read", help="Read paragraphs and table previews.")
    p_read.add_argument("--max-paragraphs", type=int, default=50)

    p_append = sub.add_parser("append", help="Append a paragraph realtime.")
    p_append.add_argument("--text", required=True)
    p_append.add_argument("--style", help="Built-in style name e.g. 'Heading 1'.")

    p_rep = sub.add_parser("replace", help="Find and replace text realtime.")
    p_rep.add_argument("--find", required=True)
    p_rep.add_argument("--replace", required=True)
    p_rep.add_argument("--all", dest="replace_all", action="store_true")
    p_rep.add_argument("--match-case", action="store_true")

    p_tbl = sub.add_parser("add-table", help="Insert a table at the end of the document.")
    p_tbl.add_argument("--json", help="2D JSON array string.")
    p_tbl.add_argument("--json-file", help="Path to JSON file containing 2D array.")
    p_tbl.add_argument("--header-fill", help="Optional hex color #RRGGBB for header row.")

    p_rtbl = sub.add_parser("read-table", help="Read rows and cells from an existing 1-based table.")
    p_rtbl.add_argument("--table", type=int, required=True, help="1-based table index.")
    p_rtbl.add_argument("--max-rows", type=int, default=200)
    p_rtbl.add_argument("--max-cols", type=int, default=50)

    p_wtbl = sub.add_parser("write-table", help="Update cells in an existing 1-based table realtime.")
    p_wtbl.add_argument("--table", type=int, required=True, help="1-based table index.")
    p_wtbl.add_argument("--cells-json", help="JSON list of {row, col, text} or [row, col, text] (1-based).")
    p_wtbl.add_argument("--json", help="2D JSON array string to write starting at --start-row/--start-col.")
    p_wtbl.add_argument("--json-file", help="Path to JSON file containing 2D array.")
    p_wtbl.add_argument("--start-row", type=int, default=1)
    p_wtbl.add_argument("--start-col", type=int, default=1)
    p_wtbl.add_argument("--no-select", action="store_true")

    p_save = sub.add_parser("save", help="Save or SaveAs2 the document.")
    p_save.add_argument("--as", dest="save_as", help="Target path for SaveAs2.")

    return parser


def main() -> int:
    configure_utf8_stdio()
    args = build_parser().parse_args()
    if sys.platform == "darwin":
        import mac_osa

        mac_handlers = {
            "inspect": mac_osa.word_inspect,
            "read": mac_osa.word_read,
            "append": mac_osa.word_append,
            "replace": mac_osa.word_replace,
            "add-table": mac_osa.word_add_table,
            "save": mac_osa.word_save,
        }
        print_json(mac_handlers[args.command](args))
        return 0
    if sys.platform != "win32":
        print(f"Unsupported platform {sys.platform!r}. Supports Windows (win32) and macOS (darwin).", file=sys.stderr)
        return 1

    handlers = {
        "inspect": cmd_inspect,
        "read": cmd_read,
        "append": cmd_append,
        "replace": cmd_replace,
        "add-table": cmd_add_table,
        "read-table": cmd_read_table,
        "write-table": cmd_write_table,
        "save": cmd_save,
    }
    mutating = args.command in {"append", "replace", "add-table", "write-table"}
    with com_context():
        app, doc = get_word_document(
            target=args.doc,
            open_path=args.open_path,
            create_new=args.new,
            strict=mutating or args.command == "save",
        )
        backup = safe_backup("word", doc) if mutating and not args.new else None
        result = handlers[args.command](app, doc, args)
        if backup:
            result["backup"] = backup
        print_json(result)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
