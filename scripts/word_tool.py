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


PT_PER_CM = 28.3464567


def _validate_index(value: int, total: int, label: str) -> None:
    if value < 1 or value > total:
        raise ValueError(f"{label} must be between 1 and {total} (got {value}).")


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


def cmd_insert_image(app: Any, doc: Any, args: argparse.Namespace) -> dict[str, Any]:
    abs_path = os.path.abspath(args.image_path)
    if not os.path.isfile(abs_path):
        raise FileNotFoundError(f"Image file not found: {abs_path}")

    table_idx = getattr(args, "table", 0) or 0
    para_idx = getattr(args, "paragraph", 0) or 0

    if table_idx > 0:
        table_count = com_retry(lambda: int(doc.Tables.Count))
        _validate_index(table_idx, table_count, "table")
        tbl = doc.Tables(table_idx)
        n_rows = com_retry(lambda: int(tbl.Rows.Count))
        n_cols = com_retry(lambda: int(tbl.Columns.Count))
        _validate_index(args.row, n_rows, "row")
        _validate_index(args.col, n_cols, "col")
        cell = com_retry(lambda: tbl.Cell(args.row, args.col))
        if getattr(args, "clear_cell", False):
            com_retry(lambda: setattr(cell.Range, "Text", ""))
        pos = com_retry(lambda: max(int(cell.Range.Start), int(cell.Range.End) - 1))
        rng = doc.Range(pos, pos)
        if not getattr(args, "clear_cell", False):
            cell_txt = _clean_word_text(com_retry(lambda: str(cell.Range.Text)))
            if cell_txt:
                com_retry(lambda: rng.InsertAfter("\r"))
                pos = com_retry(lambda: max(int(cell.Range.Start), int(cell.Range.End) - 1))
                rng = doc.Range(pos, pos)
    elif para_idx > 0:
        para_count = com_retry(lambda: int(doc.Paragraphs.Count))
        _validate_index(para_idx, para_count, "paragraph")
        p = doc.Paragraphs(para_idx)
        pos = com_retry(lambda: max(int(p.Range.Start), int(p.Range.End) - 1))
        rng = doc.Range(pos, pos)
    else:
        pos = com_retry(lambda: max(0, int(doc.Content.End) - 1))
        rng = doc.Range(pos, pos)

    inline = com_retry(
        lambda: doc.InlineShapes.AddPicture(
            FileName=abs_path,
            LinkToFile=False,
            SaveWithDocument=True,
            Range=rng,
        )
    )

    width_cm = float(getattr(args, "width_cm", 0) or 0)
    height_cm = float(getattr(args, "height_cm", 0) or 0)
    if width_cm > 0 and height_cm > 0:
        com_retry(lambda: setattr(inline, "LockAspectRatio", False))
        com_retry(lambda: setattr(inline, "Width", width_cm * PT_PER_CM))
        com_retry(lambda: setattr(inline, "Height", height_cm * PT_PER_CM))
    elif width_cm > 0:
        com_retry(lambda: setattr(inline, "LockAspectRatio", True))
        com_retry(lambda: setattr(inline, "Width", width_cm * PT_PER_CM))
    elif height_cm > 0:
        com_retry(lambda: setattr(inline, "LockAspectRatio", True))
        com_retry(lambda: setattr(inline, "Height", height_cm * PT_PER_CM))

    caption = getattr(args, "caption", None)
    if caption:
        cap_pos = com_retry(lambda: int(inline.Range.End))
        cap_rng = doc.Range(cap_pos, cap_pos)
        com_retry(lambda: cap_rng.InsertAfter("\r" + caption))

    try:
        inline.Select()
    except Exception:
        pass

    return {
        "status": "ok",
        "document": com_retry(lambda: str(doc.Name)),
        "image": abs_path,
        "width_pt": com_retry(lambda: float(inline.Width)),
        "height_pt": com_retry(lambda: float(inline.Height)),
        "inline_shapes": com_retry(lambda: int(doc.InlineShapes.Count)),
    }


def cmd_insert_paragraph(app: Any, doc: Any, args: argparse.Namespace) -> dict[str, Any]:
    para_count = com_retry(lambda: int(doc.Paragraphs.Count))
    before_p = getattr(args, "before_paragraph", 0) or 0
    after_p = getattr(args, "after_paragraph", 0) or 0

    if before_p > 0:
        _validate_index(before_p, para_count, "before_paragraph")
        pos = com_retry(lambda: int(doc.Paragraphs(before_p).Range.Start))
        rng = doc.Range(pos, pos)
        com_retry(lambda: rng.InsertBefore(args.text + "\r"))
        target_para = doc.Paragraphs(before_p)
    elif after_p > 0:
        _validate_index(after_p, para_count, "after_paragraph")
        pos = com_retry(lambda: int(doc.Paragraphs(after_p).Range.End))
        rng = doc.Range(pos, pos)
        com_retry(lambda: rng.InsertBefore(args.text + "\r"))
        target_para = doc.Paragraphs(after_p + 1)
    else:
        return cmd_append(app, doc, args)

    if getattr(args, "style", None):
        try:
            com_retry(lambda: setattr(target_para, "Style", args.style))
        except Exception:
            com_retry(lambda: setattr(target_para.Range, "Style", args.style))

    try:
        target_para.Range.Select()
    except Exception:
        pass

    return {
        "status": "ok",
        "document": com_retry(lambda: str(doc.Name)),
        "paragraphs": com_retry(lambda: int(doc.Paragraphs.Count)),
    }


def cmd_set_paragraph(app: Any, doc: Any, args: argparse.Namespace) -> dict[str, Any]:
    para_count = com_retry(lambda: int(doc.Paragraphs.Count))
    _validate_index(args.paragraph, para_count, "paragraph")
    para = doc.Paragraphs(args.paragraph)
    previous = _clean_word_text(com_retry(lambda: str(para.Range.Text)))

    if getattr(args, "delete", False):
        com_retry(lambda: para.Range.Delete())
    else:
        start = com_retry(lambda: int(para.Range.Start))
        end = com_retry(lambda: max(start, int(para.Range.End) - 1))
        rng = doc.Range(start, end)
        com_retry(lambda: setattr(rng, "Text", args.text or ""))
        if getattr(args, "style", None):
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
        "paragraph": args.paragraph,
        "previous": previous,
        "deleted": bool(getattr(args, "delete", False)),
    }


def cmd_insert_page_break(app: Any, doc: Any, args: argparse.Namespace) -> dict[str, Any]:
    para_idx = getattr(args, "paragraph", 0) or 0
    if para_idx > 0:
        para_count = com_retry(lambda: int(doc.Paragraphs.Count))
        _validate_index(para_idx, para_count, "paragraph")
        pos = com_retry(lambda: int(doc.Paragraphs(para_idx).Range.End))
    else:
        pos = com_retry(lambda: max(0, int(doc.Content.End) - 1))
    rng = doc.Range(pos, pos)
    com_retry(lambda: rng.InsertBreak(7))  # wdPageBreak = 7
    return {
        "status": "ok",
        "document": com_retry(lambda: str(doc.Name)),
        "paragraphs": com_retry(lambda: int(doc.Paragraphs.Count)),
    }


def cmd_table_insert_row(app: Any, doc: Any, args: argparse.Namespace) -> dict[str, Any]:
    table_count = com_retry(lambda: int(doc.Tables.Count))
    _validate_index(args.table, table_count, "table")
    tbl = doc.Tables(args.table)
    n_rows = com_retry(lambda: int(tbl.Rows.Count))
    n_cols = com_retry(lambda: int(tbl.Columns.Count))

    before_row = getattr(args, "before_row", 0) or 0
    if before_row > 0:
        _validate_index(before_row, n_rows, "before_row")
        com_retry(lambda: tbl.Rows.Add(tbl.Rows(before_row)))
        row_idx = before_row
    else:
        com_retry(lambda: tbl.Rows.Add())
        row_idx = n_rows + 1

    if getattr(args, "values_json", None):
        vals = json.loads(args.values_json)
        if not isinstance(vals, list):
            raise ValueError("values_json must be a JSON array of cell strings.")
        for c_idx, val in enumerate(vals[:n_cols], start=1):
            cell = com_retry(lambda c_idx=c_idx: tbl.Cell(row_idx, c_idx))
            com_retry(lambda cell=cell, val=val: setattr(cell.Range, "Text", "" if val is None else str(val)))

    try:
        tbl.Rows(row_idx).Select()
    except Exception:
        pass

    return {
        "status": "ok",
        "document": com_retry(lambda: str(doc.Name)),
        "table_index": args.table,
        "row_index": row_idx,
        "rows_total": com_retry(lambda: int(tbl.Rows.Count)),
    }


def cmd_table_delete_row(app: Any, doc: Any, args: argparse.Namespace) -> dict[str, Any]:
    table_count = com_retry(lambda: int(doc.Tables.Count))
    _validate_index(args.table, table_count, "table")
    tbl = doc.Tables(args.table)
    n_rows = com_retry(lambda: int(tbl.Rows.Count))
    n_cols = com_retry(lambda: int(tbl.Columns.Count))
    _validate_index(args.row, n_rows, "row")

    previous: list[str] = []
    for c_idx in range(1, n_cols + 1):
        try:
            previous.append(_clean_word_text(com_retry(lambda c_idx=c_idx: str(tbl.Cell(args.row, c_idx).Range.Text))))
        except Exception:
            previous.append("")

    com_retry(lambda: tbl.Rows(args.row).Delete())
    return {
        "status": "ok",
        "document": com_retry(lambda: str(doc.Name)),
        "table_index": args.table,
        "deleted_row": args.row,
        "previous": previous,
        "rows_total": com_retry(lambda: int(tbl.Rows.Count)),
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

    p_img = sub.add_parser("insert-image", help="Insert an image into a Word document or table cell realtime.")
    p_img.add_argument("--image-path", required=True)
    p_img.add_argument("--table", type=int, default=0)
    p_img.add_argument("--row", type=int, default=1)
    p_img.add_argument("--col", type=int, default=1)
    p_img.add_argument("--paragraph", type=int, default=0)
    p_img.add_argument("--width-cm", type=float, default=0.0)
    p_img.add_argument("--height-cm", type=float, default=0.0)
    p_img.add_argument("--caption")
    p_img.add_argument("--clear-cell", action="store_true")

    p_ip = sub.add_parser("insert-paragraph", help="Insert a paragraph before/after an existing paragraph.")
    p_ip.add_argument("--text", required=True)
    p_ip.add_argument("--style")
    p_ip.add_argument("--before-paragraph", type=int, default=0)
    p_ip.add_argument("--after-paragraph", type=int, default=0)

    p_sp = sub.add_parser("set-paragraph", help="Update or delete an existing 1-based paragraph.")
    p_sp.add_argument("--paragraph", type=int, required=True)
    p_sp.add_argument("--text", default="")
    p_sp.add_argument("--style")
    p_sp.add_argument("--delete", action="store_true")

    p_pb = sub.add_parser("insert-page-break", help="Insert a page break.")
    p_pb.add_argument("--paragraph", type=int, default=0)

    p_tir = sub.add_parser("table-insert-row", help="Insert a row into an existing 1-based table.")
    p_tir.add_argument("--table", type=int, required=True)
    p_tir.add_argument("--before-row", type=int, default=0)
    p_tir.add_argument("--values-json")

    p_tdr = sub.add_parser("table-delete-row", help="Delete a row from an existing 1-based table.")
    p_tdr.add_argument("--table", type=int, required=True)
    p_tdr.add_argument("--row", type=int, required=True)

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
        "insert-image": cmd_insert_image,
        "insert-paragraph": cmd_insert_paragraph,
        "set-paragraph": cmd_set_paragraph,
        "insert-page-break": cmd_insert_page_break,
        "table-insert-row": cmd_table_insert_row,
        "table-delete-row": cmd_table_delete_row,
        "save": cmd_save,
    }
    mutating = {
        "append",
        "replace",
        "add-table",
        "write-table",
        "insert-image",
        "insert-paragraph",
        "set-paragraph",
        "insert-page-break",
        "table-insert-row",
        "table-delete-row",
    }
    mutating = args.command in mutating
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
