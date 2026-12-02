"""Cross-platform Stdio MCP Server for realtime Microsoft Office automation (Windows COM/ROT & macOS AppleScript)."""

from __future__ import annotations

import argparse
import ctypes
import functools
import json
import os
import sys
from typing import Any, Callable

try:
    from mcp.server.mcpserver import MCPServer
    from mcp.server.mcpserver.exceptions import ToolError
except ImportError:  # Fallback for mcp 1.x
    from mcp.server.fastmcp import FastMCP as MCPServer  # type: ignore[no-redef]
    from mcp.server.fastmcp.exceptions import ToolError  # type: ignore[no-redef]

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from com_rot import (  # noqa: E402
    IS_MACOS,
    IS_WINDOWS,
    com_context,
    com_retry,
    get_excel_workbook,
    get_ppt_presentation,
    get_word_document,
    list_rot_office_objects,
    safe_backup,
)
import excel_tool  # noqa: E402
import ppt_tool  # noqa: E402
import word_tool  # noqa: E402

mcp = MCPServer("office-com-realtime")


def _tool(fn: Callable[..., Any]) -> Callable[..., Any]:
    """Register an MCP tool whose errors reach the agent with their real message.

    mcp 2.x hides unexpected exceptions behind "Error executing tool X", so the agent would
    never see hints such as "2 workbooks are open: pass the name" or "Excel is busy".
    """

    @functools.wraps(fn)
    def wrapper(*args: Any, **kwargs: Any) -> Any:
        try:
            return fn(*args, **kwargs)
        except ToolError:
            raise
        except Exception as exc:  # noqa: BLE001
            raise ToolError(f"{type(exc).__name__}: {exc}") from exc

    return mcp.tool()(wrapper)


def _get_windows_desktop_name() -> str | None:
    if not IS_WINDOWS:
        return None
    try:
        import ctypes.wintypes as wt

        u32 = ctypes.windll.user32
        k32 = ctypes.windll.kernel32
        desk = u32.GetThreadDesktop(k32.GetCurrentThreadId())
        buf = ctypes.create_unicode_buffer(256)
        needed = wt.DWORD()
        ok = u32.GetUserObjectInformationW(desk, 2, buf, ctypes.sizeof(buf), ctypes.byref(needed))
        return buf.value if ok else None
    except Exception:
        return None


def _json_safe(data: Any) -> Any:
    """Ensure COM datetimes/types serialize cleanly to JSON-compatible Python objects."""
    return json.loads(json.dumps(data, ensure_ascii=False, default=str))


def _resolve_rows_json(rows_json: str, rows: list[list[Any]] | str | None) -> str:
    """Accept either a JSON string of a 2D array (preferred) or a 2D list."""
    if rows_json.strip():
        return rows_json
    if isinstance(rows, str) and rows.strip():
        return rows
    if isinstance(rows, list):
        return json.dumps(rows, ensure_ascii=False)
    raise ValueError("Provide rows_json (e.g. '[[\"A\",1],[\"B\",2]]') or rows.")


_GETTERS = {
    "excel": get_excel_workbook,
    "word": get_word_document,
    "powerpoint": get_ppt_presentation,
}


def _open_for_write(app_key: str, target: str | None, open_path: str | None = None, create_new: bool = False):
    """Resolve the document strictly (no guessing when several are open) and back it up first."""
    app, doc = _GETTERS[app_key](target=target or None, open_path=open_path or None, create_new=create_new, strict=True)
    backup = None if create_new else safe_backup(app_key, doc)
    return app, doc, backup


def _with_backup(res: dict[str, Any], backup: dict[str, Any] | None) -> Any:
    if backup:
        res = dict(res)
        res["backup"] = backup
    return _json_safe(res)


def _run_win_write(
    app_key: str,
    target: str | None,
    cmd_fn: Callable[..., dict[str, Any]],
    args: argparse.Namespace,
    tool_name: str,
) -> Any:
    if IS_MACOS:
        raise RuntimeError(f"{tool_name} is currently supported on Windows COM only.")
    with com_context():
        app, doc, backup = _open_for_write(app_key, target)
        return _with_backup(cmd_fn(app, doc, args), backup)


@_tool
def office_list() -> dict[str, Any]:
    """List currently open Excel, Word, and PowerPoint files via ROT/COM (Windows) or AppleScript (macOS)."""
    if IS_MACOS:
        import mac_osa

        res = mac_osa.list_office_objects()
        res["platform"] = "darwin"
        return _json_safe(res)

    with com_context():
        res = list_rot_office_objects()
        res["platform"] = sys.platform
        desk = _get_windows_desktop_name()
        if desk:
            res["desktop"] = desk
        return _json_safe(res)


@_tool
def office_backup(app: str, target: str = "") -> dict[str, Any]:
    """Save a backup copy of an open document now (app = excel | word | powerpoint). Windows only.

    Write tools already back up automatically (at most once per 10 minutes per document);
    call this before a large or risky change to force a fresh checkpoint.
    """
    app_key = app.strip().lower()
    if app_key in ("ppt", "pptx"):
        app_key = "powerpoint"
    if app_key not in _GETTERS:
        raise ValueError("app must be one of: excel, word, powerpoint")
    if IS_MACOS:
        raise RuntimeError("office_backup is currently supported on Windows COM only.")
    with com_context():
        _, doc = _GETTERS[app_key](target=target or None, strict=True)
        res = safe_backup(app_key, doc, force=True)
        if res is None:
            return {"status": "disabled", "hint": "Backups are disabled by OFFICE_RT_BACKUP=off."}
        res["document"] = str(doc.Name)
        return _json_safe(res)


@_tool
def excel_inspect(workbook: str = "", open_path: str = "", create_new: bool = False) -> dict[str, Any]:
    """Inspect an Excel workbook's sheets, used ranges, and active selection."""
    args = argparse.Namespace(
        workbook=workbook or None,
        open_path=open_path or None,
        new=create_new,
    )
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.excel_inspect(args))
    with com_context():
        app, wb = get_excel_workbook(target=args.workbook, open_path=args.open_path, create_new=args.new)
        return _json_safe(excel_tool.cmd_inspect(app, wb, args))


@_tool
def excel_read(
    cell_range: str = "",
    sheet: str = "",
    formulas: bool = False,
    workbook: str = "",
    max_rows: int = 200,
    max_cols: int = 50,
) -> dict[str, Any]:
    """Read values or formulas from an Excel range (or UsedRange if cell_range is empty)."""
    args = argparse.Namespace(
        workbook=workbook or None,
        open_path=None,
        new=False,
        sheet=sheet or None,
        range=cell_range or None,
        formulas=formulas,
        max_rows=max_rows,
        max_cols=max_cols,
    )
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.excel_read(args))
    with com_context():
        app, wb = get_excel_workbook(target=args.workbook)
        return _json_safe(excel_tool.cmd_read(app, wb, args))


@_tool
def excel_write(
    rows_json: str = "",
    rows: list[list[Any]] | str | None = None,
    start: str = "A1",
    sheet: str = "",
    workbook: str = "",
    open_path: str = "",
    create_new: bool = False,
    fast: bool = False,
    select: bool = True,
    as_text: bool = False,
    text_columns: str = "",
) -> dict[str, Any]:
    """Write a 2D array starting at a cell (pass rows_json as a JSON 2D array string e.g. '[[\"A\",1]]').

    Excel converts strings like '001', '1/2' or 16+ digit barcodes when written as values.
    Use text_columns='A,D' (sheet column letters) for code/ID/barcode columns, or as_text=True
    for everything. The result lists risky values under 'warnings' and the overwritten cells
    under 'previous' (write them back to undo; Excel Undo does not cover COM edits).
    When several workbooks are open, 'workbook' is required.
    """
    args = argparse.Namespace(
        workbook=workbook or None,
        open_path=open_path or None,
        new=create_new,
        sheet=sheet or None,
        start=start,
        json=_resolve_rows_json(rows_json, rows),
        json_file=None,
        fast=fast,
        no_select=not select,
        as_text=as_text,
        text_columns=text_columns or None,
    )
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.excel_write(args))
    with com_context():
        app, wb, backup = _open_for_write("excel", args.workbook, args.open_path, args.new)
        return _with_backup(excel_tool.cmd_write(app, wb, args), backup)


@_tool
def excel_formula(
    expr: str,
    cell: str = "",
    cell_range: str = "",
    sheet: str = "",
    workbook: str = "",
) -> dict[str, Any]:
    """Write a live Excel formula (via Formula2, so FILTER/UNIQUE/SORT spill) and evaluate it."""
    args = argparse.Namespace(
        workbook=workbook or None,
        open_path=None,
        new=False,
        sheet=sheet or None,
        cell=cell or None,
        range=cell_range or None,
        expr=expr,
    )
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.excel_formula(args))
    with com_context():
        app, wb, backup = _open_for_write("excel", args.workbook)
        return _with_backup(excel_tool.cmd_formula(app, wb, args), backup)


@_tool
def excel_format(
    cell_range: str,
    sheet: str = "",
    workbook: str = "",
    bold: bool | None = None,
    italic: bool | None = None,
    font_name: str = "",
    font_size: float = 0,
    font_color: str = "",
    fill_color: str = "",
    number_format: str = "",
    align: str = "",
    borders: bool = False,
    border_color: str = "",
    autofit: bool = False,
    autofit_padding: float = 0,
    row_height: float = 0,
    autofilter: bool = False,
    freeze_cell: str = "",
) -> dict[str, Any]:
    """Format an Excel range realtime (fonts, colors, borders, alignment, number format, AutoFit, AutoFilter, FreezePanes).

    bold/italic: omit to leave unchanged, true to set, false to remove.
    freeze_cell restores the user's selection afterwards.
    """
    args = argparse.Namespace(
        workbook=workbook or None,
        open_path=None,
        new=False,
        sheet=sheet or None,
        range=cell_range,
        bold=bold,
        italic=italic,
        font_name=font_name or None,
        font_size=font_size if font_size > 0 else None,
        font_color=font_color or None,
        fill_color=fill_color or None,
        number_format=number_format or None,
        align=align or None,
        borders=borders,
        border_color=border_color or None,
        autofit=autofit,
        autofit_padding=autofit_padding,
        row_height=row_height,
        autofilter=autofilter,
        freeze_cell=freeze_cell or None,
        fast=False,
    )
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.excel_format(args))

    with com_context():
        app, wb, backup = _open_for_write("excel", args.workbook)
        return _with_backup(excel_tool.cmd_format(app, wb, args), backup)


@_tool
def excel_add_sheet(
    name: str,
    workbook: str = "",
    activate: bool = True,
    if_exists: bool = True,
) -> dict[str, Any]:
    """Add or activate a worksheet in an open Excel workbook."""
    args = argparse.Namespace(
        workbook=workbook or None,
        open_path=None,
        new=False,
        name=name,
        activate=activate,
        if_exists=if_exists,
    )
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.excel_add_sheet(args))
    with com_context():
        app, wb, backup = _open_for_write("excel", args.workbook)
        return _with_backup(excel_tool.cmd_add_sheet(app, wb, args), backup)


@_tool
def excel_add_chart(
    source_range: str,
    title: str = "",
    chart_type: int = 51,
    left: float = 390,
    top: float = 20,
    width: float = 420,
    height: float = 270,
    sheet: str = "",
    workbook: str = "",
) -> dict[str, Any]:
    """Add a live chart on an Excel worksheet (51=Column, 4=Line, 5=Pie, 57=Bar). Windows COM only."""
    if IS_MACOS:
        raise RuntimeError("excel_add_chart via MCP is currently supported on Windows COM only.")

    with com_context():
        app, wb, backup = _open_for_write("excel", workbook)
        ws = wb.Worksheets(sheet) if sheet else wb.ActiveSheet
        com_retry(lambda: ws.Activate())

        parts = [p.strip() for p in source_range.split(",") if p.strip()]
        if len(parts) > 1:
            src_rng = ws.Range(parts[0])
            for p in parts[1:]:
                src_rng = app.Union(src_rng, ws.Range(p))
        else:
            src_rng = ws.Range(source_range)

        chart_shape = com_retry(lambda: ws.Shapes.AddChart2(201, chart_type, left, top, width, height))
        chart = chart_shape.Chart
        com_retry(lambda: chart.SetSourceData(src_rng))
        if title:
            chart.HasTitle = True
            chart.ChartTitle.Text = title
        return _with_backup(
            {
                "status": "ok",
                "workbook": str(wb.Name),
                "sheet": str(ws.Name),
                "chart_name": str(chart_shape.Name),
                "source_range": source_range,
            },
            backup,
        )


@_tool
def excel_insert_image(
    image_path: str,
    cell: str = "A1",
    sheet: str = "",
    workbook: str = "",
    width_cm: float = 0.0,
    height_cm: float = 0.0,
) -> dict[str, Any]:
    """Insert an image realtime into an open Excel worksheet anchored at a cell."""
    args = argparse.Namespace(
        workbook=workbook or None,
        open_path=None,
        new=False,
        sheet=sheet or None,
        image_path=image_path,
        cell=cell or "A1",
        width_cm=width_cm,
        height_cm=height_cm,
    )
    return _run_win_write("excel", args.workbook, excel_tool.cmd_insert_image, args, "excel_insert_image")


@_tool
def excel_insert_rows(row: int, count: int = 1, sheet: str = "", workbook: str = "") -> dict[str, Any]:
    """Insert blank rows realtime at a 1-based row index in an open Excel worksheet."""
    args = argparse.Namespace(workbook=workbook or None, open_path=None, new=False, sheet=sheet or None, row=row, count=count)
    return _run_win_write("excel", args.workbook, excel_tool.cmd_insert_rows, args, "excel_insert_rows")


@_tool
def excel_delete_rows(row: int, count: int = 1, sheet: str = "", workbook: str = "") -> dict[str, Any]:
    """Delete rows realtime starting at a 1-based row index in an open Excel worksheet."""
    args = argparse.Namespace(workbook=workbook or None, open_path=None, new=False, sheet=sheet or None, row=row, count=count)
    return _run_win_write("excel", args.workbook, excel_tool.cmd_delete_rows, args, "excel_delete_rows")


@_tool
def excel_insert_columns(col: str, count: int = 1, sheet: str = "", workbook: str = "") -> dict[str, Any]:
    """Insert blank columns realtime at a column letter (e.g. 'C') or 1-based index."""
    args = argparse.Namespace(workbook=workbook or None, open_path=None, new=False, sheet=sheet or None, col=col, count=count)
    return _run_win_write("excel", args.workbook, excel_tool.cmd_insert_columns, args, "excel_insert_columns")


@_tool
def excel_delete_columns(col: str, count: int = 1, sheet: str = "", workbook: str = "") -> dict[str, Any]:
    """Delete columns realtime starting at a column letter (e.g. 'C') or 1-based index."""
    args = argparse.Namespace(workbook=workbook or None, open_path=None, new=False, sheet=sheet or None, col=col, count=count)
    return _run_win_write("excel", args.workbook, excel_tool.cmd_delete_columns, args, "excel_delete_columns")


@_tool
def excel_add_comment(cell: str, text: str, sheet: str = "", workbook: str = "") -> dict[str, Any]:
    """Add or replace a cell note/comment realtime in an open Excel worksheet."""
    args = argparse.Namespace(workbook=workbook or None, open_path=None, new=False, sheet=sheet or None, cell=cell, text=text)
    return _run_win_write("excel", args.workbook, excel_tool.cmd_add_comment, args, "excel_add_comment")


@_tool
def excel_add_hyperlink(
    cell: str,
    url: str,
    display_text: str = "",
    sheet: str = "",
    workbook: str = "",
) -> dict[str, Any]:
    """Add a hyperlink realtime to a cell in an open Excel worksheet."""
    args = argparse.Namespace(
        workbook=workbook or None,
        open_path=None,
        new=False,
        sheet=sheet or None,
        cell=cell,
        url=url,
        display_text=display_text or None,
    )
    return _run_win_write("excel", args.workbook, excel_tool.cmd_add_hyperlink, args, "excel_add_hyperlink")


@_tool
def excel_save(workbook: str = "", save_as: str = "") -> dict[str, Any]:
    """Save or SaveAs an open Excel workbook."""
    args = argparse.Namespace(workbook=workbook or None, open_path=None, new=False, save_as=save_as or None)
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.excel_save(args))
    with com_context():
        app, wb = get_excel_workbook(target=args.workbook, strict=True)
        return _json_safe(excel_tool.cmd_save(app, wb, args))


@_tool
def word_inspect(doc: str = "", open_path: str = "", create_new: bool = False) -> dict[str, Any]:
    """Inspect a Word document's paragraph, table, section, and word counts."""
    args = argparse.Namespace(doc=doc or None, open_path=open_path or None, new=create_new)
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.word_inspect(args))
    with com_context():
        app, d = get_word_document(target=args.doc, open_path=args.open_path, create_new=args.new)
        return _json_safe(word_tool.cmd_inspect(app, d, args))


@_tool
def word_read(doc: str = "", max_paragraphs: int = 50) -> dict[str, Any]:
    """Read paragraphs and table summaries from an open Word document."""
    args = argparse.Namespace(doc=doc or None, open_path=None, new=False, max_paragraphs=max_paragraphs)
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.word_read(args))
    with com_context():
        app, d = get_word_document(target=args.doc)
        return _json_safe(word_tool.cmd_read(app, d, args))


@_tool
def word_append(
    text: str,
    style: str = "",
    doc: str = "",
    open_path: str = "",
    create_new: bool = False,
) -> dict[str, Any]:
    """Append a paragraph realtime to a Word document."""
    args = argparse.Namespace(
        doc=doc or None,
        open_path=open_path or None,
        new=create_new,
        text=text,
        style=style or None,
    )
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.word_append(args))
    with com_context():
        app, d, backup = _open_for_write("word", args.doc, args.open_path, args.new)
        return _with_backup(word_tool.cmd_append(app, d, args), backup)


@_tool
def word_replace(
    find_text: str,
    replace_text: str,
    replace_all: bool = True,
    match_case: bool = False,
    doc: str = "",
) -> dict[str, Any]:
    """Find and replace text realtime inside an open Word document."""
    args = argparse.Namespace(
        doc=doc or None,
        open_path=None,
        new=False,
        find=find_text,
        replace=replace_text,
        replace_all=replace_all,
        match_case=match_case,
    )
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.word_replace(args))
    with com_context():
        app, d, backup = _open_for_write("word", args.doc)
        return _with_backup(word_tool.cmd_replace(app, d, args), backup)


@_tool
def word_add_table(
    rows_json: str = "",
    rows: list[list[Any]] | str | None = None,
    header_fill: str = "",
    doc: str = "",
) -> dict[str, Any]:
    """Insert a formatted table at the end of a Word document (pass rows_json as a JSON 2D array string)."""
    args = argparse.Namespace(
        doc=doc or None,
        open_path=None,
        new=False,
        json=_resolve_rows_json(rows_json, rows),
        json_file=None,
        header_fill=header_fill or None,
    )
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.word_add_table(args))
    with com_context():
        app, d, backup = _open_for_write("word", args.doc)
        return _with_backup(word_tool.cmd_add_table(app, d, args), backup)


@_tool
def word_read_table(
    table: int,
    doc: str = "",
    max_rows: int = 200,
    max_cols: int = 50,
) -> dict[str, Any]:
    """Read all rows and cells from a 1-based table in an open Word document."""
    args = argparse.Namespace(
        doc=doc or None,
        open_path=None,
        new=False,
        table=table,
        max_rows=max_rows,
        max_cols=max_cols,
    )
    if IS_MACOS:
        raise RuntimeError("word_read_table is currently supported on Windows COM only.")
    with com_context():
        app, d = get_word_document(target=args.doc)
        return _json_safe(word_tool.cmd_read_table(app, d, args))


@_tool
def word_write_table(
    table: int,
    cells_json: str = "",
    rows_json: str = "",
    rows: list[list[Any]] | str | None = None,
    start_row: int = 1,
    start_col: int = 1,
    select: bool = True,
    doc: str = "",
) -> dict[str, Any]:
    """Update cells realtime inside an existing 1-based table in an open Word document.

    Pass either:
    - cells_json: JSON list of {"row": r, "col": c, "text": "..."} or [r, c, "..."] (1-based) for sparse updates, OR
    - rows_json / rows: 2D array written starting at (start_row, start_col).
    """
    resolved_cells = cells_json.strip() or None
    resolved_rows = None if resolved_cells else _resolve_rows_json(rows_json, rows)
    args = argparse.Namespace(
        doc=doc or None,
        open_path=None,
        new=False,
        table=table,
        cells_json=resolved_cells,
        json=resolved_rows,
        json_file=None,
        start_row=start_row,
        start_col=start_col,
        no_select=not select,
    )
    if IS_MACOS:
        raise RuntimeError("word_write_table is currently supported on Windows COM only.")
    with com_context():
        app, d, backup = _open_for_write("word", args.doc)
        return _with_backup(word_tool.cmd_write_table(app, d, args), backup)


@_tool
def word_insert_image(
    image_path: str,
    table: int = 0,
    row: int = 1,
    col: int = 1,
    paragraph: int = 0,
    width_cm: float = 0.0,
    height_cm: float = 0.0,
    caption: str = "",
    clear_cell: bool = False,
    doc: str = "",
) -> dict[str, Any]:
    """Insert an image realtime into an open Word document, at a 1-based table cell, or at a paragraph."""
    args = argparse.Namespace(
        doc=doc or None,
        open_path=None,
        new=False,
        image_path=image_path,
        table=table,
        row=row,
        col=col,
        paragraph=paragraph,
        width_cm=width_cm,
        height_cm=height_cm,
        caption=caption or None,
        clear_cell=clear_cell,
    )
    return _run_win_write("word", args.doc, word_tool.cmd_insert_image, args, "word_insert_image")


@_tool
def word_insert_paragraph(
    text: str,
    style: str = "",
    before_paragraph: int = 0,
    after_paragraph: int = 0,
    doc: str = "",
) -> dict[str, Any]:
    """Insert a paragraph realtime before or after a 1-based paragraph (or at end if both 0)."""
    args = argparse.Namespace(
        doc=doc or None,
        open_path=None,
        new=False,
        text=text,
        style=style or None,
        before_paragraph=before_paragraph,
        after_paragraph=after_paragraph,
    )
    return _run_win_write("word", args.doc, word_tool.cmd_insert_paragraph, args, "word_insert_paragraph")


@_tool
def word_set_paragraph(
    paragraph: int,
    text: str = "",
    style: str = "",
    delete: bool = False,
    doc: str = "",
) -> dict[str, Any]:
    """Update text/style or delete an existing 1-based paragraph realtime in an open Word document."""
    args = argparse.Namespace(
        doc=doc or None,
        open_path=None,
        new=False,
        paragraph=paragraph,
        text=text,
        style=style or None,
        delete=delete,
    )
    return _run_win_write("word", args.doc, word_tool.cmd_set_paragraph, args, "word_set_paragraph")


@_tool
def word_insert_page_break(paragraph: int = 0, doc: str = "") -> dict[str, Any]:
    """Insert a page break realtime after a 1-based paragraph (or at end of document if 0)."""
    args = argparse.Namespace(doc=doc or None, open_path=None, new=False, paragraph=paragraph)
    return _run_win_write("word", args.doc, word_tool.cmd_insert_page_break, args, "word_insert_page_break")


@_tool
def word_table_insert_row(
    table: int,
    before_row: int = 0,
    values_json: str = "",
    doc: str = "",
) -> dict[str, Any]:
    """Insert a new row realtime into a 1-based Word table (appends at end if before_row=0)."""
    args = argparse.Namespace(
        doc=doc or None,
        open_path=None,
        new=False,
        table=table,
        before_row=before_row,
        values_json=values_json.strip() or None,
    )
    return _run_win_write("word", args.doc, word_tool.cmd_table_insert_row, args, "word_table_insert_row")


@_tool
def word_table_delete_row(table: int, row: int, doc: str = "") -> dict[str, Any]:
    """Delete a 1-based row realtime from an existing Word table."""
    args = argparse.Namespace(doc=doc or None, open_path=None, new=False, table=table, row=row)
    return _run_win_write("word", args.doc, word_tool.cmd_table_delete_row, args, "word_table_delete_row")


@_tool
def word_save(doc: str = "", save_as: str = "") -> dict[str, Any]:
    """Save or SaveAs2 an open Word document."""
    args = argparse.Namespace(doc=doc or None, open_path=None, new=False, save_as=save_as or None)
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.word_save(args))
    with com_context():
        app, d = get_word_document(target=args.doc, strict=True)
        return _json_safe(word_tool.cmd_save(app, d, args))


@_tool
def ppt_inspect(pres: str = "", open_path: str = "", create_new: bool = False) -> dict[str, Any]:
    """Inspect a PowerPoint presentation's slides and shapes."""
    args = argparse.Namespace(pres=pres or None, open_path=open_path or None, new=create_new)
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.ppt_inspect(args))
    with com_context():
        app, p = get_ppt_presentation(target=args.pres, open_path=args.open_path, create_new=args.new)
        return _json_safe(ppt_tool.cmd_inspect(app, p, args))


@_tool
def ppt_read(slide: int, pres: str = "") -> dict[str, Any]:
    """Read text shapes on a 1-based slide in an open PowerPoint presentation."""
    args = argparse.Namespace(pres=pres or None, open_path=None, new=False, slide=slide)
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.ppt_read(args))
    with com_context():
        app, p = get_ppt_presentation(target=args.pres)
        return _json_safe(ppt_tool.cmd_read(app, p, args))


@_tool
def ppt_add_slide(
    layout: int = 2,
    title: str = "",
    body: str = "",
    select: bool = True,
    pres: str = "",
    open_path: str = "",
    create_new: bool = False,
) -> dict[str, Any]:
    """Add a slide realtime to a PowerPoint presentation (1=Title, 2=Title+Content, 12=Blank)."""
    args = argparse.Namespace(
        pres=pres or None,
        open_path=open_path or None,
        new=create_new,
        layout=layout,
        title=title if title != "" else None,
        body=body if body != "" else None,
        select=select,
    )
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.ppt_add_slide(args))
    with com_context():
        app, p, backup = _open_for_write("powerpoint", args.pres, args.open_path, args.new)
        return _with_backup(ppt_tool.cmd_add_slide(app, p, args), backup)


@_tool
def ppt_set_text(slide: int, shape: int, text: str, pres: str = "") -> dict[str, Any]:
    """Update text of a 1-based shape on a slide in PowerPoint."""
    args = argparse.Namespace(pres=pres or None, open_path=None, new=False, slide=slide, shape=shape, text=text)
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.ppt_set_text(args))
    with com_context():
        app, p, backup = _open_for_write("powerpoint", args.pres)
        return _with_backup(ppt_tool.cmd_set_text(app, p, args), backup)


@_tool
def ppt_insert_image(
    slide: int,
    image_path: str,
    left: float = 60.0,
    top: float = 110.0,
    width: float = 0.0,
    height: float = 0.0,
    pres: str = "",
) -> dict[str, Any]:
    """Insert an image realtime onto a 1-based slide in an open PowerPoint presentation."""
    args = argparse.Namespace(
        pres=pres or None,
        open_path=None,
        new=False,
        slide=slide,
        image_path=image_path,
        left=left,
        top=top,
        width=width,
        height=height,
    )
    return _run_win_write("powerpoint", args.pres, ppt_tool.cmd_insert_image, args, "ppt_insert_image")


@_tool
def ppt_insert_textbox(
    slide: int,
    text: str,
    left: float = 60.0,
    top: float = 110.0,
    width: float = 600.0,
    height: float = 120.0,
    font_size: float = 0.0,
    bold: bool | None = None,
    font_color: str = "",
    pres: str = "",
) -> dict[str, Any]:
    """Insert a formatted text box realtime onto a 1-based slide in PowerPoint."""
    args = argparse.Namespace(
        pres=pres or None,
        open_path=None,
        new=False,
        slide=slide,
        text=text,
        left=left,
        top=top,
        width=width,
        height=height,
        font_size=font_size if font_size > 0 else None,
        bold=bold,
        font_color=font_color or None,
    )
    return _run_win_write("powerpoint", args.pres, ppt_tool.cmd_insert_textbox, args, "ppt_insert_textbox")


@_tool
def ppt_insert_table(
    slide: int,
    rows_json: str = "",
    rows: list[list[Any]] | str | None = None,
    left: float = 60.0,
    top: float = 120.0,
    width: float = 840.0,
    height: float = 300.0,
    header_fill: str = "",
    pres: str = "",
) -> dict[str, Any]:
    """Insert a formatted table realtime onto a 1-based slide in PowerPoint."""
    args = argparse.Namespace(
        pres=pres or None,
        open_path=None,
        new=False,
        slide=slide,
        json=_resolve_rows_json(rows_json, rows),
        json_file=None,
        left=left,
        top=top,
        width=width,
        height=height,
        header_fill=header_fill or None,
    )
    return _run_win_write("powerpoint", args.pres, ppt_tool.cmd_insert_table, args, "ppt_insert_table")


@_tool
def ppt_insert_shape(
    slide: int,
    shape_type: str = "rectangle",
    left: float = 60.0,
    top: float = 120.0,
    width: float = 200.0,
    height: float = 100.0,
    text: str = "",
    fill_color: str = "",
    font_color: str = "",
    font_size: float = 0.0,
    bold: bool | None = None,
    pres: str = "",
) -> dict[str, Any]:
    """Insert an AutoShape realtime onto a 1-based slide (rectangle, rounded_rectangle, oval, diamond, triangle, arrow_*, callout)."""
    args = argparse.Namespace(
        pres=pres or None,
        open_path=None,
        new=False,
        slide=slide,
        shape_type=shape_type,
        left=left,
        top=top,
        width=width,
        height=height,
        text=text,
        fill_color=fill_color or None,
        font_color=font_color or None,
        font_size=font_size if font_size > 0 else None,
        bold=bold,
    )
    return _run_win_write("powerpoint", args.pres, ppt_tool.cmd_insert_shape, args, "ppt_insert_shape")


@_tool
def ppt_delete_slide(slide: int, pres: str = "") -> dict[str, Any]:
    """Delete a 1-based slide realtime from an open PowerPoint presentation."""
    args = argparse.Namespace(pres=pres or None, open_path=None, new=False, slide=slide)
    return _run_win_write("powerpoint", args.pres, ppt_tool.cmd_delete_slide, args, "ppt_delete_slide")


@_tool
def ppt_save(pres: str = "", save_as: str = "") -> dict[str, Any]:
    """Save or SaveAs an open PowerPoint presentation."""
    args = argparse.Namespace(pres=pres or None, open_path=None, new=False, save_as=save_as or None)
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.ppt_save(args))
    with com_context():
        app, p = get_ppt_presentation(target=args.pres, strict=True)
        return _json_safe(ppt_tool.cmd_save(app, p, args))


if __name__ == "__main__":
    mcp.run(transport="stdio")
