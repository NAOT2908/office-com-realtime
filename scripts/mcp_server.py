"""Cross-platform Stdio MCP Server for realtime Microsoft Office automation (Windows COM/ROT & macOS AppleScript)."""

from __future__ import annotations

import argparse
import ctypes
import json
import os
import sys
from typing import Any

try:
    from mcp.server.mcpserver import MCPServer
except ImportError:  # Fallback for mcp 1.x
    from mcp.server.fastmcp import FastMCP as MCPServer  # type: ignore[no-redef]

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from com_rot import (  # noqa: E402
    IS_MACOS,
    IS_WINDOWS,
    com_context,
    com_retry,
    excel_batch_mode,
    get_excel_workbook,
    get_ppt_presentation,
    get_word_document,
    list_rot_office_objects,
    rgb_to_ole,
)
import excel_tool  # noqa: E402
import ppt_tool  # noqa: E402
import word_tool  # noqa: E402

mcp = MCPServer("office-com-realtime")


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


@mcp.tool()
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


@mcp.tool()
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


@mcp.tool()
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


@mcp.tool()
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
) -> dict[str, Any]:
    """Write a 2D array starting at a cell (pass rows_json as a JSON 2D array string e.g. '[[\"A\",1]]')."""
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
    )
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.excel_write(args))
    with com_context():
        app, wb = get_excel_workbook(target=args.workbook, open_path=args.open_path, create_new=args.new)
        return _json_safe(excel_tool.cmd_write(app, wb, args))


@mcp.tool()
def excel_formula(
    expr: str,
    cell: str = "",
    cell_range: str = "",
    sheet: str = "",
    workbook: str = "",
) -> dict[str, Any]:
    """Write a live Excel formula to a cell or range and evaluate it."""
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
        app, wb = get_excel_workbook(target=args.workbook)
        return _json_safe(excel_tool.cmd_formula(app, wb, args))


@mcp.tool()
def excel_format(
    cell_range: str,
    sheet: str = "",
    workbook: str = "",
    bold: bool = False,
    italic: bool = False,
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
    """Format an Excel range realtime (fonts, colors, borders, alignment, number format, AutoFit, AutoFilter, FreezePanes)."""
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
        autofit=autofit,
        fast=False,
    )
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.excel_format(args))

    with com_context():
        app, wb = get_excel_workbook(target=args.workbook)
        res = excel_tool.cmd_format(app, wb, args)
        ws = wb.Worksheets(sheet) if sheet else wb.ActiveSheet
        rng = com_retry(lambda: ws.Range(cell_range))

        with excel_batch_mode(app, realtime=True):
            if border_color and borders:
                ole_border = rgb_to_ole(border_color)
                for edge in excel_tool.BORDER_EDGES:
                    try:
                        rng.Borders(edge).Color = ole_border
                    except Exception:
                        pass
            if row_height > 0:
                com_retry(lambda: setattr(rng.Rows, "RowHeight", row_height))
            if autofit and autofit_padding > 0:
                for col_idx in range(1, int(rng.Columns.Count) + 1):
                    col = rng.Columns(col_idx)
                    col.ColumnWidth = float(col.ColumnWidth) + autofit_padding
            if autofilter:
                try:
                    if not bool(ws.AutoFilterMode):
                        rng.AutoFilter()
                except Exception:
                    pass
            if freeze_cell:
                try:
                    ws.Activate()
                    ws.Range(freeze_cell).Select()
                    app.ActiveWindow.FreezePanes = True
                except Exception:
                    pass
        return _json_safe(res)


@mcp.tool()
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
        app, wb = get_excel_workbook(target=args.workbook)
        return _json_safe(excel_tool.cmd_add_sheet(app, wb, args))


@mcp.tool()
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
        app, wb = get_excel_workbook(target=workbook or None)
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
        return _json_safe(
            {
                "status": "ok",
                "workbook": str(wb.Name),
                "sheet": str(ws.Name),
                "chart_name": str(chart_shape.Name),
                "source_range": source_range,
            }
        )


@mcp.tool()
def excel_save(workbook: str = "", save_as: str = "") -> dict[str, Any]:
    """Save or SaveAs an open Excel workbook."""
    args = argparse.Namespace(workbook=workbook or None, open_path=None, new=False, save_as=save_as or None)
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.excel_save(args))
    with com_context():
        app, wb = get_excel_workbook(target=args.workbook)
        return _json_safe(excel_tool.cmd_save(app, wb, args))


@mcp.tool()
def word_inspect(doc: str = "", open_path: str = "", create_new: bool = False) -> dict[str, Any]:
    """Inspect a Word document's paragraph, table, section, and word counts."""
    args = argparse.Namespace(doc=doc or None, open_path=open_path or None, new=create_new)
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.word_inspect(args))
    with com_context():
        app, d = get_word_document(target=args.doc, open_path=args.open_path, create_new=args.new)
        return _json_safe(word_tool.cmd_inspect(app, d, args))


@mcp.tool()
def word_read(doc: str = "", max_paragraphs: int = 50) -> dict[str, Any]:
    """Read paragraphs and table summaries from an open Word document."""
    args = argparse.Namespace(doc=doc or None, open_path=None, new=False, max_paragraphs=max_paragraphs)
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.word_read(args))
    with com_context():
        app, d = get_word_document(target=args.doc)
        return _json_safe(word_tool.cmd_read(app, d, args))


@mcp.tool()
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
        app, d = get_word_document(target=args.doc, open_path=args.open_path, create_new=args.new)
        return _json_safe(word_tool.cmd_append(app, d, args))


@mcp.tool()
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
        app, d = get_word_document(target=args.doc)
        return _json_safe(word_tool.cmd_replace(app, d, args))


@mcp.tool()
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
        app, d = get_word_document(target=args.doc)
        return _json_safe(word_tool.cmd_add_table(app, d, args))


@mcp.tool()
def word_save(doc: str = "", save_as: str = "") -> dict[str, Any]:
    """Save or SaveAs2 an open Word document."""
    args = argparse.Namespace(doc=doc or None, open_path=None, new=False, save_as=save_as or None)
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.word_save(args))
    with com_context():
        app, d = get_word_document(target=args.doc)
        return _json_safe(word_tool.cmd_save(app, d, args))


@mcp.tool()
def ppt_inspect(pres: str = "", open_path: str = "", create_new: bool = False) -> dict[str, Any]:
    """Inspect a PowerPoint presentation's slides and shapes."""
    args = argparse.Namespace(pres=pres or None, open_path=open_path or None, new=create_new)
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.ppt_inspect(args))
    with com_context():
        app, p = get_ppt_presentation(target=args.pres, open_path=args.open_path, create_new=args.new)
        return _json_safe(ppt_tool.cmd_inspect(app, p, args))


@mcp.tool()
def ppt_read(slide: int, pres: str = "") -> dict[str, Any]:
    """Read text shapes on a 1-based slide in an open PowerPoint presentation."""
    args = argparse.Namespace(pres=pres or None, open_path=None, new=False, slide=slide)
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.ppt_read(args))
    with com_context():
        app, p = get_ppt_presentation(target=args.pres)
        return _json_safe(ppt_tool.cmd_read(app, p, args))


@mcp.tool()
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
        app, p = get_ppt_presentation(target=args.pres, open_path=args.open_path, create_new=args.new)
        return _json_safe(ppt_tool.cmd_add_slide(app, p, args))


@mcp.tool()
def ppt_set_text(slide: int, shape: int, text: str, pres: str = "") -> dict[str, Any]:
    """Update text of a 1-based shape on a slide in PowerPoint."""
    args = argparse.Namespace(pres=pres or None, open_path=None, new=False, slide=slide, shape=shape, text=text)
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.ppt_set_text(args))
    with com_context():
        app, p = get_ppt_presentation(target=args.pres)
        return _json_safe(ppt_tool.cmd_set_text(app, p, args))


@mcp.tool()
def ppt_save(pres: str = "", save_as: str = "") -> dict[str, Any]:
    """Save or SaveAs an open PowerPoint presentation."""
    args = argparse.Namespace(pres=pres or None, open_path=None, new=False, save_as=save_as or None)
    if IS_MACOS:
        import mac_osa

        return _json_safe(mac_osa.ppt_save(args))
    with com_context():
        app, p = get_ppt_presentation(target=args.pres)
        return _json_safe(ppt_tool.cmd_save(app, p, args))


if __name__ == "__main__":
    mcp.run(transport="stdio")
