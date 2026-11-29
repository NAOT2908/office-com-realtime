"""macOS Apple Events (osascript) backend for realtime Microsoft Office automation."""

from __future__ import annotations

import json
import os
import re
import subprocess
from typing import Any

FIELD_SEP = "\x1f"
REC_SEP = "\x1e"

ALIGN_MAP = {
    "left": "horizontal align left",
    "center": "horizontal align center",
    "right": "horizontal align right",
}

PPT_LAYOUT_MAP = {
    1: "slide layout title",
    2: "slide layout text",
    3: "slide layout two column text",
    11: "slide layout title only",
    12: "slide layout blank",
}


def as_str(text: str) -> str:
    """Convert a Python string into a safe AppleScript string expression."""
    if text == "":
        return '""'
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    parts = normalized.split("\n")
    escaped_parts = []
    for part in parts:
        escaped = part.replace("\\", "\\\\").replace('"', '\\"')
        escaped_parts.append(f'"{escaped}"')
    return " & linefeed & ".join(escaped_parts)


def as_value(val: Any) -> str:
    """Convert a Python scalar into an AppleScript literal."""
    if val is None:
        return '""'
    if isinstance(val, bool):
        return "true" if val else "false"
    if isinstance(val, (int, float)):
        return repr(val)
    return as_str(str(val))


def hex_to_rgb(color: str | tuple[int, int, int] | list[int]) -> tuple[int, int, int]:
    """Parse '#RRGGBB' or (R, G, B) into a 0..255 RGB tuple."""
    if isinstance(color, str):
        s = color.strip().lstrip("#")
        if len(s) != 6:
            raise ValueError(f"Invalid hex color: {color!r}. Expected #RRGGBB.")
        r, g, b = int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
    elif isinstance(color, (tuple, list)) and len(color) == 3:
        r, g, b = (int(c) for c in color)
    else:
        raise ValueError(f"Unsupported color format: {color!r}")

    for channel in (r, g, b):
        if not 0 <= channel <= 255:
            raise ValueError(f"RGB channel out of range 0..255: {color!r}")
    return r, g, b


def a1_to_rc(cell: str) -> tuple[int, int]:
    """Convert an A1 reference (e.g. 'B3' or '$B$3') to 1-based (row, col)."""
    m = re.fullmatch(r"\$?([A-Za-z]+)\$?(\d+)", cell.strip())
    if not m:
        raise ValueError(f"Invalid cell reference: {cell!r}")
    col_str, row_str = m.group(1).upper(), m.group(2)
    col = 0
    for ch in col_str:
        col = col * 26 + (ord(ch) - ord("A") + 1)
    return int(row_str), col


def rc_to_a1(row: int, col: int) -> str:
    """Convert 1-based (row, col) to an A1 reference."""
    if row < 1 or col < 1:
        raise ValueError(f"Row and column must be >= 1, got ({row}, {col})")
    letters = []
    c = col
    while c > 0:
        c, rem = divmod(c - 1, 26)
        letters.append(chr(ord("A") + rem))
    return "".join(reversed(letters)) + str(row)


def run_applescript(script: str, timeout: int = 30) -> str:
    """Execute an AppleScript via /usr/bin/osascript and return stdout."""
    proc = subprocess.run(
        ["/usr/bin/osascript", "-"],
        input=script,
        capture_output=True,
        text=True,
        encoding="utf-8",
        timeout=timeout,
    )
    if proc.returncode != 0:
        err = (proc.stderr or proc.stdout or "").strip()
        if "-1743" in err or "Not authorized" in err or "not allowed" in err.lower():
            raise PermissionError(
                "macOS Automation permission denied (-1743). "
                "Open System Settings -> Privacy & Security -> Automation and allow your terminal/IDE "
                "to control Microsoft Excel / Word / PowerPoint."
            )
        raise RuntimeError(f"osascript failed ({proc.returncode}): {err}")
    return proc.stdout.rstrip("\r\n")


def _load_2d_json(json_str: str | None, json_file: str | None, pad_value: Any = None) -> list[list[Any]]:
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
    return [r + [pad_value] * (width - len(r)) for r in data]


def _excel_target_block(workbook: str | None, open_path: str | None, create_new: bool) -> str:
    if open_path:
        abs_path = os.path.abspath(open_path)
        if not os.path.exists(abs_path):
            raise FileNotFoundError(f"File not found: {abs_path}")
        return f"""
        set targetWB to missing value
        set targetPosix to {as_str(abs_path)}
        set targetName to {as_str(os.path.basename(abs_path))}
        repeat with w in workbooks
            try
                if (name of w as text) is targetName or (full name of w as text) is targetPosix then
                    set targetWB to w
                    exit repeat
                end if
            end try
        end repeat
        if targetWB is missing value then
            open workbook workbook file name (POSIX file targetPosix)
            set targetWB to active workbook
        end if
        """
    if create_new:
        return """
        activate
        set targetWB to make new workbook
        """
    if workbook:
        return f"""
        set targetQuery to {as_str(workbook.lower())}
        set targetWB to missing value
        repeat with w in workbooks
            set wName to ""
            set wFull to ""
            try
                set wName to (name of w as text)
            end try
            try
                set wFull to (full name of w as text)
            end try
            ignoring case
                if wName is targetQuery or wFull is targetQuery or wName contains targetQuery or wFull contains targetQuery then
                    set targetWB to w
                    exit repeat
                end if
            end ignoring
        end repeat
        if targetWB is missing value then
            error "No open Excel workbook matching " & {as_str(workbook)} & " was found."
        end if
        """
    return """
        if (count of workbooks) is 0 then
            error "No open Excel workbook found. Open one first, or pass --open <path> / --new."
        end if
        set targetWB to active workbook
    """


def _word_target_block(doc: str | None, open_path: str | None, create_new: bool) -> str:
    if open_path:
        abs_path = os.path.abspath(open_path)
        if not os.path.exists(abs_path):
            raise FileNotFoundError(f"File not found: {abs_path}")
        return f"""
        set targetDoc to missing value
        set targetPosix to {as_str(abs_path)}
        set targetName to {as_str(os.path.basename(abs_path))}
        repeat with d in documents
            try
                if (name of d as text) is targetName or (full name of d as text) is targetPosix then
                    set targetDoc to d
                    exit repeat
                end if
            end try
        end repeat
        if targetDoc is missing value then
            open POSIX file targetPosix
            set targetDoc to active document
        end if
        """
    if create_new:
        return """
        activate
        set targetDoc to make new document
        """
    if doc:
        return f"""
        set targetQuery to {as_str(doc.lower())}
        set targetDoc to missing value
        repeat with d in documents
            set dName to ""
            set dFull to ""
            try
                set dName to (name of d as text)
            end try
            try
                set dFull to (full name of d as text)
            end try
            ignoring case
                if dName is targetQuery or dFull is targetQuery or dName contains targetQuery or dFull contains targetQuery then
                    set targetDoc to d
                    exit repeat
                end if
            end ignoring
        end repeat
        if targetDoc is missing value then
            error "No open Word document matching " & {as_str(doc)} & " was found."
        end if
        """
    return """
        if (count of documents) is 0 then
            error "No open Word document found. Open one first, or pass --open <path> / --new."
        end if
        set targetDoc to active document
    """


def _ppt_target_block(pres: str | None, open_path: str | None, create_new: bool) -> str:
    if open_path:
        abs_path = os.path.abspath(open_path)
        if not os.path.exists(abs_path):
            raise FileNotFoundError(f"File not found: {abs_path}")
        return f"""
        set targetPres to missing value
        set targetPosix to {as_str(abs_path)}
        set targetName to {as_str(os.path.basename(abs_path))}
        repeat with p in presentations
            try
                if (name of p as text) is targetName or (full name of p as text) is targetPosix then
                    set targetPres to p
                    exit repeat
                end if
            end try
        end repeat
        if targetPres is missing value then
            open POSIX file targetPosix
            set targetPres to active presentation
        end if
        """
    if create_new:
        return """
        activate
        set targetPres to make new presentation
        """
    if pres:
        return f"""
        set targetQuery to {as_str(pres.lower())}
        set targetPres to missing value
        repeat with p in presentations
            set pName to ""
            set pFull to ""
            try
                set pName to (name of p as text)
            end try
            try
                set pFull to (full name of p as text)
            end try
            ignoring case
                if pName is targetQuery or pFull is targetQuery or pName contains targetQuery or pFull contains targetQuery then
                    set targetPres to p
                    exit repeat
                end if
            end ignoring
        end repeat
        if targetPres is missing value then
            error "No open PowerPoint presentation matching " & {as_str(pres)} & " was found."
        end if
        """
    return """
        if (count of presentations) is 0 then
            error "No open PowerPoint presentation found. Open one first, or pass --open <path> / --new."
        end if
        set targetPres to active presentation
    """


def _excel_sheet_block(sheet: str | None) -> str:
    if sheet:
        return f'set targetWS to worksheet {as_str(sheet)} of targetWB'
    return "set targetWS to active sheet of targetWB"


def list_office_objects() -> dict[str, list[dict[str, Any]]]:
    """List currently open Excel, Word, and PowerPoint files without launching closed apps."""
    script = """
    set fsep to character id 31
    set rsep to character id 30
    set outLines to {}

    if application "Microsoft Excel" is running then
        tell application "Microsoft Excel"
            set activeName to ""
            try
                set activeName to (name of active workbook as text)
            end try
            repeat with w in workbooks
                set wName to ""
                set wFull to ""
                set sName to ""
                set sCount to 0
                try
                    set wName to (name of w as text)
                end try
                try
                    set wFull to (full name of w as text)
                end try
                try
                    set sName to (name of active sheet of w as text)
                end try
                try
                    set sCount to (count of worksheets of w)
                end try
                set end of outLines to ("excel" & fsep & wName & fsep & wFull & fsep & (wName is activeName) & fsep & sName & fsep & sCount)
            end repeat
        end tell
    end if

    if application "Microsoft Word" is running then
        tell application "Microsoft Word"
            set activeName to ""
            try
                set activeName to (name of active document as text)
            end try
            repeat with d in documents
                set dName to ""
                set dFull to ""
                set pCount to 0
                try
                    set dName to (name of d as text)
                end try
                try
                    set dFull to (full name of d as text)
                end try
                try
                    set pCount to (count of paragraphs of d)
                end try
                set end of outLines to ("word" & fsep & dName & fsep & dFull & fsep & (dName is activeName) & fsep & pCount)
            end repeat
        end tell
    end if

    if application "Microsoft PowerPoint" is running then
        tell application "Microsoft PowerPoint"
            set activeName to ""
            try
                set activeName to (name of active presentation as text)
            end try
            repeat with p in presentations
                set pName to ""
                set pFull to ""
                set slCount to 0
                try
                    set pName to (name of p as text)
                end try
                try
                    set pFull to (full name of p as text)
                end try
                try
                    set slCount to (count of slides of p)
                end try
                set end of outLines to ("powerpoint" & fsep & pName & fsep & pFull & fsep & (pName is activeName) & fsep & slCount)
            end repeat
        end tell
    end if

    set AppleScript's text item delimiters to rsep
    return outLines as text
    """
    raw = run_applescript(script)
    results: dict[str, list[dict[str, Any]]] = {"excel": [], "word": [], "powerpoint": []}
    if not raw:
        return results

    for rec in raw.split(REC_SEP):
        if not rec:
            continue
        parts = rec.split(FIELD_SEP)
        kind = parts[0]
        if kind == "excel" and len(parts) >= 6:
            results["excel"].append(
                {
                    "name": parts[1],
                    "full_name": parts[2],
                    "is_active": parts[3].lower() == "true",
                    "active_sheet": parts[4],
                    "sheet_count": int(parts[5] or 0),
                    "source": "applescript",
                }
            )
        elif kind == "word" and len(parts) >= 5:
            results["word"].append(
                {
                    "name": parts[1],
                    "full_name": parts[2],
                    "is_active": parts[3].lower() == "true",
                    "paragraphs": int(parts[4] or 0),
                    "source": "applescript",
                }
            )
        elif kind == "powerpoint" and len(parts) >= 5:
            results["powerpoint"].append(
                {
                    "name": parts[1],
                    "full_name": parts[2],
                    "is_active": parts[3].lower() == "true",
                    "slides": int(parts[4] or 0),
                    "source": "applescript",
                }
            )
    return results


def _coerce_excel_cell(val: str) -> Any:
    if val == "":
        return None
    if val.lower() == "true":
        return True
    if val.lower() == "false":
        return False
    try:
        f = float(val)
        return int(f) if f.is_integer() and "." not in val else f
    except ValueError:
        return val


def excel_inspect(args: Any) -> dict[str, Any]:
    script = f"""
    set fsep to character id 31
    set rsep to character id 30
    tell application "Microsoft Excel"
        {_excel_target_block(args.workbook, args.open_path, args.new)}
        set wbName to (name of targetWB as text)
        set wbFull to ""
        try
            set wbFull to (full name of targetWB as text)
        end try
        set activeSheetName to (name of active sheet of targetWB as text)
        set selAddr to ""
        try
            set selAddr to (get address of selection)
        end try
        set sheetLines to {{}}
        set idx to 0
        repeat with ws in worksheets of targetWB
            set idx to idx + 1
            set ur to used range of ws
            set urAddr to (get address of ur)
            set rCnt to (count of rows of ur)
            set cCnt to (count of columns of ur)
            set end of sheetLines to ((idx as text) & fsep & (name of ws as text) & fsep & urAddr & fsep & rCnt & fsep & cCnt)
        end repeat
        set AppleScript's text item delimiters to rsep
        set joinedSheets to sheetLines as text
        return wbName & rsep & wbFull & rsep & activeSheetName & rsep & selAddr & rsep & joinedSheets
    end tell
    """
    raw = run_applescript(script)
    parts = raw.split(REC_SEP)
    sheets = []
    for s_rec in parts[4:]:
        if not s_rec:
            continue
        sp = s_rec.split(FIELD_SEP)
        if len(sp) >= 5:
            sheets.append(
                {
                    "index": int(sp[0]),
                    "name": sp[1],
                    "used_range": sp[2].replace("$", ""),
                    "rows": int(sp[3]),
                    "cols": int(sp[4]),
                }
            )
    return {
        "workbook": parts[0],
        "full_name": parts[1],
        "active_sheet": parts[2],
        "active_selection": parts[3].replace("$", "") or None,
        "sheets": sheets,
    }


def excel_read(args: Any) -> dict[str, Any]:
    if args.range:
        range_expr = f"set rng to range {as_str(args.range)} of targetWS"
    else:
        range_expr = f"""
        set ur to used range of targetWS
        set rCnt to count of rows of ur
        set cCnt to count of columns of ur
        if rCnt > {args.max_rows} then set rCnt to {args.max_rows}
        if cCnt > {args.max_cols} then set cCnt to {args.max_cols}
        set firstCell to cell 1 of row 1 of ur
        set lastCell to cell cCnt of row rCnt of ur
        set rng to range ((get address of firstCell) & ":" & (get address of lastCell)) of targetWS
        """
    prop = "formula" if args.formulas else "value"
    script = f"""
    set fsep to character id 31
    set rsep to character id 30
    tell application "Microsoft Excel"
        {_excel_target_block(args.workbook, args.open_path, args.new)}
        {_excel_sheet_block(args.sheet)}
        {range_expr}
        set wbName to (name of targetWB as text)
        set wsName to (name of targetWS as text)
        set rngAddr to (get address of rng)
        set rawData to {prop} of rng
        if class of rawData is not list then
            set rawData to {{{{rawData}}}}
        else if (count of rawData) > 0 and class of (item 1 of rawData) is not list then
            set rawData to {{rawData}}
        end if
        set rowStrings to {{}}
        repeat with r in rawData
            set cellStrings to {{}}
            repeat with v in r
                if v is missing value then
                    set end of cellStrings to ""
                else
                    set end of cellStrings to (v as text)
                end if
            end repeat
            set AppleScript's text item delimiters to fsep
            set end of rowStrings to (cellStrings as text)
        end repeat
        set AppleScript's text item delimiters to rsep
        return wbName & rsep & wsName & rsep & rngAddr & rsep & (rowStrings as text)
    end tell
    """
    raw = run_applescript(script)
    parts = raw.split(REC_SEP)
    data = []
    for row_str in parts[3:]:
        cells = row_str.split(FIELD_SEP)
        if args.formulas:
            data.append(cells)
        else:
            data.append([_coerce_excel_cell(c) for c in cells])
    return {
        "workbook": parts[0],
        "sheet": parts[1],
        "range": parts[2].replace("$", ""),
        "mode": "formulas" if args.formulas else "values",
        "data": data,
    }


def excel_write(args: Any) -> dict[str, Any]:
    rows = _load_2d_json(args.json, args.json_file, pad_value=None)
    n_rows = len(rows)
    n_cols = len(rows[0])
    start_r, start_c = a1_to_rc(args.start)
    end_a1 = rc_to_a1(start_r + n_rows - 1, start_c + n_cols - 1)
    range_ref = args.start.upper() if (n_rows == 1 and n_cols == 1) else f"{args.start.upper()}:{end_a1}"

    if n_rows == 1 and n_cols == 1:
        val_expr = as_value(rows[0][0])
    else:
        as_rows = ["{" + ", ".join(as_value(v) for v in r) + "}" for r in rows]
        val_expr = "{" + ", ".join(as_rows) + "}"

    select_block = "" if args.no_select else "try\nactivate object targetWS\nselect rng\nend try"
    fast_enter = (
        "set screen updating to false\nset calculation to calculation manual"
        if args.fast
        else "set screen updating to true"
    )
    fast_exit = (
        "set calculation to calculation automatic\nset screen updating to true"
        if args.fast
        else ""
    )

    script = f"""
    set rsep to character id 30
    tell application "Microsoft Excel"
        {_excel_target_block(args.workbook, args.open_path, args.new)}
        {_excel_sheet_block(args.sheet)}
        {fast_enter}
        try
            set rng to range {as_str(range_ref)} of targetWS
            set value of rng to {val_expr}
            {select_block}
            set wbName to (name of targetWB as text)
            set wsName to (name of targetWS as text)
            set rngAddr to (get address of rng)
        on error errMsg number errNum
            {fast_exit}
            error errMsg number errNum
        end try
        {fast_exit}
        return wbName & rsep & wsName & rsep & rngAddr
    end tell
    """
    raw = run_applescript(script)
    wb_name, ws_name, addr = raw.split(REC_SEP)[:3]
    return {
        "status": "ok",
        "workbook": wb_name,
        "sheet": ws_name,
        "written_range": addr.replace("$", ""),
        "rows": n_rows,
        "cols": n_cols,
    }


def excel_formula(args: Any) -> dict[str, Any]:
    target_ref = args.range or args.cell
    if not target_ref:
        raise ValueError("Provide --cell or --range.")
    script = f"""
    set rsep to character id 30
    tell application "Microsoft Excel"
        {_excel_target_block(args.workbook, args.open_path, args.new)}
        {_excel_sheet_block(args.sheet)}
        set rng to range {as_str(target_ref)} of targetWS
        set formula of rng to {as_str(args.expr)}
        try
            calculate
        end try
        set val to value of rng
        set valText to ""
        if class of val is list then
            set valText to "[range]"
        else if val is not missing value then
            set valText to (val as text)
        end if
        return (name of targetWS as text) & rsep & (get address of rng) & rsep & valText
    end tell
    """
    raw = run_applescript(script)
    ws_name, addr, val_text = raw.split(REC_SEP)[:3]
    val: Any = val_text if val_text == "[range]" else _coerce_excel_cell(val_text)
    return {
        "status": "ok",
        "sheet": ws_name,
        "range": addr.replace("$", ""),
        "formula": args.expr,
        "value": val,
    }


def excel_format(args: Any) -> dict[str, Any]:
    ops: list[str] = []
    if args.bold:
        ops.append("set bold of font object of rng to true")
    if args.italic:
        ops.append("set italic of font object of rng to true")
    if args.font_name:
        ops.append(f"set name of font object of rng to {as_str(args.font_name)}")
    if args.font_size:
        ops.append(f"set font size of font object of rng to {args.font_size}")
    if args.font_color:
        r, g, b = hex_to_rgb(args.font_color)
        ops.append(f"set color of font object of rng to {{{r}, {g}, {b}}}")
    if args.fill_color:
        r, g, b = hex_to_rgb(args.fill_color)
        ops.append(f"set color of interior object of rng to {{{r}, {g}, {b}}}")
    if args.number_format:
        ops.append(f"set number format of rng to {as_str(args.number_format)}")
    if args.align:
        ops.append(f"set horizontal alignment of rng to {ALIGN_MAP[args.align]}")
    if args.borders:
        ops.append(
            """
            repeat with bEdge in {edge left, edge top, edge bottom, edge right, inside vertical, inside horizontal}
                try
                    set bObj to get border rng which bEdge
                    set line style of bObj to continuous
                    set weight of bObj to border weight thin
                end try
            end repeat
            """
        )
    if args.autofit:
        ops.append("autofit entire column of rng")

    ops_block = "\n".join(ops)
    script = f"""
    set rsep to character id 30
    tell application "Microsoft Excel"
        {_excel_target_block(args.workbook, args.open_path, args.new)}
        {_excel_sheet_block(args.sheet)}
        set rng to range {as_str(args.range)} of targetWS
        {ops_block}
        return (name of targetWS as text) & rsep & (get address of rng)
    end tell
    """
    raw = run_applescript(script)
    ws_name, addr = raw.split(REC_SEP)[:2]
    return {
        "status": "ok",
        "sheet": ws_name,
        "range": addr.replace("$", ""),
    }


def excel_add_sheet(args: Any) -> dict[str, Any]:
    if_exists = "true" if args.if_exists else "false"
    activate = "true" if args.activate else "false"
    script = f"""
    set rsep to character id 30
    tell application "Microsoft Excel"
        {_excel_target_block(args.workbook, args.open_path, args.new)}
        set targetName to {as_str(args.name)}
        set foundWS to missing value
        repeat with ws in worksheets of targetWB
            ignoring case
                if (name of ws as text) is targetName then
                    set foundWS to ws
                    exit repeat
                end if
            end ignoring
        end repeat
        set createdFlag to false
        if foundWS is not missing value then
            if not {if_exists} then
                error "Worksheet " & targetName & " already exists."
            end if
            set targetWS to foundWS
        else
            set lastWS to last worksheet of targetWB
            set targetWS to make new worksheet at after lastWS of targetWB with properties {{name:targetName}}
            set createdFlag to true
        end if
        if {activate} or createdFlag then
            activate object targetWS
        end if
        return (name of targetWB as text) & rsep & (name of targetWS as text) & rsep & (createdFlag as text)
    end tell
    """
    raw = run_applescript(script)
    wb_name, ws_name, created = raw.split(REC_SEP)[:3]
    return {
        "status": "ok",
        "workbook": wb_name,
        "sheet": ws_name,
        "created": created.lower() == "true",
    }


def excel_save(args: Any) -> dict[str, Any]:
    if args.save_as:
        abs_path = os.path.abspath(args.save_as)
        os.makedirs(os.path.dirname(abs_path), exist_ok=True)
        save_stmt = f"save workbook as targetWB filename (POSIX file {as_str(abs_path)})"
    else:
        save_stmt = "save targetWB"
    script = f"""
    set rsep to character id 30
    tell application "Microsoft Excel"
        {_excel_target_block(args.workbook, args.open_path, args.new)}
        {save_stmt}
        set wbFull to ""
        try
            set wbFull to (full name of targetWB as text)
        end try
        return (name of targetWB as text) & rsep & wbFull
    end tell
    """
    raw = run_applescript(script)
    wb_name, wb_full = raw.split(REC_SEP)[:2]
    return {"status": "ok", "workbook": wb_name, "full_name": wb_full}


def word_inspect(args: Any) -> dict[str, Any]:
    script = f"""
    set rsep to character id 30
    tell application "Microsoft Word"
        {_word_target_block(args.doc, args.open_path, args.new)}
        set dFull to ""
        try
            set dFull to (full name of targetDoc as text)
        end try
        return (name of targetDoc as text) & rsep & dFull & rsep & (count of paragraphs of targetDoc) & rsep & (count of tables of targetDoc) & rsep & (count of sections of targetDoc) & rsep & (count of words of targetDoc)
    end tell
    """
    raw = run_applescript(script)
    name, full, p_cnt, t_cnt, s_cnt, w_cnt = raw.split(REC_SEP)[:6]
    return {
        "document": name,
        "full_name": full,
        "paragraphs": int(p_cnt),
        "tables": int(t_cnt),
        "sections": int(s_cnt),
        "words": int(w_cnt),
    }


def word_read(args: Any) -> dict[str, Any]:
    script = f"""
    set fsep to character id 31
    set rsep to character id 30
    tell application "Microsoft Word"
        {_word_target_block(args.doc, args.open_path, args.new)}
        set pTotal to (count of paragraphs of targetDoc)
        set lim to pTotal
        if lim > {args.max_paragraphs} then set lim to {args.max_paragraphs}
        set pLines to {{}}
        repeat with i from 1 to lim
            set p to paragraph i of targetDoc
            set pText to ""
            set pStyle to ""
            try
                set pText to (content of text object of p as text)
            end try
            try
                set pStyle to (name local of style of p as text)
            end try
            set end of pLines to ("P" & fsep & i & fsep & pStyle & fsep & pText)
        end repeat
        set tTotal to (count of tables of targetDoc)
        repeat with tIdx from 1 to tTotal
            set tbl to table tIdx of targetDoc
            set end of pLines to ("T" & fsep & tIdx & fsep & (count of rows of tbl) & fsep & (count of columns of tbl))
        end repeat
        set AppleScript's text item delimiters to rsep
        return (name of targetDoc as text) & rsep & pTotal & rsep & (pLines as text)
    end tell
    """
    raw = run_applescript(script)
    parts = raw.split(REC_SEP)
    paragraphs = []
    tables = []
    for item in parts[2:]:
        if not item:
            continue
        fields = item.split(FIELD_SEP)
        if fields[0] == "P" and len(fields) >= 4:
            paragraphs.append(
                {
                    "index": int(fields[1]),
                    "style": fields[2],
                    "text": fields[3].replace("\r\x07", "").replace("\x07", "").rstrip("\r\n"),
                }
            )
        elif fields[0] == "T" and len(fields) >= 4:
            tables.append({"index": int(fields[1]), "rows": int(fields[2]), "cols": int(fields[3])})
    return {
        "document": parts[0],
        "paragraphs_total": int(parts[1]),
        "paragraphs": paragraphs,
        "tables": tables,
    }


def word_append(args: Any) -> dict[str, Any]:
    style_stmt = ""
    if args.style:
        style_stmt = f"""
        try
            set style of (paragraph -2 of targetDoc) to {as_str(args.style)}
        on error
            try
                set style of (last paragraph of targetDoc) to {as_str(args.style)}
            end try
        end try
        """
    script = f"""
    set rsep to character id 30
    tell application "Microsoft Word"
        {_word_target_block(args.doc, args.open_path, args.new)}
        set endPos to ((end of content of text object of targetDoc) - 1)
        if endPos < 0 then set endPos to 0
        set rng to create range targetDoc start endPos end endPos
        insert text ({as_str(args.text)} & return) at rng
        {style_stmt}
        return (name of targetDoc as text) & rsep & (count of paragraphs of targetDoc)
    end tell
    """
    raw = run_applescript(script)
    name, p_cnt = raw.split(REC_SEP)[:2]
    return {"status": "ok", "document": name, "paragraphs": int(p_cnt)}


def word_replace(args: Any) -> dict[str, Any]:
    rep_mode = "replace all" if args.replace_all else "replace one"
    match_case = "true" if args.match_case else "false"
    script = f"""
    set rsep to character id 30
    tell application "Microsoft Word"
        {_word_target_block(args.doc, args.open_path, args.new)}
        set fObj to find object of text object of targetDoc
        clear formatting fObj
        set matched to (execute find fObj find text {as_str(args.find)} match case {match_case} match whole word false match wildcards false replace with {as_str(args.replace)} replace {rep_mode})
        return (name of targetDoc as text) & rsep & (matched as text)
    end tell
    """
    raw = run_applescript(script)
    name, matched = raw.split(REC_SEP)[:2]
    return {
        "status": "ok",
        "document": name,
        "matched": matched.lower() == "true",
        "replace_all": args.replace_all,
    }


def word_add_table(args: Any) -> dict[str, Any]:
    rows = _load_2d_json(args.json, args.json_file, pad_value="")
    n_rows = len(rows)
    n_cols = len(rows[0])
    fill_stmts = []
    header_rgb = hex_to_rgb(args.header_fill) if args.header_fill else None
    for r_idx, row in enumerate(rows, start=1):
        for c_idx, val in enumerate(row, start=1):
            text_val = "" if val is None else str(val)
            fill_stmts.append(
                f"set content of text object of (cell {c_idx} of row {r_idx} of tbl) to {as_str(text_val)}"
            )
            if r_idx == 1 and header_rgb is not None:
                r, g, b = header_rgb
                fill_stmts.append(
                    f"set background pattern color of shading of (cell {c_idx} of row 1 of tbl) to {{{r}, {g}, {b}}}"
                )
                fill_stmts.append(
                    f"set bold of font object of text object of (cell {c_idx} of row 1 of tbl) to true"
                )
    cells_block = "\n".join(fill_stmts)
    script = f"""
    set rsep to character id 30
    tell application "Microsoft Word"
        {_word_target_block(args.doc, args.open_path, args.new)}
        set endPos to ((end of content of text object of targetDoc) - 1)
        if endPos < 0 then set endPos to 0
        set rng to create range targetDoc start endPos end endPos
        set tbl to make new table at rng with properties {{number of rows:{n_rows}, number of columns:{n_cols}}}
        {cells_block}
        return (name of targetDoc as text) & rsep & (count of tables of targetDoc)
    end tell
    """
    raw = run_applescript(script)
    name, t_cnt = raw.split(REC_SEP)[:2]
    return {
        "status": "ok",
        "document": name,
        "table_index": int(t_cnt),
        "rows": n_rows,
        "cols": n_cols,
    }


def word_save(args: Any) -> dict[str, Any]:
    if args.save_as:
        abs_path = os.path.abspath(args.save_as)
        os.makedirs(os.path.dirname(abs_path), exist_ok=True)
        save_stmt = f"save as targetDoc file name (POSIX file {as_str(abs_path)})"
    else:
        save_stmt = "save targetDoc"
    script = f"""
    set rsep to character id 30
    tell application "Microsoft Word"
        {_word_target_block(args.doc, args.open_path, args.new)}
        {save_stmt}
        set dFull to ""
        try
            set dFull to (full name of targetDoc as text)
        end try
        return (name of targetDoc as text) & rsep & dFull
    end tell
    """
    raw = run_applescript(script)
    name, full = raw.split(REC_SEP)[:2]
    return {"status": "ok", "document": name, "full_name": full}


def ppt_inspect(args: Any) -> dict[str, Any]:
    script = f"""
    set fsep to character id 31
    set rsep to character id 30
    tell application "Microsoft PowerPoint"
        {_ppt_target_block(args.pres, args.open_path, args.new)}
        set pFull to ""
        try
            set pFull to (full name of targetPres as text)
        end try
        set sCount to (count of slides of targetPres)
        set shapeLines to {{}}
        repeat with sIdx from 1 to sCount
            set sl to slide sIdx of targetPres
            set shCount to (count of shapes of sl)
            repeat with shIdx from 1 to shCount
                set sh to shape shIdx of sl
                set shName to (name of sh as text)
                set hasTxt to false
                set txtVal to ""
                try
                    if has text frame of sh then
                        if has text of text frame of sh then
                            set hasTxt to true
                            set txtVal to (content of text range of text frame of sh as text)
                        end if
                    end if
                end try
                set end of shapeLines to ((sIdx as text) & fsep & shIdx & fsep & shName & fsep & (hasTxt as text) & fsep & txtVal)
            end repeat
        end repeat
        set AppleScript's text item delimiters to rsep
        return (name of targetPres as text) & rsep & pFull & rsep & sCount & rsep & (shapeLines as text)
    end tell
    """
    raw = run_applescript(script)
    parts = raw.split(REC_SEP)
    s_count = int(parts[2] or 0)
    slides_map: dict[int, list[dict[str, Any]]] = {i: [] for i in range(1, s_count + 1)}
    for rec in parts[3:]:
        if not rec:
            continue
        fields = rec.split(FIELD_SEP)
        if len(fields) >= 5:
            s_idx = int(fields[0])
            has_txt = fields[3].lower() == "true"
            txt = fields[4] if has_txt else None
            preview = (txt[:80] + "...") if (txt and len(txt) > 80) else txt
            slides_map.setdefault(s_idx, []).append(
                {
                    "index": int(fields[1]),
                    "name": fields[2],
                    "has_text": has_txt,
                    "preview": preview,
                }
            )
    return {
        "presentation": parts[0],
        "full_name": parts[1],
        "slide_count": s_count,
        "slides": [{"slide": i, "shapes": slides_map.get(i, [])} for i in range(1, s_count + 1)],
    }


def ppt_read(args: Any) -> dict[str, Any]:
    script = f"""
    set fsep to character id 31
    set rsep to character id 30
    tell application "Microsoft PowerPoint"
        {_ppt_target_block(args.pres, args.open_path, args.new)}
        set sCount to (count of slides of targetPres)
        if {args.slide} < 1 or {args.slide} > sCount then
            error "Slide " & {args.slide} & " out of range (1.." & sCount & ")."
        end if
        set sl to slide {args.slide} of targetPres
        set itemsList to {{}}
        repeat with shIdx from 1 to (count of shapes of sl)
            set sh to shape shIdx of sl
            set txtVal to ""
            set hasTxt to false
            try
                if has text frame of sh then
                    if has text of text frame of sh then
                        set hasTxt to true
                        set txtVal to (content of text range of text frame of sh as text)
                    end if
                end if
            end try
            set end of itemsList to ((shIdx as text) & fsep & (name of sh as text) & fsep & (hasTxt as text) & fsep & txtVal)
        end repeat
        set AppleScript's text item delimiters to rsep
        return (name of targetPres as text) & rsep & (itemsList as text)
    end tell
    """
    raw = run_applescript(script)
    parts = raw.split(REC_SEP)
    shapes = []
    for rec in parts[1:]:
        if not rec:
            continue
        fields = rec.split(FIELD_SEP)
        if len(fields) >= 4:
            shapes.append(
                {
                    "shape_index": int(fields[0]),
                    "name": fields[1],
                    "text": fields[3] if fields[2].lower() == "true" else None,
                }
            )
    return {"presentation": parts[0], "slide": args.slide, "shapes": shapes}


def ppt_add_slide(args: Any) -> dict[str, Any]:
    layout_enum = PPT_LAYOUT_MAP.get(args.layout, "slide layout text")
    title_stmt = ""
    if args.title is not None:
        title_stmt = f"""
        try
            set content of text range of text frame of (shape 1 of newSlide) to {as_str(args.title)}
        end try
        """
    body_stmt = ""
    if args.body is not None:
        body_stmt = f"""
        try
            if (count of shapes of newSlide) >= 2 then
                set content of text range of text frame of (shape 2 of newSlide) to {as_str(args.body)}
            end if
        end try
        """
    select_stmt = "try\ngo to slide (view of active window) number newIdx\nend try" if args.select else ""

    script = f"""
    set rsep to character id 30
    tell application "Microsoft PowerPoint"
        {_ppt_target_block(args.pres, args.open_path, args.new)}
        set newSlide to make new slide at end of targetPres with properties {{layout:{layout_enum}}}
        set newIdx to (count of slides of targetPres)
        {title_stmt}
        {body_stmt}
        {select_stmt}
        return (name of targetPres as text) & rsep & newIdx
    end tell
    """
    raw = run_applescript(script)
    name, new_idx = raw.split(REC_SEP)[:2]
    return {
        "status": "ok",
        "presentation": name,
        "slide": int(new_idx),
        "layout": args.layout,
    }


def ppt_set_text(args: Any) -> dict[str, Any]:
    script = f"""
    set rsep to character id 30
    tell application "Microsoft PowerPoint"
        {_ppt_target_block(args.pres, args.open_path, args.new)}
        set sl to slide {args.slide} of targetPres
        set sh to shape {args.shape} of sl
        set content of text range of text frame of sh to {as_str(args.text)}
        try
            go to slide (view of active window) number {args.slide}
        end try
        return (name of targetPres as text)
    end tell
    """
    name = run_applescript(script)
    return {
        "status": "ok",
        "presentation": name,
        "slide": args.slide,
        "shape": args.shape,
    }


def ppt_save(args: Any) -> dict[str, Any]:
    if args.save_as:
        abs_path = os.path.abspath(args.save_as)
        os.makedirs(os.path.dirname(abs_path), exist_ok=True)
        save_stmt = f"save targetPres in (POSIX file {as_str(abs_path)})"
    else:
        save_stmt = "save targetPres"
    script = f"""
    set rsep to character id 30
    tell application "Microsoft PowerPoint"
        {_ppt_target_block(args.pres, args.open_path, args.new)}
        {save_stmt}
        set pFull to ""
        try
            set pFull to (full name of targetPres as text)
        end try
        return (name of targetPres as text) & rsep & pFull
    end tell
    """
    raw = run_applescript(script)
    name, full = raw.split(REC_SEP)[:2]
    return {"status": "ok", "presentation": name, "full_name": full}
