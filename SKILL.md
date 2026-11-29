---
name: office-com-realtime
description: >-
  Automate Microsoft Excel, Word, and PowerPoint live on screen across Windows
  (COM / ROT via win32com) and macOS (Apple Events via osascript). Use whenever
  the user wants realtime on-screen edits, wants to work on an already-open
  Office file without closing it, or mentions COM, ROT, win32com, AppleScript,
  live formulas, charts, PivotTables, formatting, or Office automation.
---

# Office Realtime Skill (Windows COM/ROT & macOS AppleScript)

Operate directly on **currently open** Microsoft Excel, Word, and PowerPoint
windows so every edit appears live on the user's screen without file-locking
errors:

* **Windows (`win32`)**: COM + Running Object Table (ROT) via `pywin32`.
* **macOS (`darwin`)**: Apple Events via `/usr/bin/osascript` (Python stdlib for CLI; `mcp` only if running the MCP server).

## Transport Priority: Prefer MCP Tools First

If the `office-com-realtime` **MCP server tools** (`office_list`, `office_backup`, `excel_inspect`, `excel_read`, `excel_write`, `excel_formula`, `excel_format`, `excel_add_sheet`, `excel_add_chart`, `excel_save`, `word_*`, `ppt_*`) are available in your toolset, **always use them first** instead of shelling out via `run_command`.

Why: On Windows, `run_command` may execute inside an isolated Windows Desktop (`WinSta0\exebox-*`) where ROT/COM cannot see the user's interactive Office windows on `WinSta0\Default`. The MCP server is spawned directly by the Antigravity Language Server on the user's desktop, giving true live realtime access.

Fall back to the CLI scripts below only if the MCP server is not connected or when writing custom Windows COM scripts (e.g., PivotTables or VBA).

## Python Interpreter (CLI Fallback)

### Windows

Always run CLI scripts with the skill's isolated `.venv`:

```powershell
$skillDir = "$env:USERPROFILE\.gemini\config\skills\office-com-realtime"
& "$skillDir\.venv\Scripts\python.exe" "$skillDir\scripts\com_rot.py" list
```

If `.venv` is missing on a Windows machine, recreate it inside the skill directory:

```powershell
cd "$env:USERPROFILE\.gemini\config\skills\office-com-realtime"
uv venv .venv --python 3.12
uv pip install --python .\.venv\Scripts\python.exe -r requirements.txt
# Or without uv:
# python -m venv .venv
# .\.venv\Scripts\pip.exe install -r requirements.txt
```

### macOS

Run CLI scripts directly with `python3` (no `.venv` required for CLI; create `.venv` with `mcp>=1.2.0` if enabling the MCP server):

```bash
python3 "$HOME/.gemini/config/skills/office-com-realtime/scripts/com_rot.py" list
```

## Standard Workflow

1. **Discover open Office files** before touching anything:
   - MCP: call `office_list()`
   - CLI fallback: `scripts/com_rot.py list`
2. **Inspect the target file** to see exact sheets, used ranges, paragraph counts, or slide shapes:
   - MCP: `excel_inspect`, `word_inspect`, `ppt_inspect`
   - CLI fallback: `excel_tool.py inspect`, `word_tool.py inspect`, `ppt_tool.py inspect`
3. **Edit realtime**:
   - Use MCP tools (`excel_write`, `excel_formula`, `excel_format`, `excel_add_chart`, `word_append`, `word_add_table`, `ppt_add_slide`, etc.) or the matching CLI subcommands.
   - For advanced Windows-only features (PivotTables, Conditional Formatting, VBA), import `com_rot` (`sys.path.insert(0, os.path.expandvars(r"%USERPROFILE%\.gemini\config\skills\office-com-realtime\scripts"))`).
4. **Verify**: Read back calculated Excel values, Word text, or PowerPoint slide shapes after editing to confirm formulas and layout succeeded.

## Safety Rules (edits cannot be undone with Ctrl+Z)

COM edits clear Office's Undo history, so these rules protect the user's open files:

* **Always name the target file on writes.** Pass `workbook` / `doc` / `pres` using the exact name from `office_list()` (e.g. `"Sales_2026.xlsx"`). Write tools refuse to guess when more than one document is open, and refuse a vague name that matches several files. If you get `AmbiguousTargetError`, re-run `office_list()` and retry with the exact name; never fall back to "whatever is active".
* **Backups are automatic.** Before the first edit of a document (then at most every 10 minutes), the server saves a copy to `~/.office-com-realtime/backups/` and returns it as `backup` in the result. Call `office_backup(app, target)` yourself before large or risky changes (bulk replace, rewriting a sheet, deleting content). If `backup.status` is `failed`, tell the user before making large edits. Word backups of unsaved documents contain the body only, without headers/footers.
* **Keep codes and IDs as text.** `excel_write` converts `"001"`, `"1/2"` and 16+ digit numbers unless told otherwise. For code/ID/barcode/phone/tax-number columns (e.g. Odoo `default_code`, `barcode`, `ref`), pass `text_columns="A,D"` (sheet column letters) or `as_text=true`. If the result contains `warnings`, fix the write instead of ignoring them.
* **Undo a bad write** by writing the returned `previous` array back to `written_range`. For larger ranges, or for format/structure changes, point the user to the `backup` file.
* **Formulas**: `excel_formula` writes via `Formula2`, so dynamic arrays (`FILTER`, `UNIQUE`, `SORT`) spill; the result reports `spill_range`. Leave room below/right of the cell for the spill.
* **Reads can be truncated.** If `excel_read` returns `truncated: true`, read the remaining rows with an explicit `cell_range` before drawing conclusions.
* **Formatting**: in `excel_format`, omit `bold`/`italic` to leave them unchanged and pass `false` to remove them.

## Core Rules

* **Never silently fall back to `openpyxl`, `python-docx`, or `python-pptx`** when the user asks for realtime editing or has the file open on screen.
* **Write Excel ranges in 2D batches** rather than cell-by-cell loops. For large tables (>500 rows), pass `fast=True` / `--fast` so `ScreenUpdating` and `Calculation` are temporarily suspended and safely restored afterward.
* **Color formats differ by OS**: MCP tools and `excel_tool.py` / `word_tool.py` accept `#RRGGBB` everywhere; in custom scripts, use `com_rot.rgb_to_ole()` on Windows (BGR integer) and `mac_osa.hex_to_rgb()` on macOS (`{R, G, B}`).
* **Handle transient busy/permission errors cleanly**:
  * Windows: `com_retry` handles `RPC_E_CALL_REJECTED` (`-2147418111`) if Excel is in cell Edit Mode.
  * macOS: `-1743` means Automation permission needs to be granted in *System Settings -> Privacy & Security -> Automation*.
* **Never quit the user's Office application** or hide a window they are actively viewing.

## Default Formatting Preferences

* **Font**: Default to **`Arial`** across Excel, Word, and PowerPoint (`11pt` bold for table headers, `10pt` for data rows) unless the user specifies another font or an existing document template requires preserving its font.
* **Clean tables**: Use a bold high-contrast header (e.g. `#1F4E79` navy fill with `#FFFFFF` text), subtle alternating zebra rows (`#F4F7FB` / `#FFFFFF`), thin borders (`#D0D7DE`), `AutoFit` with extra padding (`+4`), `AutoFilter`, and `FreezePanes` on row 2 (`A2`) for data tables.
* **Import templates**: Keep row-1 column headers intact (do not insert a title banner row above row 1) when editing structured import templates such as Odoo `.xlsx` files.
* **Protected View tip (Windows)**: If a file opened from `Downloads` is locked on disk yet invisible to `office_list()`, check if Excel opened it in **Protected View** — ask the user to click *Enable Editing*.

## Reference Guides

* [Excel COM Reference (Windows)](./references/excel-com.md) — 2D writes, formulas/`Formula2`, formatting, borders, Charts, PivotTables, FreezePanes.
* [Word COM Reference (Windows)](./references/word-com.md) — paragraphs, styles, tables, `\r\x07` cleanup, `Find.Execute`, images, headers/footers.
* [PowerPoint COM Reference (Windows)](./references/powerpoint-com.md) — slide layouts, `Shapes`, navigating `ActiveWindow.View.GotoSlide`, tables, pictures.
* [ROT & COM Troubleshooting (Windows)](./references/rot-troubleshooting.md) — `RPC_E_CALL_REJECTED`, multi-instance Excel, UAC elevation mismatch, isolated desktop, orphan process prevention.
* [macOS AppleScript Reference](./references/macos-applescript.md) — Automation permissions (`-1743`), custom `osascript` snippets, Windows vs macOS differences.
