---
name: office-com-realtime
description: >-
  Automate Microsoft Excel, Word, and PowerPoint live via Windows COM and the
  Running Object Table (ROT) using win32com and Python. Use whenever the user
  wants realtime on-screen edits, wants to work on an already-open Office file
  without closing it, or mentions COM, ROT, win32com, live formulas, charts,
  PivotTables, formatting, or Office automation on Windows.
---

# Office COM / ROT Realtime Skill

Operate directly on **currently open** Microsoft Excel, Word, and PowerPoint
windows using Windows COM and the Running Object Table (ROT) so every edit
appears live on the user's screen without file-locking errors.

## Python Interpreter

Always run scripts with the skill's isolated `pywin32` environment (inside this skill's directory, typically `$env:USERPROFILE\.gemini\config\skills\office-com-realtime`):

```powershell
& "$env:USERPROFILE\.gemini\config\skills\office-com-realtime\.venv\Scripts\python.exe"
```

If `.venv` is ever missing on a machine, recreate it inside the skill directory with `uv` or standard `python`:

```powershell
cd "$env:USERPROFILE\.gemini\config\skills\office-com-realtime"
uv venv .venv --python 3.12
uv pip install --python .\.venv\Scripts\python.exe -r requirements.txt
# Or without uv:
# python -m venv .venv
# .\.venv\Scripts\pip.exe install -r requirements.txt
```

## Standard Workflow

1. **Discover open Office files in ROT** before touching anything:
   ```powershell
   $skillDir = "$env:USERPROFILE\.gemini\config\skills\office-com-realtime"
   & "$skillDir\.venv\Scripts\python.exe" "$skillDir\scripts\com_rot.py" list
   ```
2. **Inspect the target file** to see exact sheets, used ranges, paragraph counts, or slide shapes:
   - Excel: `scripts/excel_tool.py --workbook "<name>" inspect`
   - Word: `scripts/word_tool.py --doc "<name>" inspect`
   - PowerPoint: `scripts/ppt_tool.py --pres "<name>" inspect`
3. **Edit realtime**:
   - Use `excel_tool.py`, `word_tool.py`, or `ppt_tool.py` for reading, writing 2D data blocks, formulas, formatting, tables, find/replace, and adding slides.
   - For advanced tasks (Excel Charts, PivotTables, Conditional Formatting, VBA macros, complex Word/PowerPoint shapes or images), write a short inline/scratch Python script importing `com_rot` (`sys.path.insert(0, os.path.expandvars(r"%USERPROFILE%\.gemini\config\skills\office-com-realtime\scripts"))`).
4. **Verify**: Read back calculated Excel values, Word text, or PowerPoint slide shapes after editing to confirm formulas and layout succeeded.

## Core Rules

* **Never silently fall back to `openpyxl`, `python-docx`, or `python-pptx`** when the user asks for realtime COM/ROT editing or has the file open on screen.
* **Write Excel ranges in 2D batches** (`ws.Range(start, end).Value = tuple_of_tuples`) rather than cell-by-cell loops. For very large tables (>500 rows), pass `--fast` or use `excel_batch_mode(app, realtime=False)` so `ScreenUpdating` and `Calculation` are safely restored afterward.
* **Convert colors with `rgb_to_ole("#RRGGBB")`**: Windows COM uses BGR OLE integers (`R + (G << 8) + (B << 16)`), not RGB hex.
* **Wrap COM calls with `com_retry(...)`**: If the user is actively typing in an Excel cell, Office returns `RPC_E_CALL_REJECTED` (`-2147418111`); `com_retry` retries cleanly and reports an actionable message if still busy.
* **Never call `app.Quit()` on the user's Office instance** and never set `app.Visible = False` on a session the user is watching. Only close/quit instances you explicitly spawned in isolation for automated testing.

## Reference Guides

* [Excel COM Reference](./references/excel-com.md) — 2D writes, formulas/`Formula2`, formatting, borders, Charts, PivotTables, FreezePanes.
* [Word COM Reference](./references/word-com.md) — paragraphs, styles, tables, `\r\x07` cleanup, `Find.Execute`, images, headers/footers.
* [PowerPoint COM Reference](./references/powerpoint-com.md) — slide layouts, `Shapes`, navigating `ActiveWindow.View.GotoSlide`, tables, pictures.
* [ROT & COM Troubleshooting](./references/rot-troubleshooting.md) — `RPC_E_CALL_REJECTED`, multi-instance Excel, UAC elevation mismatch, orphan process prevention.
