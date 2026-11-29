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
* **macOS (`darwin`)**: Apple Events via `/usr/bin/osascript` (Python stdlib only — no extra packages required).

## Python Interpreter

### Windows

Always run scripts with the skill's isolated `pywin32` `.venv`:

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

Run directly with `python3` (no `.venv` or `pip install` needed; uses `scripts/mac_osa.py` automatically):

```bash
python3 "$HOME/.gemini/config/skills/office-com-realtime/scripts/com_rot.py" list
```

## Standard Workflow

1. **Discover open Office files** before touching anything:
   - Windows: `& "$skillDir\.venv\Scripts\python.exe" "$skillDir\scripts\com_rot.py" list`
   - macOS: `python3 "$HOME/.gemini/config/skills/office-com-realtime/scripts/com_rot.py" list`
2. **Inspect the target file** to see exact sheets, used ranges, paragraph counts, or slide shapes:
   - Excel: `scripts/excel_tool.py --workbook "<name>" inspect`
   - Word: `scripts/word_tool.py --doc "<name>" inspect`
   - PowerPoint: `scripts/ppt_tool.py --pres "<name>" inspect`
3. **Edit realtime**:
   - Use `excel_tool.py`, `word_tool.py`, or `ppt_tool.py` for reading, writing 2D data blocks, formulas, formatting, tables, find/replace, and adding slides (same CLI flags on both Windows and macOS).
   - For advanced tasks on Windows (Charts, PivotTables, Conditional Formatting, VBA), write a short script importing `com_rot` (`sys.path.insert(0, os.path.expandvars(r"%USERPROFILE%\.gemini\config\skills\office-com-realtime\scripts"))`).
   - For custom AppleScript on macOS, import `run_applescript` / `as_str` from `mac_osa`.
4. **Verify**: Read back calculated Excel values, Word text, or PowerPoint slide shapes after editing to confirm formulas and layout succeeded.

## Core Rules

* **Never silently fall back to `openpyxl`, `python-docx`, or `python-pptx`** when the user asks for realtime editing or has the file open on screen.
* **Write Excel ranges in 2D batches** rather than cell-by-cell loops. For large tables (>500 rows), pass `--fast` so `ScreenUpdating` and `Calculation` are temporarily suspended and safely restored afterward.
* **Color formats differ by OS**: `excel_tool.py` / `word_tool.py` accept `#RRGGBB` everywhere; in custom scripts, use `com_rot.rgb_to_ole()` on Windows (BGR integer) and `mac_osa.hex_to_rgb()` on macOS (`{R, G, B}`).
* **Handle transient busy/permission errors cleanly**:
  * Windows: `com_retry` handles `RPC_E_CALL_REJECTED` (`-2147418111`) if Excel is in cell Edit Mode.
  * macOS: `-1743` means Automation permission needs to be granted in *System Settings -> Privacy & Security -> Automation*.
* **Never quit the user's Office application** or hide a window they are actively viewing.

## Reference Guides

* [Excel COM Reference (Windows)](./references/excel-com.md) — 2D writes, formulas/`Formula2`, formatting, borders, Charts, PivotTables, FreezePanes.
* [Word COM Reference (Windows)](./references/word-com.md) — paragraphs, styles, tables, `\r\x07` cleanup, `Find.Execute`, images, headers/footers.
* [PowerPoint COM Reference (Windows)](./references/powerpoint-com.md) — slide layouts, `Shapes`, navigating `ActiveWindow.View.GotoSlide`, tables, pictures.
* [ROT & COM Troubleshooting (Windows)](./references/rot-troubleshooting.md) — `RPC_E_CALL_REJECTED`, multi-instance Excel, UAC elevation mismatch, orphan process prevention.
* [macOS AppleScript Reference](./references/macos-applescript.md) — Automation permissions (`-1743`), custom `osascript` snippets, Windows vs macOS differences.
