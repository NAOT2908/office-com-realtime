# office-com-realtime

An Antigravity global skill for **live, realtime automation of Microsoft Excel, Word, and PowerPoint** on both **Windows** (COM / ROT via `pywin32`) and **macOS** (Apple Events via `osascript`).

Unlike file-based libraries (`openpyxl`, `python-docx`, `python-pptx`), this skill attaches directly to your **already-open Office windows**, so changes (data writes, live formulas, formatting, tables, slides) appear immediately on screen without file-locking errors.

## Requirements

* **Windows 10/11**: Microsoft Office desktop + Python 3.10+ (or [`uv`](https://docs.astral.sh/uv/)) + `pywin32`
* **macOS**: Microsoft Office for Mac + Python 3.10+ (uses built-in `/usr/bin/osascript`; no extra `pip` packages required)

## Installation

### Windows (PowerShell)

```powershell
git clone https://github.com/NAOT2908/office-com-realtime.git "$env:USERPROFILE\.gemini\config\skills\office-com-realtime"
cd "$env:USERPROFILE\.gemini\config\skills\office-com-realtime"

# Option A: Using uv (recommended)
uv venv .venv --python 3.12
uv pip install --python .\.venv\Scripts\python.exe -r requirements.txt

# Option B: Using standard Python
# python -m venv .venv
# .\.venv\Scripts\pip.exe install -r requirements.txt
```

### macOS (Terminal)

```bash
git clone https://github.com/NAOT2908/office-com-realtime.git "$HOME/.gemini/config/skills/office-com-realtime"
```

No virtual environment or `pip install` is needed on macOS.

## Quick Verification

Open an Excel workbook, Word document, or PowerPoint presentation, then run:

* **Windows**:
  ```powershell
  .\.venv\Scripts\python.exe .\scripts\com_rot.py list
  ```
* **macOS**:
  ```bash
  python3 "$HOME/.gemini/config/skills/office-com-realtime/scripts/com_rot.py" list
  ```

You should see JSON listing your currently open Office files.

## Included CLI Tools (Identical CLI on Windows & macOS)

* `scripts/com_rot.py` — Discover open Office files (`list`) across Windows ROT/COM or macOS Apple Events.
* `scripts/mac_osa.py` — macOS AppleScript (`osascript`) backend for Excel, Word, and PowerPoint.
* `scripts/excel_tool.py` — `inspect`, `read`, `write`, `formula`, `format`, `add-sheet`, `save`.
* `scripts/word_tool.py` — `inspect`, `read`, `append`, `replace`, `add-table`, `save`.
* `scripts/ppt_tool.py` — `inspect`, `read`, `add-slide`, `set-text`, `save`.

## Troubleshooting Tips

* **Windows — Excel busy (`RPC_E_CALL_REJECTED`)**: Finish typing inside the active cell (press `Enter` or `Esc`) or close any open modal dialog.
* **Windows — Empty ROT list**: Make sure Office and your IDE/terminal run at the **same privilege level** (both Standard User, not one elevated as Administrator and the other not).
* **macOS — Permission denied (`-1743`)**: Open **System Settings -> Privacy & Security -> Automation** and allow your terminal/IDE to control Microsoft Excel, Word, and PowerPoint.
