# office-com-realtime

An Antigravity global skill for **live, realtime automation of Microsoft Excel, Word, and PowerPoint on Windows** using COM and the Running Object Table (ROT) via `pywin32` + Python.

Unlike file-based libraries (`openpyxl`, `python-docx`, `python-pptx`), this skill attaches directly to your **already-open Office windows**, so changes (data writes, live formulas, formatting, tables, slides) appear immediately on screen without file-locking errors.

## Requirements

* Windows 10 / 11
* Microsoft Office desktop installed (Excel, Word, and/or PowerPoint)
* Python 3.10+ (or [`uv`](https://docs.astral.sh/uv/))

## Installation (Multi-Machine Setup)

Clone this repository directly into Antigravity's global skills folder on any Windows machine:

```powershell
git clone https://github.com/NAOT2908/office-com-realtime.git "$env:USERPROFILE\.gemini\config\skills\office-com-realtime"
cd "$env:USERPROFILE\.gemini\config\skills\office-com-realtime"
```

Create the local `.venv` and install `pywin32`:

### Option A: Using `uv` (recommended)

```powershell
uv venv .venv --python 3.12
uv pip install --python .\.venv\Scripts\python.exe -r requirements.txt
```

### Option B: Using standard Python

```powershell
python -m venv .venv
.\.venv\Scripts\pip.exe install -r requirements.txt
```

## Quick Verification

Open an Excel workbook, Word document, or PowerPoint presentation, then run:

```powershell
.\.venv\Scripts\python.exe .\scripts\com_rot.py list
```

You should see JSON listing your currently open Office files.

## Included CLI Tools

* `scripts/com_rot.py` — Discover open Office files across multiple instances via ROT + active COM objects (`list`), plus shared helpers (`com_retry`, `rgb_to_ole`, `excel_batch_mode`).
* `scripts/excel_tool.py` — `inspect`, `read`, `write`, `formula`, `format`, `add-sheet`, `save`.
* `scripts/word_tool.py` — `inspect`, `read`, `append`, `replace`, `add-table`, `save`.
* `scripts/ppt_tool.py` — `inspect`, `read`, `add-slide`, `set-text`, `save`.

## Troubleshooting Tips

* **Excel busy (`RPC_E_CALL_REJECTED`)**: Finish typing inside the active cell (press `Enter` or `Esc`) or close any open modal dialog.
* **ROT list is empty even though Office is open**: Make sure Office and your IDE/terminal run at the **same privilege level** (both Standard User, not one elevated as Administrator and the other not).
