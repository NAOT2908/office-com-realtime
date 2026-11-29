# office-com-realtime

An Antigravity skill + **Stdio MCP Server** for **live, realtime automation of Microsoft Excel, Word, and PowerPoint** on both **Windows** (COM / ROT via `pywin32`) and **macOS** (Apple Events via `osascript`).

Unlike file-based libraries (`openpyxl`, `python-docx`, `python-pptx`), this attaches directly to your **already-open Office windows**, so changes (data writes, live formulas, formatting, charts, tables, slides) appear immediately on screen without file-locking errors.

## Requirements

* **Windows 10/11**: Microsoft Office desktop + Python 3.10+ (or [`uv`](https://docs.astral.sh/uv/)) + `pywin32` + `mcp`
* **macOS**: Microsoft Office for Mac + Python 3.10+ (`osascript` is built-in; install `mcp` if using the MCP server)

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
cd "$HOME/.gemini/config/skills/office-com-realtime"

# Optional (only needed if you want to register the MCP server on macOS)
python3 -m venv .venv
./.venv/bin/pip install -r requirements.txt
```

## Enable Direct Live Access via MCP (`mcp_config.json`) — Recommended on Windows

On Windows, agent shell commands (`run_command`) may execute inside an isolated Windows Desktop (`WinSta0\exebox-*`), which isolates ROT/COM from your interactive Excel window on `WinSta0\Default`. Registering `scripts/mcp_server.py` in `~/.gemini/config/mcp_config.json` lets the Antigravity Language Server run the MCP server directly on your desktop so edits appear live on screen.

Add to `C:\Users\<YOUR_USER>\.gemini\config\mcp_config.json` (Windows):

```json
{
  "mcpServers": {
    "office-com-realtime": {
      "command": "C:\\Users\\<YOUR_USER>\\.gemini\\config\\skills\\office-com-realtime\\.venv\\Scripts\\python.exe",
      "args": [
        "C:\\Users\\<YOUR_USER>\\.gemini\\config\\skills\\office-com-realtime\\scripts\\mcp_server.py"
      ]
    }
  }
}
```

Or on macOS (`~/.gemini/config/mcp_config.json`):

```json
{
  "mcpServers": {
    "office-com-realtime": {
      "command": "/Users/<YOUR_USER>/.gemini/config/skills/office-com-realtime/.venv/bin/python",
      "args": [
        "/Users/<YOUR_USER>/.gemini/config/skills/office-com-realtime/scripts/mcp_server.py"
      ]
    }
  }
}
```

Then open **Additional Options (`...`) > MCP Servers** in Antigravity and refresh (or restart Antigravity) to load the 20 Office tools (`office_list`, `excel_*`, `word_*`, `ppt_*`).

## Quick CLI Verification

Open an Excel workbook, Word document, or PowerPoint presentation, then run in your normal terminal:

* **Windows**:
  ```powershell
  .\.venv\Scripts\python.exe .\scripts\com_rot.py list
  ```
* **macOS**:
  ```bash
  python3 "$HOME/.gemini/config/skills/office-com-realtime/scripts/com_rot.py" list
  ```

## Included Scripts

* `scripts/mcp_server.py` — Cross-platform Stdio MCP server exposing 20 live Office tools (`office_list`, `excel_*`, `word_*`, `ppt_*`).
* `scripts/com_rot.py` — Discover open Office files (`list`) across Windows ROT/COM or macOS Apple Events.
* `scripts/mac_osa.py` — macOS AppleScript (`osascript`) backend for Excel, Word, and PowerPoint.
* `scripts/excel_tool.py` — `inspect`, `read`, `write`, `formula`, `format`, `add-sheet`, `save`.
* `scripts/word_tool.py` — `inspect`, `read`, `append`, `replace`, `add-table`, `save`.
* `scripts/ppt_tool.py` — `inspect`, `read`, `add-slide`, `set-text`, `save`.

## Safety

Edits made through COM clear Office's Undo history, so the Windows server adds guard rails:

* **No guessing the target file**: write tools require the file name when several documents are open, and reject names that match more than one file (e.g. `"Book"` when both `Book1` and `Book2` are open).
* **Automatic backups**: before editing, a copy is saved to `~/.office-com-realtime/backups/` (at most one per document every 10 minutes, newest 20 kept). `office_backup` forces one. The live document is never re-pointed or modified.
  * `OFFICE_RT_BACKUP=off` disables backups; `OFFICE_RT_BACKUP_DIR`, `OFFICE_RT_BACKUP_INTERVAL` (seconds) and `OFFICE_RT_BACKUP_KEEP` tune them. Set them in the `env` block of `mcp_config.json`.
* **Text-safe writes**: `excel_write` accepts `text_columns` / `as_text` so codes like `001` or long barcodes stay exact, warns about values Excel would convert, and returns the overwritten cells as `previous` for a quick undo.
* **Readable errors**: tool errors reach the agent with their real message instead of a generic "Error executing tool".

Backups, strict targeting and `text_columns` are Windows (COM) features. The macOS backend is unchanged.

## Troubleshooting Tips

* **Windows — Excel busy (`RPC_E_CALL_REJECTED`)**: Finish typing inside the active cell (press `Enter` or `Esc`) or close any open modal dialog.
* **Windows — Empty ROT list**: Run Office and Antigravity at the **same privilege level** (both Standard User, not Run as Administrator), and use the MCP server rather than an isolated `run_command` shell.
* **macOS — Permission denied (`-1743`)**: Open **System Settings -> Privacy & Security -> Automation** and allow your terminal/IDE to control Microsoft Excel, Word, and PowerPoint.
