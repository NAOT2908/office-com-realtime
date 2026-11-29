# macOS Apple Events (`osascript`) Reference

On macOS, Microsoft Excel, Word, and PowerPoint are automated live on screen via **Apple Events** using `/usr/bin/osascript` (Python stdlib only — no `pywin32` needed).

## 1. Automation Permissions (`-1743`)

* The first time a terminal/IDE runs an AppleScript targeting Excel, Word, or PowerPoint, macOS prompts for Automation permission.
* If denied or triggered non-interactively, macOS returns error `-1743` (`Not authorized to send Apple events`).
* **Fix**: Open **System Settings -> Privacy & Security -> Automation**, expand your terminal/IDE (e.g., Terminal, iTerm2, VS Code, Antigravity), and enable **Microsoft Excel**, **Microsoft Word**, and **Microsoft PowerPoint**.

## 2. Discovering Open Files Without Launching Closed Apps

`mac_osa.list_office_objects()` checks `if application "Microsoft Excel" is running` (and Word / PowerPoint) before querying open documents, so closed Office apps are never opened unexpectedly.

## 3. Running Custom AppleScript from Python

```python
import os
import sys
sys.path.insert(0, os.path.expanduser("~/.gemini/config/skills/office-com-realtime/scripts"))
from mac_osa import as_str, run_applescript

run_applescript(f"""
tell application "Microsoft Excel"
    set rng to range "A1:B2" of active sheet of active workbook
    set value of rng to {{{as_str("Sản phẩm")}, {as_str("Giá")}}, {{{as_str("Cà phê")}, 35000}}
end tell
""")
```

## 4. Platform Differences vs Windows COM/ROT

* **Colors**: Office for Mac AppleScript accepts `{R, G, B}` lists (`0..255`), whereas Windows COM uses BGR OLE integers (`rgb_to_ole`). Use `mac_osa.hex_to_rgb("#1F4E79")` on macOS.
* **Advanced Excel-only workflows (`xlwings`)**: While `osascript` covers live cells, formulas, formatting, sheets, Word docs/tables, and PowerPoint slides out of the box with zero dependencies, for complex Excel Charts or PivotTables on macOS you can optionally install `xlwings` inside `.venv` (`uv pip install xlwings`), which wraps Apple Events with a Pythonic API on Mac and COM on Windows.
