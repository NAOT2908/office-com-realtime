# ROT & COM Troubleshooting

## 1. `RPC_E_CALL_REJECTED` (`-2147418111`)

* **Cause**: Excel is currently in **Cell Edit Mode** (cursor blinking inside a cell or formula bar), or a modal dialog ("Save As", "Print", "Macro warning") is open.
* **Fix**: `com_rot.com_retry()` automatically retries up to 8 times (`0.4s` apart). If it still fails, ask the user to press `Enter`/`Esc` in Excel or close the open dialog, then rerun.

## 2. Multiple Excel Windows / Instances

* `win32com.client.GetActiveObject("Excel.Application")` only attaches to the **first** registered `EXCEL.EXE` process.
* If the user opened a second file in a separate Excel process, `GetActiveObject` will not see its workbooks!
* **Fix**: `com_rot.py` enumerates `pythoncom.GetRunningObjectTable(0)` (ROT) by moniker display name first, which finds workbooks across **all** running Excel instances, and falls back to `GetActiveObject` for unsaved books (`Book1`, `Document1`).

## 3. UAC / Elevation Mismatch (Empty ROT)

* Windows isolates the ROT between elevated (**Run as Administrator**) and standard (non-elevated) processes.
* If Excel is running as Administrator and Antigravity/Python is running as a standard user (or vice versa), ROT enumeration and `GetActiveObject` will return nothing.
* **Fix**: Run both the Office app and the terminal/IDE at the same privilege level (normally standard user).

## 4. Unsaved Files (`Book1`, `Document1`)

* Newly created unsaved files sometimes appear in `ActiveWorkbook` / `Documents` rather than as file-path monikers in the ROT.
* `com_rot.list_rot_office_objects()` checks both the ROT and `GetActiveObject` so unsaved files are still listed and accessible.

## 5. Preventing Orphan Background `EXCEL.EXE` Processes

* Only attach to existing visible windows (`com_rot.get_excel_workbook`).
* Never keep lingering COM references across long-running daemons; exit the short Python CLI process after each operation.
* Never call `app.Visible = False` or `app.Quit()` on a user's active Office window.

## 6. Isolated Windows Desktop (`WinSta0\exebox-*` vs `WinSta0\Default`)

* **Symptom**: `EXCEL.EXE` is running with your file open on screen, yet `com_rot.py list` returns empty `{"excel": [], "word": [], "powerpoint": []}` and `GetActiveObject` fails with `Operation unavailable` (`-2147221021`).
* **Cause**: If the agent's terminal runner executes inside an isolated Windows Desktop (for example `WinSta0\exebox-...`), Windows isolates the ROT and GUI windows from the user's interactive `WinSta0\Default` desktop.
* **Fix**: Run the same `com_rot.py` / `excel_tool.py` commands from a normal Windows PowerShell terminal on `WinSta0\Default`, where it shares the desktop and ROT with your open Office window.
