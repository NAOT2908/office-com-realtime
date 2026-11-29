# Excel COM Reference

All Excel COM collections (`Workbooks`, `Worksheets`, `Rows`, `Columns`, `Cells`) are **1-based**.

## Connecting via `com_rot`

```python
import os
import sys
sys.path.insert(0, os.path.expandvars(r"%USERPROFILE%\.gemini\config\skills\office-com-realtime\scripts"))
from com_rot import com_context, com_retry, excel_batch_mode, get_excel_workbook, rgb_to_ole

with com_context():
    app, wb = get_excel_workbook(target="BaoCao.xlsx")
    ws = wb.ActiveSheet
```

## Fast 2D Reads & Writes

```python
rows = [
    ("Sản phẩm", "Số lượng", "Đơn giá", "Thành tiền"),
    ("Cà phê", 10, 35000, "=B2*C2"),
    ("Trà sữa", 5, 45000, "=B3*C3"),
]
start = ws.Range("A1")
end = ws.Cells(start.Row + len(rows) - 1, start.Column + len(rows[0]) - 1)
ws.Range(start, end).Value = rows
```

## Formulas & Dynamic Arrays

* Standard formula: `ws.Range("D2:D3").Formula = "=B2*C2"` (Excel adjusts relative rows when assigned to a vertical range, or assign individually/via 2D formula tuple).
* Excel 365 dynamic array formulas (`XLOOKUP`, `FILTER`, `UNIQUE`, `SORT`): use `.Formula2` instead of `.Formula` to avoid implicit intersection `@`.
* Force recalculation if needed: `app.Calculate()`.

## Colors & Common Formatting

COM colors use BGR OLE integers (`rgb_to_ole("#1F4E79")`).

```python
hdr = ws.Range("A1:D1")
hdr.Font.Bold = True
hdr.Font.Color = rgb_to_ole("#FFFFFF")
hdr.Interior.Color = rgb_to_ole("#1F4E79")
hdr.HorizontalAlignment = -4108  # xlCenter (-4131=Left, -4152=Right)

ws.Range("C2:D3").NumberFormat = "#,##0"
ws.Columns("A:D").AutoFit()
```

### Common `NumberFormat` Strings

* Integer with thousands separator: `"#,##0"`
* Decimal (2 places): `"#,##0.00"`
* Percentage: `"0.0%"`
* Date (ISO / VN): `"yyyy-mm-dd"` or `"dd/mm/yyyy"`
* VND currency: `"#,##0 \"₫\""`

### Borders

Edge constants: `7` (`xlEdgeLeft`), `8` (`xlEdgeTop`), `9` (`xlEdgeBottom`), `10` (`xlEdgeRight`), `11` (`xlInsideVertical`), `12` (`xlInsideHorizontal`).

```python
for edge in (7, 8, 9, 10, 11, 12):
    b = ws.Range("A1:D3").Borders(edge)
    b.LineStyle = 1  # xlContinuous
    b.Weight = 2     # xlThin
```

## Charts (Live on Sheet)

```python
# Chart types: 51=xlColumnClustered, 4=xlLine, 5=xlPie, 57=xlBarClustered
chart_obj = ws.Shapes.AddChart2(201, 51, 320, 20, 420, 260)  # Left, Top, Width, Height (points)
chart = chart_obj.Chart
chart.SetSourceData(ws.Range("A1:B3"))
chart.HasTitle = True
chart.ChartTitle.Text = "Doanh thu theo sản phẩm"
```

## PivotTables

```python
dest_ws = wb.Worksheets.Add()
dest_ws.Name = "PivotSummary"
cache = wb.PivotCaches().Create(SourceType=1, SourceData=ws.Range("A1:D3"))  # 1=xlDatabase
pt = cache.CreatePivotTable(TableDestination=dest_ws.Range("A3"), TableName="SalesPivot")

pt.PivotFields("Sản phẩm").Orientation = 1  # xlRowField
pt.AddDataField(pt.PivotFields("Thành tiền"), "Tổng tiền", -4157)  # -4157=xlSum
```

## Freeze Panes

```python
ws.Activate()
ws.Range("A2").Select()
app.ActiveWindow.FreezePanes = True
```
