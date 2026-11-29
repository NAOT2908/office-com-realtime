# PowerPoint COM Reference

PowerPoint collections (`Slides`, `Shapes`) are **1-based**.

## Connecting via `com_rot`

```python
import os
import sys
sys.path.insert(0, os.path.expandvars(r"%USERPROFILE%\.gemini\config\skills\office-com-realtime\scripts"))
from com_rot import com_context, get_ppt_presentation, rgb_to_ole

with com_context():
    app, pres = get_ppt_presentation(target="PitchDeck.pptx")
```

## Common Slide Layouts (`ppLayout*`)

* `1`: `ppLayoutTitle` (Title slide)
* `2`: `ppLayoutText` (Title and Content)
* `3`: `ppLayoutTwoColumnText` (Two Content)
* `11`: `ppLayoutTitleOnly` (Title Only)
* `12`: `ppLayoutBlank` (Blank)

## Adding a Slide & Scrolling View Realtime

```python
idx = pres.Slides.Count + 1
slide = pres.Slides.Add(idx, 2)
if slide.Shapes.HasTitle:
    slide.Shapes.Title.TextFrame.TextRange.Text = "Kết quả kinh doanh Q4"
app.ActiveWindow.View.GotoSlide(idx)
```

## Shapes, Colors, Tables & Pictures

Coordinates and sizes in PowerPoint COM are in **points** (1 inch = 72 pt; standard 16:9 slide is 960 x 540 pt or 720 x 405 pt depending on template — check `pres.PageSetup.SlideWidth` / `SlideHeight`).

```python
# Add a rounded rectangle (5 = msoShapeRoundedRectangle)
box = slide.Shapes.AddShape(5, Left=60, Top=140, Width=300, Height=120)
box.Fill.ForeColor.RGB = rgb_to_ole("#1F4E79")
box.Line.Visible = 0
box.TextFrame.TextRange.Text = "Tăng trưởng +32%"
box.TextFrame.TextRange.Font.Color.RGB = rgb_to_ole("#FFFFFF")
box.TextFrame.TextRange.Font.Size = 20

# Add a table
tbl_shape = slide.Shapes.AddTable(NumRows=3, NumColumns=2, Left=400, Top=140, Width=450, Height=180)
tbl = tbl_shape.Table
tbl.Cell(1, 1).Shape.TextFrame.TextRange.Text = "Chỉ tiêu"
tbl.Cell(1, 2).Shape.TextFrame.TextRange.Text = "Giá trị"

# Insert an image
slide.Shapes.AddPicture(FileName=r"C:\path\chart.png", LinkToFile=False, SaveWithDocument=True, Left=60, Top=280, Width=300, Height=180)
```
