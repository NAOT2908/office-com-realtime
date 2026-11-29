# Word COM Reference

Word collections (`Paragraphs`, `Tables`, `Sections`, `Words`) are **1-based**.

## Connecting via `com_rot`

```python
import os
import sys
sys.path.insert(0, os.path.expandvars(r"%USERPROFILE%\.gemini\config\skills\office-com-realtime\scripts"))
from com_rot import com_context, get_word_document, rgb_to_ole

with com_context():
    app, doc = get_word_document(target="HopDong.docx")
```

## Cleaning Word Cell / Paragraph Text

Word table cells end with `"\r\x07"` and paragraphs end with `"\r"`. Strip them before parsing or printing:

```python
clean = cell.Range.Text.replace("\r\x07", "").rstrip("\r\n")
```

## Inserting Text & Headings Realtime

```python
end = max(0, doc.Content.End - 1)
rng = doc.Range(end, end)
rng.InsertAfter("Báo cáo tiến độ\r")
para = doc.Paragraphs(doc.Paragraphs.Count - 1)
para.Style = "Heading 1"
para.Range.Select()  # Scrolls Word view to the inserted text
```

## Tables

```python
end = max(0, doc.Content.End - 1)
tbl = doc.Tables.Add(doc.Range(end, end), NumRows=3, NumColumns=2)
tbl.Borders.Enable = True
tbl.Cell(1, 1).Range.Text = "Hạng mục"
tbl.Cell(1, 2).Range.Text = "Trạng thái"
tbl.Cell(1, 1).Shading.BackgroundPatternColor = rgb_to_ole("#1F4E79")
tbl.Cell(1, 1).Range.Font.Color = rgb_to_ole("#FFFFFF")
tbl.Cell(1, 1).Range.Font.Bold = True
```

## Find & Replace

Constants: `wdReplaceNone = 0`, `wdReplaceOne = 1`, `wdReplaceAll = 2`.

```python
find = doc.Content.Find
find.ClearFormatting()
find.Replacement.ClearFormatting()
find.Execute(
    FindText="{{NGAY_KY}}",
    MatchCase=False,
    MatchWholeWord=False,
    MatchWildcards=False,
    ReplaceWith="29/11/2026",
    Replace=2,
)
```

## Images & Headers/Footers

```python
# Insert image at end of document
end = max(0, doc.Content.End - 1)
doc.InlineShapes.AddPicture(FileName=r"C:\path\chart.png", LinkToFile=False, SaveWithDocument=True, Range=doc.Range(end, end))

# Edit primary header (1=wdHeaderFooterPrimary)
hdr = doc.Sections(1).Headers(1)
hdr.Range.Text = "Tài liệu nội bộ"
```
