"""Realtime Microsoft PowerPoint COM/ROT automation CLI."""

from __future__ import annotations

import argparse
import json
import os
import sys
from typing import Any

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from com_rot import (  # noqa: E402
    com_context,
    com_retry,
    configure_utf8_stdio,
    get_ppt_presentation,
    print_json,
    rgb_to_ole,
    safe_backup,
)

SHAPE_TYPE_MAP = {
    "rectangle": 1,
    "rounded_rectangle": 5,
    "oval": 9,
    "diamond": 4,
    "triangle": 7,
    "arrow_right": 33,
    "arrow_left": 34,
    "arrow_up": 35,
    "arrow_down": 36,
    "callout": 105,
}


def _resolve_slide(pres: Any, slide_idx: int) -> Any:
    slide_count = com_retry(lambda: int(pres.Slides.Count))
    if not 1 <= slide_idx <= slide_count:
        raise IndexError(f"Slide {slide_idx} out of range (1..{slide_count}).")
    return pres.Slides(slide_idx)


def _load_table_rows(json_str: str | None, json_file: str | None) -> list[list[Any]]:
    if json_file:
        with open(json_file, "r", encoding="utf-8") as fh:
            data = json.load(fh)
    elif json_str is not None:
        data = json.loads(json_str)
    else:
        raise ValueError("Provide either --json or --json-file.")

    if not isinstance(data, list) or not data or not all(isinstance(r, list) for r in data):
        raise ValueError("JSON payload must be a non-empty 2D list of rows.")
    width = max(len(r) for r in data)
    return [r + [""] * (width - len(r)) for r in data]


def _apply_text_style(text_range: Any, font_size: float | None, bold: bool | None, font_color: str | None) -> None:
    if font_size and font_size > 0:
        com_retry(lambda: setattr(text_range.Font, "Size", float(font_size)))
    if bold is not None:
        com_retry(lambda: setattr(text_range.Font, "Bold", bool(bold)))
    if font_color:
        com_retry(lambda: setattr(text_range.Font.Color, "RGB", rgb_to_ole(font_color)))


def _shape_text(shape: Any) -> str | None:
    try:
        if shape.HasTextFrame and shape.TextFrame.HasText:
            return str(shape.TextFrame.TextRange.Text)
    except Exception:
        pass
    return None


def cmd_inspect(app: Any, pres: Any, args: argparse.Namespace) -> dict[str, Any]:
    slide_count = com_retry(lambda: int(pres.Slides.Count))
    slides_info: list[dict[str, Any]] = []
    for s_idx in range(1, slide_count + 1):
        slide = pres.Slides(s_idx)
        shapes_info: list[dict[str, Any]] = []
        shape_count = com_retry(lambda: int(slide.Shapes.Count))
        for sh_idx in range(1, shape_count + 1):
            sh = slide.Shapes(sh_idx)
            txt = _shape_text(sh)
            shapes_info.append(
                {
                    "index": sh_idx,
                    "name": com_retry(lambda: str(sh.Name)),
                    "type": com_retry(lambda: int(sh.Type)),
                    "has_text": txt is not None,
                    "preview": (txt[:80] + "..." if txt and len(txt) > 80 else txt),
                }
            )
        slides_info.append({"slide": s_idx, "shapes": shapes_info})

    return {
        "presentation": com_retry(lambda: str(pres.Name)),
        "full_name": com_retry(lambda: str(pres.FullName)),
        "slide_count": slide_count,
        "slides": slides_info,
    }


def cmd_read(app: Any, pres: Any, args: argparse.Namespace) -> dict[str, Any]:
    slide_count = com_retry(lambda: int(pres.Slides.Count))
    if not 1 <= args.slide <= slide_count:
        raise IndexError(f"Slide {args.slide} out of range (1..{slide_count}).")
    slide = pres.Slides(args.slide)
    items: list[dict[str, Any]] = []
    for sh_idx in range(1, com_retry(lambda: int(slide.Shapes.Count)) + 1):
        sh = slide.Shapes(sh_idx)
        txt = _shape_text(sh)
        items.append(
            {
                "shape_index": sh_idx,
                "name": com_retry(lambda: str(sh.Name)),
                "text": txt,
            }
        )
    return {
        "presentation": com_retry(lambda: str(pres.Name)),
        "slide": args.slide,
        "shapes": items,
    }


def cmd_add_slide(app: Any, pres: Any, args: argparse.Namespace) -> dict[str, Any]:
    new_index = com_retry(lambda: int(pres.Slides.Count)) + 1
    slide = com_retry(lambda: pres.Slides.Add(new_index, args.layout))

    if args.title is not None:
        try:
            if slide.Shapes.HasTitle:
                com_retry(lambda: setattr(slide.Shapes.Title.TextFrame.TextRange, "Text", args.title))
        except Exception:
            pass

    if args.body is not None:
        for sh_idx in range(1, com_retry(lambda: int(slide.Shapes.Count)) + 1):
            sh = slide.Shapes(sh_idx)
            try:
                is_title = slide.Shapes.HasTitle and sh.Name == slide.Shapes.Title.Name
            except Exception:
                is_title = False
            if is_title:
                continue
            try:
                if sh.HasTextFrame:
                    com_retry(lambda sh=sh: setattr(sh.TextFrame.TextRange, "Text", args.body))
                    break
            except Exception:
                continue

    if args.select:
        try:
            app.ActiveWindow.View.GotoSlide(new_index)
        except Exception:
            pass

    return {
        "status": "ok",
        "presentation": com_retry(lambda: str(pres.Name)),
        "slide": new_index,
        "layout": args.layout,
    }


def cmd_set_text(app: Any, pres: Any, args: argparse.Namespace) -> dict[str, Any]:
    slide = pres.Slides(args.slide)
    shape = slide.Shapes(args.shape)
    com_retry(lambda: setattr(shape.TextFrame.TextRange, "Text", args.text))
    try:
        app.ActiveWindow.View.GotoSlide(args.slide)
    except Exception:
        pass
    return {
        "status": "ok",
        "presentation": com_retry(lambda: str(pres.Name)),
        "slide": args.slide,
        "shape": args.shape,
    }


def cmd_insert_image(app: Any, pres: Any, args: argparse.Namespace) -> dict[str, Any]:
    abs_path = os.path.abspath(args.image_path)
    if not os.path.isfile(abs_path):
        raise FileNotFoundError(f"Image file not found: {abs_path}")

    slide = _resolve_slide(pres, args.slide)
    sh = com_retry(lambda: slide.Shapes.AddPicture(abs_path, False, True, float(args.left), float(args.top), -1, -1))

    w = float(getattr(args, "width", 0) or 0)
    h = float(getattr(args, "height", 0) or 0)
    if w > 0 and h > 0:
        com_retry(lambda: setattr(sh, "LockAspectRatio", False))
        com_retry(lambda: setattr(sh, "Width", w))
        com_retry(lambda: setattr(sh, "Height", h))
    elif w > 0:
        com_retry(lambda: setattr(sh, "LockAspectRatio", True))
        com_retry(lambda: setattr(sh, "Width", w))
    elif h > 0:
        com_retry(lambda: setattr(sh, "LockAspectRatio", True))
        com_retry(lambda: setattr(sh, "Height", h))

    try:
        app.ActiveWindow.View.GotoSlide(args.slide)
    except Exception:
        pass

    return {
        "status": "ok",
        "presentation": com_retry(lambda: str(pres.Name)),
        "slide": args.slide,
        "shape_index": com_retry(lambda: int(slide.Shapes.Count)),
        "shape_name": com_retry(lambda: str(sh.Name)),
        "width_pt": com_retry(lambda: float(sh.Width)),
        "height_pt": com_retry(lambda: float(sh.Height)),
    }


def cmd_insert_textbox(app: Any, pres: Any, args: argparse.Namespace) -> dict[str, Any]:
    slide = _resolve_slide(pres, args.slide)
    sh = com_retry(
        lambda: slide.Shapes.AddTextbox(
            1,  # msoTextOrientationHorizontal
            float(args.left),
            float(args.top),
            float(args.width),
            float(args.height),
        )
    )
    tr = sh.TextFrame.TextRange
    com_retry(lambda: setattr(tr, "Text", args.text))
    _apply_text_style(
        tr,
        getattr(args, "font_size", None),
        getattr(args, "bold", None),
        getattr(args, "font_color", None),
    )

    try:
        app.ActiveWindow.View.GotoSlide(args.slide)
    except Exception:
        pass

    return {
        "status": "ok",
        "presentation": com_retry(lambda: str(pres.Name)),
        "slide": args.slide,
        "shape_index": com_retry(lambda: int(slide.Shapes.Count)),
        "shape_name": com_retry(lambda: str(sh.Name)),
    }


def cmd_insert_table(app: Any, pres: Any, args: argparse.Namespace) -> dict[str, Any]:
    rows = _load_table_rows(args.json, args.json_file)
    n_rows = len(rows)
    n_cols = len(rows[0])
    slide = _resolve_slide(pres, args.slide)

    sh = com_retry(
        lambda: slide.Shapes.AddTable(
            n_rows,
            n_cols,
            float(args.left),
            float(args.top),
            float(args.width),
            float(args.height),
        )
    )
    tbl = sh.Table
    header_fill = getattr(args, "header_fill", None)
    for r_idx, row in enumerate(rows, start=1):
        for c_idx, val in enumerate(row, start=1):
            cell = tbl.Cell(r_idx, c_idx)
            tr = cell.Shape.TextFrame.TextRange
            com_retry(lambda tr=tr, val=val: setattr(tr, "Text", "" if val is None else str(val)))
            if r_idx == 1 and header_fill:
                com_retry(lambda cell=cell: cell.Shape.Fill.Solid())
                com_retry(lambda cell=cell: setattr(cell.Shape.Fill.ForeColor, "RGB", rgb_to_ole(header_fill)))
                com_retry(lambda tr=tr: setattr(tr.Font, "Bold", True))

    try:
        app.ActiveWindow.View.GotoSlide(args.slide)
    except Exception:
        pass

    return {
        "status": "ok",
        "presentation": com_retry(lambda: str(pres.Name)),
        "slide": args.slide,
        "shape_index": com_retry(lambda: int(slide.Shapes.Count)),
        "rows": n_rows,
        "cols": n_cols,
    }


def cmd_insert_shape(app: Any, pres: Any, args: argparse.Namespace) -> dict[str, Any]:
    shape_key = args.shape_type.strip().lower()
    if shape_key not in SHAPE_TYPE_MAP:
        raise ValueError(f"Unsupported shape_type {args.shape_type!r}. Choose from: {', '.join(SHAPE_TYPE_MAP)}")
    mso_type = SHAPE_TYPE_MAP[shape_key]
    slide = _resolve_slide(pres, args.slide)

    sh = com_retry(
        lambda: slide.Shapes.AddShape(
            mso_type,
            float(args.left),
            float(args.top),
            float(args.width),
            float(args.height),
        )
    )
    if getattr(args, "fill_color", None):
        com_retry(lambda: sh.Fill.Solid())
        com_retry(lambda: setattr(sh.Fill.ForeColor, "RGB", rgb_to_ole(args.fill_color)))
    if getattr(args, "text", None) is not None and args.text != "":
        tr = sh.TextFrame.TextRange
        com_retry(lambda: setattr(tr, "Text", args.text))
        _apply_text_style(
            tr,
            getattr(args, "font_size", None),
            getattr(args, "bold", None),
            getattr(args, "font_color", None),
        )

    try:
        app.ActiveWindow.View.GotoSlide(args.slide)
    except Exception:
        pass

    return {
        "status": "ok",
        "presentation": com_retry(lambda: str(pres.Name)),
        "slide": args.slide,
        "shape_index": com_retry(lambda: int(slide.Shapes.Count)),
        "shape_name": com_retry(lambda: str(sh.Name)),
    }


def cmd_delete_slide(app: Any, pres: Any, args: argparse.Namespace) -> dict[str, Any]:
    slide = _resolve_slide(pres, args.slide)
    com_retry(lambda: slide.Delete())
    return {
        "status": "ok",
        "presentation": com_retry(lambda: str(pres.Name)),
        "deleted_slide": args.slide,
        "slide_count": com_retry(lambda: int(pres.Slides.Count)),
    }


def cmd_save(app: Any, pres: Any, args: argparse.Namespace) -> dict[str, Any]:
    if args.save_as:
        abs_path = os.path.abspath(args.save_as)
        os.makedirs(os.path.dirname(abs_path), exist_ok=True)
        com_retry(lambda: pres.SaveAs(abs_path))
    else:
        com_retry(lambda: pres.Save())
    return {
        "status": "ok",
        "presentation": com_retry(lambda: str(pres.Name)),
        "full_name": com_retry(lambda: str(pres.FullName)),
    }


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Realtime PowerPoint COM/ROT automation CLI.")
    parser.add_argument("--pres", help="Name or path substring of an open presentation.")
    parser.add_argument("--open", dest="open_path", help="Open a PowerPoint file.")
    parser.add_argument("--new", action="store_true", help="Create a new PowerPoint presentation.")

    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("inspect", help="Inspect slides and shapes.")

    p_read = sub.add_parser("read", help="Read text shapes on a slide.")
    p_read.add_argument("--slide", type=int, required=True)

    p_add = sub.add_parser("add-slide", help="Add a slide realtime.")
    p_add.add_argument("--layout", type=int, default=2, help="1=Title, 2=Title+Content, 12=Blank.")
    p_add.add_argument("--title")
    p_add.add_argument("--body")
    p_add.add_argument("--select", action="store_true", help="Jump active window to the new slide.")

    p_txt = sub.add_parser("set-text", help="Set text of a 1-based shape on a slide.")
    p_txt.add_argument("--slide", type=int, required=True)
    p_txt.add_argument("--shape", type=int, required=True)
    p_txt.add_argument("--text", required=True)

    p_pimg = sub.add_parser("insert-image", help="Insert an image onto a slide realtime.")
    p_pimg.add_argument("--slide", type=int, required=True)
    p_pimg.add_argument("--image-path", required=True)
    p_pimg.add_argument("--left", type=float, default=60.0)
    p_pimg.add_argument("--top", type=float, default=110.0)
    p_pimg.add_argument("--width", type=float, default=0.0)
    p_pimg.add_argument("--height", type=float, default=0.0)

    p_ptxt = sub.add_parser("insert-textbox", help="Insert a text box onto a slide realtime.")
    p_ptxt.add_argument("--slide", type=int, required=True)
    p_ptxt.add_argument("--text", required=True)
    p_ptxt.add_argument("--left", type=float, default=60.0)
    p_ptxt.add_argument("--top", type=float, default=110.0)
    p_ptxt.add_argument("--width", type=float, default=600.0)
    p_ptxt.add_argument("--height", type=float, default=120.0)
    p_ptxt.add_argument("--font-size", type=float, default=0.0)
    p_ptxt.add_argument("--bold", action=argparse.BooleanOptionalAction, default=None)
    p_ptxt.add_argument("--font-color")

    p_ptbl = sub.add_parser("insert-table", help="Insert a formatted table onto a slide realtime.")
    p_ptbl.add_argument("--slide", type=int, required=True)
    p_ptbl.add_argument("--json")
    p_ptbl.add_argument("--json-file")
    p_ptbl.add_argument("--left", type=float, default=60.0)
    p_ptbl.add_argument("--top", type=float, default=120.0)
    p_ptbl.add_argument("--width", type=float, default=840.0)
    p_ptbl.add_argument("--height", type=float, default=300.0)
    p_ptbl.add_argument("--header-fill")

    p_pshp = sub.add_parser("insert-shape", help="Insert an AutoShape onto a slide realtime.")
    p_pshp.add_argument("--slide", type=int, required=True)
    p_pshp.add_argument("--shape-type", default="rectangle")
    p_pshp.add_argument("--left", type=float, default=60.0)
    p_pshp.add_argument("--top", type=float, default=120.0)
    p_pshp.add_argument("--width", type=float, default=200.0)
    p_pshp.add_argument("--height", type=float, default=100.0)
    p_pshp.add_argument("--text", default="")
    p_pshp.add_argument("--fill-color")
    p_pshp.add_argument("--font-color")
    p_pshp.add_argument("--font-size", type=float, default=0.0)
    p_pshp.add_argument("--bold", action=argparse.BooleanOptionalAction, default=None)

    p_pdel = sub.add_parser("delete-slide", help="Delete a 1-based slide.")
    p_pdel.add_argument("--slide", type=int, required=True)

    p_save = sub.add_parser("save", help="Save or SaveAs the presentation.")
    p_save.add_argument("--as", dest="save_as", help="Target path for SaveAs.")

    return parser


def main() -> int:
    configure_utf8_stdio()
    args = build_parser().parse_args()
    if sys.platform == "darwin":
        import mac_osa

        mac_handlers = {
            "inspect": mac_osa.ppt_inspect,
            "read": mac_osa.ppt_read,
            "add-slide": mac_osa.ppt_add_slide,
            "set-text": mac_osa.ppt_set_text,
            "save": mac_osa.ppt_save,
        }
        print_json(mac_handlers[args.command](args))
        return 0
    if sys.platform != "win32":
        print(f"Unsupported platform {sys.platform!r}. Supports Windows (win32) and macOS (darwin).", file=sys.stderr)
        return 1

    handlers = {
        "inspect": cmd_inspect,
        "read": cmd_read,
        "add-slide": cmd_add_slide,
        "set-text": cmd_set_text,
        "insert-image": cmd_insert_image,
        "insert-textbox": cmd_insert_textbox,
        "insert-table": cmd_insert_table,
        "insert-shape": cmd_insert_shape,
        "delete-slide": cmd_delete_slide,
        "save": cmd_save,
    }
    mutating = args.command in {
        "add-slide",
        "set-text",
        "insert-image",
        "insert-textbox",
        "insert-table",
        "insert-shape",
        "delete-slide",
    }
    with com_context():
        app, pres = get_ppt_presentation(
            target=args.pres,
            open_path=args.open_path,
            create_new=args.new,
            strict=mutating or args.command == "save",
        )
        backup = safe_backup("powerpoint", pres) if mutating and not args.new else None
        result = handlers[args.command](app, pres, args)
        if backup:
            result["backup"] = backup
        print_json(result)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
