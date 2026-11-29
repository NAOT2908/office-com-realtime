"""Realtime Microsoft PowerPoint COM/ROT automation CLI."""

from __future__ import annotations

import argparse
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
    safe_backup,
)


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
        "save": cmd_save,
    }
    mutating = args.command in {"add-slide", "set-text"}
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
