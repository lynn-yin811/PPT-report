"""Build an editable 16:9 PPTX from the JSON format in references/build-deck.md."""

import argparse
from itertools import groupby
import json
import math
from pathlib import Path
from tempfile import NamedTemporaryFile
from unicodedata import east_asian_width
from urllib.parse import urlsplit

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt


WIDTH, HEIGHT = 40 / 3, 7.5
COLORS = {
    "navy": "1F3A5F", "orange": "D97736", "black": "000000", "gray": "444444",
}
# Minimum, default, maximum point size, default text color.
ROLES = {
    "cover": (32, 36, 38, "navy"),
    "title": (28, 30, 32, "navy"),
    "conclusion": (24, 26, 28, "navy"),
    "body": (20, 22, 24, "black"),
    "label": (16, 18, 18, "gray"),
    "caption": (14, 15, 16, "gray"),
}


def number(value):
    if type(value) not in (int, float) or not math.isfinite(value):
        raise ValueError(f"expected a finite number, got {value!r}")
    return value


def coordinates(element, key):
    values = element[key]
    if not isinstance(values, list) or len(values) != 4:
        raise ValueError(f"{key} requires four numbers")
    x, y, a, b = map(number, values)
    end_x, end_y = (x + a, y + b) if key == "box" else (a, b)
    if key == "box" and min(a, b) <= 0:
        raise ValueError("box width and height must be positive")
    if key == "points" and (x, y) == (a, b):
        raise ValueError("arrow needs distinct endpoints")
    if min(x, y, end_x, end_y) < 0 or max(x, end_x) > WIDTH + 1e-9 or max(y, end_y) > HEIGHT + 1e-9:
        raise ValueError(f"{key} extends outside the slide")
    return x, y, a, b


def add_text(slide, element, cjk_font):
    x, y, w, h = coordinates(element, "box")
    role = element["role"]
    low, default, high, color = ROLES[role]
    size = number(element.get("pt", default))
    if not low <= size <= high:
        raise ValueError(f"{role} requires {low}–{high} pt")
    content = element["text"]
    if not isinstance(content, str) or not content.strip():
        raise ValueError("text requires a nonempty string")
    url = element.get("url")
    if url is not None:
        if not isinstance(url, str):
            raise ValueError("url must be a string")
        target = urlsplit(url)
        if target.scheme not in ("https", "http") or not target.hostname:
            raise ValueError("url must be an absolute HTTP(S) address")
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    shape.name = role
    shape.shadow.inherit = False
    if url is not None:
        # Link the text box so Office preserves the role's typography and color.
        shape.click_action.hyperlink.address = url
    frame = shape.text_frame
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE
    align = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
    rgb = RGBColor.from_string(COLORS[element.get("color", color)])
    for index, line in enumerate(content.splitlines()):
        paragraph = frame.add_paragraph() if index else frame.paragraphs[0]
        paragraph.alignment = align[element.get("align", "left")]
        paragraph.space_before = paragraph.space_after = Pt(0)
        for is_cjk, chars in groupby(line, key=lambda ch: east_asian_width(ch) in ("W", "F")):
            run = paragraph.add_run()
            run.text = "".join(chars)
            run.font.name = "Times New Roman"
            run.font.size = Pt(size)
            run.font.bold = role in ("cover", "title", "conclusion")
            run.font.color.rgb = rgb
            # Font.name sets a:latin only. Set the East Asian face explicitly for Office.
            properties = run._r.get_or_add_rPr()
            properties.set("lang", "zh-CN" if is_cjk else "en-US")
            east_asian = OxmlElement("a:ea")
            east_asian.set("typeface", cjk_font)
            properties.append(east_asian)


def add_image(slide, element, base_dir):
    x, y, w, h = coordinates(element, "box")
    path = base_dir / element["path"]
    with Image.open(path) as source:
        pixel_w, pixel_h = source.size
    scale = min(w / pixel_w, h / pixel_h)
    fit_w, fit_h = pixel_w * scale, pixel_h * scale
    picture = slide.shapes.add_picture(
        str(path), Inches(x + (w - fit_w) / 2), Inches(y + (h - fit_h) / 2),
        Inches(fit_w), Inches(fit_h),
    )
    picture.shadow.inherit = False


def add_arrow(slide, element):
    points = coordinates(element, "points")
    dashed = element.get("dashed", False)
    if not isinstance(dashed, bool):
        raise ValueError("dashed must be true or false")
    shape = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *(Inches(v) for v in points))
    shape.shadow.inherit = False  # The default Office connector style includes a shadow.
    shape.line.color.rgb = RGBColor.from_string(COLORS[element.get("color", "navy")])
    shape.line.width = Pt(1.5)
    if dashed:
        shape.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    arrowhead = OxmlElement("a:tailEnd")
    arrowhead.set("type", "triangle")
    shape._element.spPr.get_or_add_ln().append(arrowhead)


def build(spec, base_dir):
    deck = Presentation()
    deck.slide_width, deck.slide_height = Inches(WIDTH), Inches(HEIGHT)
    cjk_font = spec.get("cjk_font", "Microsoft YaHei")
    if cjk_font not in ("Microsoft YaHei", "SimSun"):
        raise ValueError("cjk_font must be Microsoft YaHei or SimSun")
    if not isinstance(spec.get("slides"), list) or not spec["slides"]:
        raise ValueError("slides requires a nonempty array")
    for page, item in enumerate(spec["slides"], start=1):
        if not isinstance(item, dict) or not isinstance(item.get("elements"), list) or not item["elements"]:
            raise ValueError(f"slide {page} requires a nonempty elements array")
        slide = deck.slides.add_slide(deck.slide_layouts[6])  # blank
        for index, element in enumerate(item["elements"], start=1):
            try:
                kind = element["type"]
                if kind == "text":
                    add_text(slide, element, cjk_font)
                elif kind == "image":
                    add_image(slide, element, base_dir)
                elif kind == "arrow":
                    add_arrow(slide, element)
                else:
                    raise ValueError(f"unknown element type {kind!r}")
            except (KeyError, TypeError, ValueError, OSError) as exc:
                raise ValueError(f"slide {page}, element {index} ({element!r}): {exc}") from exc
        if "notes" in item:
            if not isinstance(item["notes"], str):
                raise ValueError(f"slide {page}: notes must be a string")
            slide.notes_slide.notes_text_frame.text = item["notes"]
    return deck


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("spec", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    if args.output.suffix.lower() != ".pptx" or args.output.resolve() == args.spec.resolve():
        parser.error("output must be a .pptx path distinct from the input")
    try:
        spec = json.loads(args.spec.read_text(encoding="utf-8-sig"))
        if not isinstance(spec, dict):
            raise ValueError("the JSON root must be an object")
        deck = build(spec, args.spec.parent)
        args.output.parent.mkdir(parents=True, exist_ok=True)
        with NamedTemporaryFile(dir=args.output.parent, suffix=".pptx", delete=False) as tmp:
            temp_path = Path(tmp.name)
        try:
            deck.save(temp_path)
            temp_path.replace(args.output)
        finally:
            temp_path.unlink(missing_ok=True)
    except (OSError, ValueError) as exc:
        parser.exit(1, f"{exc}\n")
    print(args.output.resolve())


if __name__ == "__main__":
    main()
