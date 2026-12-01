"""Build the offline art lesson. Run: python slides/make_slides.py"""
import argparse
import json
import os
import tempfile
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

HERE = Path(__file__).resolve().parent
FONT = "Microsoft YaHei"
LAYOUTS = {"whole", "beside", "detail", "make", "handoff"}


def text_box(slide, text, position, size, color, align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(*(Inches(v) for v in position))
    frame = box.text_frame
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.margin_top = frame.margin_bottom = 0
    frame.margin_left = frame.margin_right = 0
    paragraph = frame.paragraphs[0]
    paragraph.alignment = align
    run = paragraph.add_run()
    run.text = text
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = True
    run.font.color.rgb = color
    east_asian = OxmlElement("a:ea")
    east_asian.set("typeface", FONT)
    run._r.get_or_add_rPr().append(east_asian)
    return box


def show_image(slide, path, pixels, bounds, crop):
    x, y, width, height = bounds
    left, top, right, bottom = crop
    if not (0 <= left < right <= 1 and 0 <= top < bottom <= 1):
        raise ValueError(f"Invalid normalized crop: {crop}")
    aspect = pixels[0] * (right - left) / (pixels[1] * (bottom - top))
    actual_width = min(width, height * aspect)
    actual_height = actual_width / aspect
    x += (width - actual_width) / 2
    y += (height - actual_height) / 2
    pic = slide.shapes.add_picture(str(path), Inches(x), Inches(y), Inches(actual_width), Inches(actual_height))
    pic.crop_left, pic.crop_top = left, top
    pic.crop_right, pic.crop_bottom = 1 - right, 1 - bottom
    pic.name = "原画或局部，可在 PowerPoint 中重新裁剪"


def sample_lines(slide, accent, foreground):
    # Two editable paper-line examples for the hands-on page.
    for points, color in [([(1, 5.0), (3.1, 5.0), (4.1, 4.5), (5.1, 5.35), (7.9, 5.35)], accent),
                          ([(1, 6.15), (3.1, 6.15), (4.1, 6.15), (5.1, 6.15), (7.9, 6.15)], foreground)]:
        for start, end in zip(points, points[1:]):
            line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *(Inches(v) for v in (*start, *end)))
            line.line.width = Pt(5)
            line.line.color.rgb = color


def build(config_path, output):
    config = json.loads(config_path.read_text(encoding="utf-8-sig"))
    image_path = config_path.parent / config["image"]
    with Image.open(image_path) as image:
        pixels = image.size
        image.verify()
    colors = {key: RGBColor.from_string(value) for key, value in config["palette"].items()}
    light, accent = colors["foreground"], colors["accent"]
    deck = Presentation()
    deck.slide_width, deck.slide_height = Inches(10), Inches(7.5)
    deck.core_properties.title = config["work"]
    deck.core_properties.author = "美育接课本贡献者"
    for page in config["slides"]:
        kind = page["layout"]
        if kind not in LAYOUTS or not page["notes"].strip():
            raise ValueError(f"Check layout and speaker notes for {page['title']}")
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = colors["background"]
        text_box(slide, page["title"], (.45, .24, 9.1, .8), 34, light)
        lines = page["lines"]
        crop = page.get("crop", [0, 0, 1, 1])
        if kind == "whole":
            show_image(slide, image_path, pixels, (.42, 1.14, 9.16, 6.06), crop)
        elif kind == "beside":
            show_image(slide, image_path, pixels, (.40, 1.32, 5.9, 5.5), crop)
            for i, caption in enumerate(lines):
                text_box(slide, caption, (6.50, 2.0 + i * 1.16, 3.12, 1.08), 25, accent if i == 0 else light)
        elif kind == "detail":
            show_image(slide, image_path, pixels, (.40, 1.17, 9.2, 4.96), crop)
            text_box(slide, lines[0], (.46, 6.29, 9.08, .73), 27, accent, PP_ALIGN.CENTER)
        elif kind == "make":
            for i, caption in enumerate(lines):
                text_box(slide, caption, (.56, 1.55 + i * .96, 8.9, .79), 31, accent if not i else light)
            sample_lines(slide, accent, light)
        else:
            text_box(slide, lines[0], (.53, 1.68, 8.94, 1.55), 37, accent)
            for i, caption in enumerate(lines[1:]):
                text_box(slide, caption, (.60, 4.08 + .90 * i, 8.8, .74), 27, light)
        slide.notes_slide.notes_text_frame.text = page["notes"]
    if not deck.slides:
        raise ValueError("At least one slide is required")
    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=output.parent) as scratch:
        temporary = Path(scratch) / 'built.pptx'
        deck.save(temporary)
        os.replace(temporary, output)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--config', type=Path, default=HERE / 'starry-night.json')
    parser.add_argument('--output', type=Path, help='Default: .pptx beside the config file')
    args = parser.parse_args()
    output = args.output or args.config.with_suffix('.pptx')
    build(args.config.resolve(), output.resolve())
    print(output.resolve())


if __name__ == '__main__':
    main()
