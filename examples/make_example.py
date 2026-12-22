"""Builds northwind-deck.pptx, a made-up deck with mistakes on purpose.

    uv run --with python-pptx --with pillow python examples/make_example.py
"""
import io
from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

HERE = Path(__file__).parent
INK, ORANGE, SAND = "1B1F3B", "FF6B00", "FFF4E8"


def logo():
    im = Image.new("RGBA", (800, 200), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.ellipse((10, 10, 190, 190), fill="#" + ORANGE)
    d.polygon([(60, 140), (60, 60), (140, 140), (140, 60)], outline="white", width=12)
    for i, h in enumerate((90, 130, 70, 110, 90, 120)):
        d.rounded_rectangle((240 + i * 90, 150 - h, 300 + i * 90, 150), 10, fill="#" + INK)
    out = io.BytesIO()
    im.save(out, "PNG")
    out.seek(0)
    return out


def text(slide, words, top, size, color=INK, font="Inter", width=11):
    run = slide.shapes.add_textbox(Inches(0.8), Inches(top), Inches(width), Inches(1)) \
        .text_frame.paragraphs[0].add_run()
    run.text = words
    run.font.size, run.font.bold = Pt(size), size > 30
    if font:
        run.font.name = font
    run.font.color.rgb = RGBColor.from_string(color)


def box(slide, left, top, w, h, color):
    s = slide.shapes.add_shape(1, Inches(left), Inches(top), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = RGBColor.from_string(color)
    s.line.fill.background()


def build(path=HERE / "northwind-deck.pptx"):
    deck = Presentation()
    deck.slide_width, deck.slide_height = Inches(13.333), Inches(7.5)

    def slide(background, logo_size=(2.4, 0.6)):
        s = deck.slides.add_slide(deck.slide_layouts[6])
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = RGBColor.from_string(background)
        pic = s.shapes.add_picture(logo(), Inches(0.8), Inches(0.6), *map(Inches, logo_size))
        pic.name = "Northwind logo"
        return s

    one = slide(SAND)
    text(one, "Spring launch plan", 2.6, 54)
    text(one, "Everything the team needs before April", 3.8, 24)

    two = slide("FFFFFF")                                  # an almost-right orange
    text(two, "Three stores open first", 1.8, 40)
    for i in range(3):
        box(two, 0.8 + i * 3.9, 3.4, 3.6, 2.6, "F26A21" if i else ORANGE)

    three = slide("FFFFFF", logo_size=(3.4, 0.6))          # a stretched logo
    text(three, "Budget by channel", 1.8, 40)
    text(three, "Pasted from last year's deck", 3.2, 24, font="Arial")

    four = slide(INK)                                      # default font, made-up blue
    text(four, "Next steps", 1.8, 40, color="FFFFFF", font=None)
    text(four, "Book the photographer by Friday", 3.2, 24, color="2F80ED")
    props = deck.core_properties
    props.title, props.last_modified_by, props.comments = "Northwind example", "Deck Checker", ""
    deck.save(str(path))


if __name__ == "__main__":
    build()
