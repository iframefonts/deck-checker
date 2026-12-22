"""uv run --with pytest --with python-pptx --with pillow pytest"""
import io
import json
import sys
import zipfile
from pathlib import Path

import pytest
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.util import Inches

ROOT = Path(__file__).parent.parent
sys.path.insert(0, str(ROOT / "skills/deck-checker/scripts"))
import deck_check as dc  # noqa: E402

BRAND = ROOT / "examples/northwind-brand.json"
DECK = ROOT / "examples/northwind-deck.pptx"


def brand(colors="#FF6B00,#1B1F3B,#FFFFFF", fonts="Inter"):
    return dc.load_brand(None, colors, fonts)


def new():
    deck = Presentation()
    return deck, deck.slides.add_slide(deck.slide_layouts[6])


def add_text(slide, words, color=None, font=None):
    run = slide.shapes.add_textbox(0, 0, 9999999, 999999).text_frame.paragraphs[0].add_run()
    run.text = words
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    if font:
        run.font.name = font
    return run


def result(deck, tmp_path, b=None, **options):
    path = tmp_path / "deck.pptx"
    deck.save(str(path))
    return dc.check(str(path), b or brand(), **options)


def values(res, kind):
    return [(p["slide"], p["value"]) for p in res["problems"] if p["kind"] == kind]


def png(w, h):
    out = io.BytesIO()
    Image.new("RGB", (w, h), "red").save(out, "PNG")
    out.seek(0)
    return out


def test_example_deck():
    res = dc.check(str(DECK), dc.load_brand(str(BRAND)))
    assert [(p["slide"], p["kind"], p["value"]) for p in res["problems"]] == [
        (2, "color", "#F26A21"), (3, "font", "Arial"), (3, "stretched", "Northwind logo"),
        (4, "color", "#2F80ED"), (4, "font", "Calibri")]
    assert res["problems"][0]["closest"] == "#FF6B00"
    assert res["problems"][2]["percent"] == 42
    assert res["slides_with_problems"] == 3 and not res["template_problems"]


def test_clean_deck(tmp_path):
    deck, s = new()
    add_text(s, "Hello", "FF6B00", "Inter SemiBold")
    res = result(deck, tmp_path)
    assert res["ok"] and not res["problems"]


def test_default_font_comes_from_the_theme(tmp_path):
    deck = Presentation()
    s = deck.slides.add_slide(deck.slide_layouts[0])
    s.shapes.title.text = "Title"
    assert values(result(deck, tmp_path), "font") == [(1, "Calibri")]


def test_theme_color_and_tint(tmp_path):
    deck, s = new()
    shape = s.shapes.add_shape(1, 0, 0, 999999, 999999)
    shape.line.fill.background()
    shape.fill.solid()
    shape.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_1
    assert values(result(deck, tmp_path), "color") == [(1, "#4F81BD")]
    shape.fill.fore_color.brightness = 0.4
    ours = brand("#4F81BD")
    res = result(deck, tmp_path, ours)
    assert res["ok"] and res["notes"][0]["kind"] == "tint"
    assert not result(deck, tmp_path, ours, strict=True)["ok"]


def test_shape_style_colors_are_checked(tmp_path):
    deck, s = new()
    s.shapes.add_shape(1, 0, 0, 999999, 999999)  # fill and outline come from the style
    found = values(result(deck, tmp_path), "color")
    assert (1, "#4F81BD") in found


def test_plain_black_is_a_note_unless_strict(tmp_path):
    deck, s = new()
    add_text(s, "Hello", "000000", "Inter")
    assert result(deck, tmp_path)["ok"]
    assert values(result(deck, tmp_path, strict=True), "color") == [(1, "#000000")]


def test_invisible_difference_is_accepted(tmp_path):
    deck, s = new()
    add_text(s, "Hello", "FE6B00", "Inter")
    assert result(deck, tmp_path)["ok"]


@pytest.mark.parametrize("box,crop,problem", [
    ((4, 2), 0, False), ((4, 3), 0, True), ((2, 2), 0.5, False), ((4, 2), 0.5, True)])
def test_stretched_and_cropped_images(tmp_path, box, crop, problem):
    deck, s = new()
    pic = s.shapes.add_picture(png(400, 200), 0, 0, Inches(box[0]), Inches(box[1]))
    pic.crop_left = crop
    assert bool(values(result(deck, tmp_path), "stretched")) is problem


def test_group_that_squashes_an_image(tmp_path):
    deck, s = new()
    group = s.shapes.add_group_shape()
    group.shapes.add_picture(png(400, 200), 0, 0, Inches(4), Inches(2))
    assert result(deck, tmp_path)["ok"]
    group.width = Inches(2)
    assert values(result(deck, tmp_path), "stretched")


def test_table_and_chart(tmp_path):
    deck, s = new()
    cell = s.shapes.add_table(1, 1, 0, 0, 999999, 999999).table.cell(0, 0)
    cell.text = "Total"
    cell.fill.solid()
    cell.fill.fore_color.rgb = RGBColor.from_string("00AA55")
    data = CategoryChartData()
    data.categories = ["a", "b"]
    data.add_series("x", (1, 2))
    s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, 0, 0, 999999, 999999, data)
    res = result(deck, tmp_path)
    assert (1, "#00AA55") in values(res, "color") and (1, "#4F81BD") in values(res, "color")
    assert values(res, "font") == [(1, "Calibri")]


def test_template_problem_is_reported_once(tmp_path):
    deck = Presentation()
    fill = deck.slide_layouts[6].background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string("00AA55")
    for _ in range(3):
        deck.slides.add_slide(deck.slide_layouts[6])
    res = result(deck, tmp_path)
    assert not res["problems"]
    assert [(t["value"], t["slides"]) for t in res["template_problems"]] == [("#00AA55", [1, 2, 3])]


def test_control_characters_are_removed():
    assert dc.printable("a\x1b[31mb\n c") == "a[31mb c"


@pytest.mark.parametrize("a,b,same", [
    ("Inter", "Inter SemiBold", True), ("Inter", "inter 600", True), ("Lato", "Lato Extra Bold", True),
    ("Arial", "Arial Black", False), ("Arial", "Arial Narrow", False), ("Inter", "Inter Tight", False),
    ("Roboto", "Roboto Mono", False)])
def test_font_families(a, b, same):
    assert (dc.font_family(a) == dc.font_family(b)) is same


@pytest.mark.parametrize("a,b,expected", [  # published CIEDE2000 test pairs (Sharma et al.)
    ((50, 2.6772, -79.7751), (50, 0, -82.7485), 2.0425),
    ((50, -1.3802, -84.2814), (50, 0, -82.7485), 1.0),
    ((50, 2.5, 0), (73, 25, -18), 27.1492),
    ((50, 2.5, 0), (50, 0, -2.5), 4.3065),
    ((22.7233, 20.0904, -46.6940), (23.0331, 14.9730, -42.5619), 2.0373)])
def test_color_distance_reference_values(monkeypatch, a, b, expected):
    monkeypatch.setattr(dc, "lab", {"a": a, "b": b}.get)
    assert dc.distance("a", "b") == pytest.approx(expected, abs=1e-4)


SINQLO = """# Northwind — Design System

> Status: final

## Brand rules

Never use #123456.

## Colors

Use only these colors.

- **orange** `#FF6B00` — primary · Buttons. Text is Ink #222222. · dark: `#FF8A33` · Print: CMYK 0
- **ink** `#1B1F3B` — text

## Gradients

- **Sunrise**: `linear-gradient(60deg, #FF6B00 0%, #FFC48A 100%)`

## Typography

- **Inter** — h1 · Load: `<link rel="stylesheet" href="https://example.com">`

**Type scale**
- `display` — Inter 500 · 64/64px
"""

YAML = """---
name: Heritage
colors:
  primary: "#1A1C1E"
  accent: '#B8422E'
typography:
  h1:
    fontFamily: Public Sans
---
## Colors
- **Primary (#1A1C1E):** Deep ink.
"""


def test_reads_design_md(tmp_path):
    f = tmp_path / "DESIGN.md"
    f.write_text(SINQLO, encoding="utf-8")
    b = dc.load_brand(str(f))
    assert b.name == "Northwind" and b.fonts == ["Inter"]
    assert set(b.colors) == {"FF6B00", "FF8A33", "1B1F3B", "FFC48A"}
    f.write_text(YAML, encoding="utf-8")
    b = dc.load_brand(str(f))
    assert b.name == "Heritage" and b.fonts == ["Public Sans"]
    assert set(b.colors) == {"1A1C1E", "B8422E"}


def test_reads_design_tokens(tmp_path):
    f = tmp_path / "tokens.json"
    f.write_text(json.dumps({
        "color": {"orange": {"$type": "color", "$value": "#FF6B00",
                             "$extensions": {"mode": {"dark": "#FF8A33"}}},
                  "action": {"$type": "color", "$value": "{color.orange}"}},
        "fontFamily": {"h1": {"$type": "fontFamily", "$value": ["Inter", "system-ui"]}}}))
    b = dc.load_brand(str(f))
    assert set(b.colors) == {"FF6B00", "FF8A33"} and b.fonts == ["Inter"]


def test_command_line(tmp_path, capsys):
    assert dc.main([str(DECK), "--brand", str(BRAND)]) == 1
    out = capsys.readouterr().out
    assert "3 of 4 slides need a fix" in out and "stretched 42% too wide" in out
    assert dc.main([str(DECK), "--brand", str(BRAND), "--json"]) == 1
    assert json.loads(capsys.readouterr().out)["slides"] == 4


def test_bad_files_get_a_clear_message(tmp_path, capsys):
    old = tmp_path / "old.pptx"
    old.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"0" * 100)
    text = tmp_path / "text.pptx"
    text.write_text("hello")
    other = tmp_path / "other.pptx"
    with zipfile.ZipFile(other, "w") as z:
        z.writestr("a.txt", "hello")
    for f, words in ((old, "password"), (text, "isn't a PowerPoint"),
                     (other, "isn't a PowerPoint"), (tmp_path / "none.pptx", "Can't open")):
        assert dc.main([str(f), "--colors", "#FF6B00"]) == 2
        assert words in capsys.readouterr().err
    assert dc.main([str(DECK)]) == 2
    assert dc.main([str(DECK), "--colors", "orange"]) == 2


def test_doctype_is_refused(tmp_path):
    bad = tmp_path / "bad.pptx"
    with zipfile.ZipFile(DECK) as src, zipfile.ZipFile(bad, "w") as dst:
        for n in src.namelist():
            data = src.read(n)
            if n == "ppt/presentation.xml":
                data = data.replace(b"<p:presentation", b"<!DOCTYPE x><p:presentation", 1)
            dst.writestr(n, data)
    with pytest.raises(dc.DeckError, match="DOCTYPE"):
        dc.check(str(bad), brand())
