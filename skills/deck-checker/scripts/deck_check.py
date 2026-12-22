#!/usr/bin/env python3
"""Deck Checker: find off-brand colors, fonts and stretched images in a PowerPoint file.

Runs locally on the Python standard library. Nothing is uploaded.

    python3 deck_check.py deck.pptx --brand brand.json
    python3 deck_check.py deck.pptx --colors "#0B5FFF,#111827" --fonts "Inter"

Exit codes: 0 = on brand, 1 = problems found, 2 = the deck or brand file could not be read.
"""
import argparse
import colorsys
import json
import math
import posixpath
import re
import struct
import sys
import unicodedata
import zipfile
from xml.etree import ElementTree as ET

__version__ = "0.1.0"

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
# ISO "strict" files use other namespace names for the same elements.
STRICT = {
    b"http://purl.oclc.org/ooxml/drawingml/main": A[1:-1].encode(),
    b"http://purl.oclc.org/ooxml/presentationml/main": P[1:-1].encode(),
    b"http://purl.oclc.org/ooxml/officeDocument/relationships": R[1:-1].encode(),
    b"http://purl.oclc.org/ooxml/drawingml/chart": C[1:-1].encode(),
}

MAX_XML = 64 * 1024 * 1024
FILLS = ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")


class DeckError(Exception):
    """A problem the user can fix; shown without a traceback."""


# ---------------------------------------------------------------- brand

HEX = re.compile(r"#([0-9a-fA-F]{8}|[0-9a-fA-F]{6}|[0-9a-fA-F]{3})(?![0-9a-zA-Z])")
WEIGHTS = re.compile(
    r"[\s_-]+(thin|hairline|(extra|ultra|semi|demi)?[\s-]?(light|bold)|regular|normal|book|roman|"
    r"medium|black|heavy|italic|oblique|variable|vf|pt|[1-9]00)$", re.I)
GENERIC = {"serif", "sans-serif", "monospace", "system-ui", "ui-sans-serif", "ui-serif",
           "ui-monospace", "cursive", "fantasy", "inherit"}


def clean_hex(value):
    """'#f60', 'FF6600' or '#FF6600CC' -> 'FF6600'. None if it isn't a hex color."""
    m = re.fullmatch(r"#?([0-9a-fA-F]{8}|[0-9a-fA-F]{6}|[0-9a-fA-F]{3})", str(value).strip())
    if not m:
        return None
    h = m.group(1).upper()
    return "".join(c * 2 for c in h) if len(h) == 3 else h[:6]


def font_family(name):
    """'Inter SemiBold' and 'inter' are the same family: compare them without the weight."""
    name = re.sub(r"\s+", " ", str(name).strip().strip("\"'"))
    if name.lower() == "arial black":  # its own design, not a weight of Arial
        return "arial black"
    while True:
        shorter = WEIGHTS.sub("", name)
        if shorter == name or not shorter:
            return name.lower()
        name = shorter


class Brand:
    def __init__(self, name=""):
        self.name = name
        self.colors = {}  # hex -> name
        self.fonts = []

    def add_color(self, value, name=""):
        h = clean_hex(value)
        if h:
            self.colors.setdefault(h, str(name).strip())

    def add_font(self, value):
        if isinstance(value, (list, tuple)):  # a CSS stack: the rest are fallbacks
            value = value[0] if value else ""
        value = str(value).split(",")[0].strip().strip("\"'")
        if value and value.lower() not in GENERIC and not value.startswith("{"):
            if font_family(value) not in [font_family(f) for f in self.fonts]:
                self.fonts.append(value)


def brand_from_json(data, brand):
    """Reads the simple format from the README, and W3C design tokens."""
    if not isinstance(data, dict):
        raise DeckError("The brand file must be a JSON object with colors and fonts.")
    brand.name = brand.name or str(data.get("name", ""))
    colors = data.get("colors")
    if isinstance(colors, dict):
        for name, value in colors.items():
            if isinstance(value, str):
                brand.add_color(value, name)
    elif isinstance(colors, list):
        for c in colors:
            if isinstance(c, dict):
                brand.add_color(c.get("hex") or c.get("value") or "", c.get("name", ""))
            else:
                brand.add_color(c)
    fonts = data.get("fonts")
    for f in ([fonts] if isinstance(fonts, str) else fonts if isinstance(fonts, list) else []):
        brand.add_font(f.get("name", "") if isinstance(f, dict) else f)

    def tokens(node, name, inherited):
        if not isinstance(node, dict):
            return
        kind = node.get("$type", inherited)
        value = node.get("$value")
        if value is not None:
            if kind == "color":
                if isinstance(value, dict):
                    value = value.get("hex", "")
                brand.add_color(value, name)
                mode = (node.get("$extensions") or {}).get("mode")
                for extra in (mode.values() if isinstance(mode, dict) else []):
                    brand.add_color(extra, name)
            elif kind == "fontFamily":
                brand.add_font(value)
            elif kind == "typography" and isinstance(value, dict):
                brand.add_font(value.get("fontFamily", ""))
        for key, child in node.items():
            if not key.startswith("$"):
                tokens(child, key, kind)

    tokens(data, "", None)


def brand_from_markdown(text, brand):
    """Reads a DESIGN.md: Sinqlo's, or one with YAML tokens at the top."""
    title = re.search(r"^#\s+(.+)$", text, re.M)
    if title and not brand.name:
        brand.name = re.split(r"\s+[—–-]\s+", title.group(1))[0].strip()

    front = re.match(r"\s*---\s*\n(.*?)\n---\s*\n", text, re.S)
    if front:
        for line in front.group(1).splitlines():
            m = re.match(r"\s*([\w-]+):\s*[\"']?(.+?)[\"']?\s*$", line)
            if m and HEX.fullmatch(m.group(2)):
                brand.add_color(m.group(2), m.group(1))
            elif m and m.group(1).lower() in ("fontfamily", "font-family"):
                brand.add_font(m.group(2))
            elif m and m.group(1) == "name" and not line.startswith(" ") and not title:
                brand.name = brand.name or m.group(2)
        text = text[front.end():]

    sections = {}
    for part in re.split(r"^##\s+", text, flags=re.M)[1:]:
        head, _, body = part.partition("\n")
        sections[head.strip().lower()] = body
    color_text = [b for h, b in sections.items() if re.search(r"colou?r|palette|gradient", h)]
    type_text = [b for h, b in sections.items() if re.search(r"typograph|\bfonts?\b", h)]

    for body in color_text or ([] if brand.colors else [text]):
        for line in body.splitlines():
            found = ["#" + h for h in HEX.findall(line)]
            if not found:
                continue
            name = re.search(r"\*\*(.+?)\*\*", line)
            item = re.match(r"\s*[-*]\s+\*\*.+?\*\*:?\s*`?#", line)
            if item:  # "- **orange** `#FF6B00` — note": hexes in the note are not new colors
                brand.add_color(found[0], name.group(1))
                for dark in re.findall(r"dark:\s*`?(#[0-9a-fA-F]{6})", line):
                    brand.add_color(dark, name.group(1) + " (dark)")
            elif not re.search(r"\b(never|avoid|don't|do not|not)\b", line, re.I):
                for h in found:
                    brand.add_color(h, name.group(1) if name and len(found) == 1 else "")
    for body in type_text:
        for m in re.finditer(r"^\s*[-*]\s+\*\*(.+?)\*\*(.*)$", body, re.M):
            label, rest = m.group(1).strip(" :"), m.group(2)
            role = re.fullmatch(r"(headings?|headlines?|display|body|text|titles?|primary|secondary|"
                                r"labels?|captions?|mono|code|fonts?|type scale)", label, re.I)
            if role:
                value = re.match(r"\s*[:—–-]*\s*[`\"']?([A-Z][\w ]+)", rest)
                if value:
                    brand.add_font(value.group(1))
            else:
                brand.add_font(label)
        for m in re.finditer(r"font-?family:\s*[`\"']?([^;`\"'\n,]+)", body, re.I):
            brand.add_font(m.group(1))


def load_brand(path=None, colors="", fonts=""):
    brand = Brand()
    if path:
        try:
            with open(path, encoding="utf-8-sig") as f:
                text = f.read()
        except (OSError, UnicodeDecodeError) as e:
            raise DeckError("Can't read the brand file: %s" % e)
        if path.lower().endswith(".json") or text.lstrip().startswith("{"):
            try:
                brand_from_json(json.loads(text), brand)
            except json.JSONDecodeError as e:
                raise DeckError("The brand file isn't valid JSON: %s" % e)
        else:
            brand_from_markdown(text, brand)
    for c in filter(None, (c.strip() for c in colors.split(","))):
        if not clean_hex(c):
            raise DeckError("'%s' isn't a hex color. Write it like #FF6B00." % c)
        brand.add_color(c)
    for f in filter(None, (f.strip() for f in fonts.split(","))):
        brand.add_font(f)
    if not brand.colors and not brand.fonts:
        raise DeckError("No brand colors or fonts found. Pass --brand with a JSON or DESIGN.md "
                        "file, or use --colors and --fonts.")
    return brand


# ---------------------------------------------------------------- color math

def rgb(h):
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def lab(h):
    def lin(v):
        v /= 255
        return v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4
    r, g, b = (lin(v) for v in rgb(h))
    x = (0.4124564 * r + 0.3575761 * g + 0.1804375 * b) / 0.95047
    y = 0.2126729 * r + 0.7151522 * g + 0.0721750 * b
    z = (0.0193339 * r + 0.1191920 * g + 0.9503041 * b) / 1.08883
    f = [v ** (1 / 3) if v > 0.008856 else 7.787 * v + 16 / 116 for v in (x, y, z)]
    return 116 * f[1] - 16, 500 * (f[0] - f[1]), 200 * (f[1] - f[2])


def distance(a, b):
    """CIEDE2000: about 1 is the smallest difference people notice."""
    L1, a1, b1 = lab(a)
    L2, a2, b2 = lab(b)
    c7 = ((math.hypot(a1, b1) + math.hypot(a2, b2)) / 2) ** 7
    g = 0.5 * (1 - math.sqrt(c7 / (c7 + 25 ** 7)))
    a1, a2 = a1 * (1 + g), a2 * (1 + g)
    c1, c2 = math.hypot(a1, b1), math.hypot(a2, b2)
    h1 = math.degrees(math.atan2(b1, a1)) % 360 if c1 else 0
    h2 = math.degrees(math.atan2(b2, a2)) % 360 if c2 else 0
    dh = 0 if not c1 * c2 else (h2 - h1 + 180) % 360 - 180
    dH = 2 * math.sqrt(c1 * c2) * math.sin(math.radians(dh / 2))
    Lm, Cm = (L1 + L2) / 2, (c1 + c2) / 2
    if not c1 * c2:
        hm = h1 + h2
    elif abs(h1 - h2) <= 180:
        hm = (h1 + h2) / 2
    else:
        hm = ((h1 + h2 + 360) / 2) % 360
    t = (1 - 0.17 * math.cos(math.radians(hm - 30)) + 0.24 * math.cos(math.radians(2 * hm))
         + 0.32 * math.cos(math.radians(3 * hm + 6)) - 0.20 * math.cos(math.radians(4 * hm - 63)))
    sl = 1 + 0.015 * (Lm - 50) ** 2 / math.sqrt(20 + (Lm - 50) ** 2)
    sc, sh = 1 + 0.045 * Cm, 1 + 0.015 * Cm * t
    rc = 2 * math.sqrt(Cm ** 7 / (Cm ** 7 + 25 ** 7))
    rt = -math.sin(math.radians(60 * math.exp(-((hm - 275) / 25) ** 2))) * rc
    dL, dC = L2 - L1, c2 - c1
    return math.sqrt((dL / sl) ** 2 + (dC / sc) ** 2 + (dH / sh) ** 2
                     + rt * (dC / sc) * (dH / sh))


def is_gray(h):
    return math.hypot(*lab(h)[1:]) < 5


def modify(h, node):
    """Applies PowerPoint's 'Lighter 40%' style changes. Transparency is ignored."""
    changed = False
    for m in node:
        op = m.tag.split("}")[-1]
        if op not in ("lumMod", "lumOff", "satMod", "tint", "shade"):
            continue
        v = percent(m.get("val"))
        if v is None:
            continue
        changed = True
        r, g, b = (c / 255 for c in rgb(h))
        if op in ("tint", "shade"):
            r, g, b = ((c * v + (1 - v) if op == "tint" else c * v) for c in (r, g, b))
        else:
            hue, lum, sat = colorsys.rgb_to_hls(r, g, b)
            if op == "lumMod":
                lum *= v
            elif op == "lumOff":
                lum += v
            else:
                sat *= v
            r, g, b = colorsys.hls_to_rgb(hue, min(max(lum, 0), 1), min(max(sat, 0), 1))
        h = "".join("%02X" % round(min(max(c, 0), 1) * 255) for c in (r, g, b))
    return h, changed


def percent(v):
    try:
        return float(v[:-1]) / 100 if v.endswith("%") else int(v) / 100000
    except (AttributeError, ValueError):
        return None


PRESETS = dict(black="000000", white="FFFFFF", red="FF0000", green="008000", blue="0000FF",
               yellow="FFFF00", orange="FFA500", gray="808080", grey="808080", navy="000080",
               purple="800080", teal="008080", silver="C0C0C0", maroon="800000", lime="00FF00",
               aqua="00FFFF", cyan="00FFFF", magenta="FF00FF", fuchsia="FF00FF", olive="808000",
               pink="FFC0CB", brown="A52A2A", gold="FFD700", darkBlue="00008B", dkBlue="00008B",
               lightGray="D3D3D3", ltGray="D3D3D3", darkGray="A9A9A9", dkGray="A9A9A9")


# ---------------------------------------------------------------- images

def image_ratios(data):
    """Possible width/height ratios plus the smallest side in pixels, or None if unknown."""
    w = h = 0
    turned = False
    try:
        if data[:8] == b"\x89PNG\r\n\x1a\n":
            w, h = struct.unpack(">II", data[16:24])
        elif data[:3] == b"GIF":
            w, h = struct.unpack("<HH", data[6:10])
        elif data[:2] == b"BM":
            w, h = struct.unpack("<ii", data[18:26])
        elif data[:4] == b"\x01\0\0\0" and data[40:44] == b" EMF":
            l, t, r, b = struct.unpack("<4i", data[24:40])
            return [(r - l) / (b - t)], 100
        elif data[:2] == b"\xff\xd8":
            i = 2
            while i < len(data) - 9:
                if data[i] != 0xFF:
                    i += 1
                    continue
                marker = data[i + 1]
                if marker == 0xFF:
                    i += 1
                    continue
                if marker == 0x01 or 0xD0 <= marker <= 0xD9:
                    i += 2
                    continue
                size = struct.unpack(">H", data[i + 2:i + 4])[0]
                if marker == 0xE1 and data[i + 4:i + 10] == b"Exif\0\0":
                    turned = exif_turned(data[i + 10:i + 2 + size])
                if 0xC0 <= marker <= 0xCF and marker not in (0xC4, 0xC8, 0xCC):
                    h, w = struct.unpack(">HH", data[i + 5:i + 9])
                    break
                i += 2 + size
    except (struct.error, IndexError, ZeroDivisionError):
        return None
    w, h = abs(w), abs(h)
    if not w or not h:
        return None
    return ([w / h, h / w] if turned else [w / h]), min(w, h)


def exif_turned(tiff):
    """True when the photo carries a 90 degree rotation flag, which apps handle differently."""
    order = "<" if tiff[:2] == b"II" else ">"
    try:
        start = struct.unpack(order + "I", tiff[4:8])[0]
        count = struct.unpack(order + "H", tiff[start:start + 2])[0]
        for n in range(count):
            at = start + 2 + n * 12
            if struct.unpack(order + "H", tiff[at:at + 2])[0] == 0x0112:
                return struct.unpack(order + "H", tiff[at + 8:at + 10])[0] >= 5
    except struct.error:
        pass
    return False


# ---------------------------------------------------------------- deck

class Deck:
    def __init__(self, path):
        try:
            with open(path, "rb") as f:
                magic = f.read(8)
        except OSError as e:
            raise DeckError("Can't open the deck: %s" % e)
        if magic == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
            raise DeckError("This is an old .ppt file or it has a password. "
                            "Save it as a .pptx without a password and try again.")
        try:
            self.zip = zipfile.ZipFile(path)
        except (zipfile.BadZipFile, OSError):
            raise DeckError("This isn't a PowerPoint .pptx file.")
        self.names = set(self.zip.namelist())
        self._xml, self._rels = {}, {}
        root = [t for kind, t, _ in self.rels("").values() if kind == "officeDocument"]
        if not root or root[0] not in self.names or self.xml(root[0]).tag != P + "presentation":
            raise DeckError("This isn't a PowerPoint .pptx file.")
        self.main = root[0]

    def xml(self, name):
        if name not in self._xml:
            try:
                if self.zip.getinfo(name).file_size > MAX_XML:
                    raise DeckError("%s inside the deck is too large to read." % name)
                data = self.zip.read(name)
                if b"<!DOCTYPE" in data[:2048]:
                    raise DeckError("%s contains a DOCTYPE, which PowerPoint never writes." % name)
                for strict, usual in STRICT.items():
                    data = data.replace(strict, usual)
                root = ET.fromstring(data)
            except (KeyError, ET.ParseError, zipfile.BadZipFile, RuntimeError) as e:
                raise DeckError("The deck is damaged: can't read %s (%s)." % (name, e))
            unwrap(root)
            self._xml[name] = root
        return self._xml[name]

    def rels(self, part):
        """id -> (kind, target, is_external)"""
        if part not in self._rels:
            folder, file = posixpath.split(part)
            name = posixpath.join(folder, "_rels", file + ".rels")
            out = {}
            if name in self.names:
                for r in self.xml(name).iter(REL + "Relationship"):
                    external = r.get("TargetMode") == "External"
                    target = r.get("Target", "")
                    if not external:
                        target = (target.lstrip("/") if target.startswith("/")
                                  else posixpath.normpath(posixpath.join(folder, target)))
                    out[r.get("Id")] = (r.get("Type", "").rsplit("/", 1)[-1], target, external)
            self._rels[part] = out
        return self._rels[part]

    def related(self, part, kind):
        return next((t for k, t, ext in self.rels(part).values()
                     if k == kind and not ext and t in self.names), None)

    def slides(self):
        rels = self.rels(self.main)
        ids = [s.get(R + "id") for s in self.xml(self.main).iter(P + "sldId")]
        return [rels[i][1] for i in ids if i in rels and rels[i][1] in self.names]


def unwrap(node):
    """Replaces 'alternate content' wrappers with the version PowerPoint shows."""
    for i, child in reversed(list(enumerate(node))):
        if child.tag == MC + "AlternateContent":
            pick = child.find(MC + "Choice")
            if pick is None:
                pick = child.find(MC + "Fallback")
            node[i:i + 1] = list(pick) if pick is not None else []
    for child in node:
        unwrap(child)


class Theme:
    """Colors and fonts a slide gets when nothing is set on the object itself."""

    def __init__(self, deck, master, layout=None, slide=None):
        part = deck.related(master, "theme")
        root = deck.xml(part) if part else ET.Element("none")
        self.colors, self.fonts = {}, {}
        for c in root.iter(A + "clrScheme"):
            for slot in c:
                for v in slot:
                    self.colors[slot.tag.split("}")[-1]] = v.get("lastClr") or v.get("val")
            break
        for key, tag in (("mj", "majorFont"), ("mn", "minorFont")):
            node = next(root.iter(A + tag), None)
            latin = node.find(A + "latin") if node is not None else None
            self.fonts[key] = latin.get("typeface", "") if latin is not None else ""
        cmap = deck.xml(master).find(P + "clrMap")
        self.map = dict(cmap.attrib) if cmap is not None else {}
        for part in (layout, slide):
            over = next(deck.xml(part).iter(A + "overrideClrMapping"), None) if part else None
            if over is not None:
                self.map = dict(over.attrib)

    def color(self, node):
        """A color element -> (final hex, base hex)"""
        kind = node.tag.split("}")[-1]
        val = node.get("val", "")
        if kind == "srgbClr":
            base = clean_hex(val)
        elif kind == "schemeClr":
            base = clean_hex(self.colors.get(self.map.get(val, val)) or "")
        elif kind == "sysClr":
            base = clean_hex(node.get("lastClr") or
                             {"window": "FFFFFF", "windowText": "000000"}.get(val, ""))
        elif kind == "prstClr":
            base = PRESETS.get(val)
        elif kind == "scrgbClr":
            vals = [percent(node.get(k)) for k in "rgb"]
            if None in vals:
                return None
            srgb = [12.92 * v if v <= 0.0031308 else 1.055 * v ** (1 / 2.4) - 0.055
                    for v in (min(max(v, 0), 1) for v in vals)]
            base = "".join("%02X" % round(v * 255) for v in srgb)
        elif kind == "hslClr":
            sat, lum = percent(node.get("sat")), percent(node.get("lum"))
            if sat is None or lum is None or not node.get("hue", "").isdigit():
                return None
            out = colorsys.hls_to_rgb(int(node.get("hue")) / 21600000, lum, sat)
            base = "".join("%02X" % round(v * 255) for v in out)
        else:
            return None
        return (modify(base, node)[0], base) if base else None

    def font(self, typeface):
        if typeface and typeface.startswith("+"):
            return self.fonts.get(typeface[1:3], "")
        return typeface


def ph_of(shape):
    return shape.find("./*/" + P + "nvPr/" + P + "ph")


def same_placeholder(ph, tree):
    """Finds the layout or master placeholder that this one takes its settings from."""
    if ph is None or tree is None:
        return None
    options = [(s, ph_of(s)) for s in tree.iter(P + "sp")]
    options = [(s, p) for s, p in options if p is not None]
    idx, kind = ph.get("idx"), ph.get("type", "obj")
    for s, p in options:
        if idx is not None and p.get("idx") == idx:
            return s
    alias = {"ctrTitle": "title", "subTitle": "body", "obj": "body"}
    for want in (kind, alias.get(kind, "body" if kind not in ("dt", "ftr", "sldNum") else kind)):
        for s, p in options:
            if p.get("type", "obj") == want:
                return s
    return None


def printable(text, limit=48):
    """Deck text goes to a terminal: drop control characters and shorten it."""
    text = "".join(" " if c.isspace() else c for c in text
                   if c.isspace() or not unicodedata.category(c).startswith("C"))
    text = re.sub(r" +", " ", text).strip()
    return text if len(text) <= limit else text[:limit - 1].rstrip() + "…"


def uses_latin_font(text):
    """False for symbols and for Asian, Arabic or Hebrew text, which use another font slot."""
    return any(c.isalnum() and (ord(c) < 0x0590 or 0x1E00 <= ord(c) < 0x2000) for c in text)


class Checker:
    def __init__(self, deck, brand, tolerance=1.0, stretch=3.0, strict=False):
        self.deck, self.brand = deck, brand
        self.tolerance, self.stretch, self.strict = tolerance, stretch / 100, strict
        self.found, self.notes = {}, {}
        self.unmeasured = set()
        self.place = None
        self.brand_fonts = {font_family(f) for f in brand.fonts}
        self.font_names = {}
        self._closest = {}

    # -- recording

    def add(self, store, kind, value, where, **extra):
        item = store.setdefault((self.place, kind, value), dict(
            place=self.place, kind=kind, value=value, where=[], count=0, **extra))
        item["count"] += 1
        if where and where not in item["where"]:
            item["where"].append(where)

    def closest(self, h):
        if h not in self._closest:
            grays = [b for b in self.brand.colors if is_gray(b)]
            pool = grays if grays and is_gray(h) else self.brand.colors  # don't offer blue for a gray
            best = min(pool, key=lambda b: distance(h, b))
            self._closest[h] = (best, distance(h, best))
        return self._closest[h]

    def on_brand(self, h):
        return h in self.brand.colors or any(
            distance(h, b) <= self.tolerance for b in self.brand.colors)

    def check_color(self, node, where):
        got = self.theme.color(node) if node is not None and self.brand.colors else None
        if not got:
            return
        final, base = got
        if self.on_brand(final):
            return
        best, far = self.closest(final)
        extra = dict(closest="#" + best, closest_name=self.brand.colors[best],
                     difference=round(far, 1))
        if not self.strict:
            if final in ("000000", "FFFFFF"):
                return self.add(self.notes, "neutral", "#" + final, where)
            if base != final and self.on_brand(base):
                return self.add(self.notes, "tint", "#" + final, where, base="#" + base)
        self.add(self.found, "color", "#" + final, where, **extra)

    def check_fill(self, parent, where):
        """Checks a direct fill. Returns True if the object sets its own fill."""
        for name in FILLS:
            fill = parent.find(A + name)
            if fill is None:
                continue
            if name == "solidFill":
                self.check_color(next(iter(fill), None), where)
            elif name in ("gradFill", "pattFill"):
                for c in fill.iter():
                    if c.tag.endswith("Clr"):
                        self.check_color(c, where)
            return True
        return False

    def check_font(self, name, where):
        name = self.theme.font(name)
        if name and self.brand_fonts and font_family(name) not in self.brand_fonts:
            family = font_family(name)  # "Lato Bold" and "Lato" are one finding
            self.add(self.found, "font", self.font_names.setdefault(
                family, printable(WEIGHTS.sub("", name) if family != "arial black" else name, 60)),
                where)

    # -- walking a slide, layout or master

    def check_part(self, part, place, theme, layout=None, master=None, template=False):
        self.place, self.theme, self.part, self.template = place, theme, part, template
        root = self.deck.xml(part)
        self.layout = self.deck.xml(layout) if layout else None
        self.master = self.deck.xml(master) if master else None
        bg = root.find(P + "cSld/" + P + "bg")
        if bg is not None:
            pr, ref = bg.find(P + "bgPr"), bg.find(P + "bgRef")
            if pr is not None:
                self.check_fill(pr, "background")
            elif ref is not None and ref.get("idx") not in ("0", "1000"):
                self.check_color(next(iter(ref), None), "background")
        tree = root.find(P + "cSld/" + P + "spTree")
        if tree is not None:
            self.walk(tree, (1.0, 1.0))

    def walk(self, tree, scale):
        for el in tree:
            kind = el.tag.split("}")[-1]
            props = el.find("./*/" + P + "cNvPr")
            if props is not None and props.get("hidden") in ("1", "true"):
                continue
            if kind == "grpSp":
                pr = el.find(P + "grpSpPr")
                xf = pr.find(A + "xfrm") if pr is not None else None
                sx, sy = scale
                if xf is not None:
                    ext, inner = size(xf, "ext"), size(xf, "chExt")
                    if ext and inner:
                        sx, sy = sx * ext[0] / inner[0], sy * ext[1] / inner[1]
                self.walk(el, (sx, sy))
            elif kind in ("sp", "cxnSp", "pic"):
                if self.template and ph_of(el) is not None:
                    continue  # sample text in a layout isn't shown on slides
                self.shape(el, props, scale, kind)
            elif kind == "graphicFrame":
                self.frame(el, props)

    def shape(self, el, props, scale, kind):
        ph = ph_of(el)
        lay = same_placeholder(ph, self.layout)
        mas = same_placeholder(ph_of(lay) if lay is not None else ph, self.master)
        text = printable("".join(t.text or "" for t in el.iter(A + "t")))
        name = printable(props.get("name", "")) if props is not None else ""
        label = '"%s"' % text if text else name or "shape"
        pr, style = el.find(P + "spPr"), el.find(P + "style")

        empty = ph is not None and kind == "sp" and not text
        if pr is not None and not empty:
            own = self.check_fill(pr, label)
            line = pr.find(A + "ln")
            own_line = self.check_fill(line, label + " outline") if line is not None else False
            if style is not None:
                for ref, done, what in (("fillRef", own or kind == "cxnSp", ""),
                                        ("lnRef", own_line, " outline")):
                    node = style.find(A + ref)
                    if not done and node is not None and node.get("idx") not in (None, "0"):
                        self.check_color(next(iter(node), None), label + what)

        fill = el.find(P + "blipFill")
        if fill is None and pr is not None:
            fill = pr.find(A + "blipFill")
        if fill is not None:
            box = None
            for source in (el, lay, mas):
                spot = source.find(P + "spPr/" + A + "xfrm") if source is not None else None
                box = box or (size(spot, "ext") if spot is not None else None)
            descr = printable(props.get("descr") or "", 60) if props is not None else ""
            useful = descr and descr != name and not re.search(r"\.\w{3,4}$", descr)
            shown = name + (' ("%s")' % descr if useful else "")
            self.image(fill, box, scale, shown or "image")

        body = el.find(P + "txBody")
        if body is not None and text:
            self.text(body, ph, [s for s in (lay, mas) if s is not None], style)

    def text(self, body, ph, parents, style=None, table=False):
        kind = ph.get("type", "obj") if ph is not None else None
        bucket = ("titleStyle" if kind in ("title", "ctrTitle") else
                  "otherStyle" if kind in (None, "dt", "ftr", "sldNum") else "bodyStyle")
        lists = [body.find(A + "lstStyle")]
        lists += [p.find(P + "txBody/" + A + "lstStyle") for p in parents]
        defaults = []
        if kind is None:
            defaults.append(self.deck.xml(self.deck.main).find(P + "defaultTextStyle"))
        if self.master is not None:
            defaults.append(self.master.find(P + "txStyles/" + P + bucket))
        ref = style.find(A + "fontRef") if style is not None else None

        for para in body.iter(A + "p"):
            pp = para.find(A + "pPr")
            level = int(pp.get("lvl", "0")) + 1 if pp is not None else 1

            def at(group):
                out = []
                for s in group:
                    for tag in ("lvl%dpPr" % level, "defPPr"):
                        d = s.find(A + tag + "/" + A + "defRPr") if s is not None else None
                        if d is not None:
                            out.append(d)
                return out

            for run in para:
                if run.tag not in (A + "r", A + "fld"):
                    continue
                t = run.find(A + "t")
                words = t.text if t is not None else None
                if not words or not words.strip():
                    continue
                label = '"%s"' % printable(words)
                own = run.find(A + "rPr")
                near = ([own] if own is not None else []) + at(lists)
                far = at(defaults)

                if uses_latin_font(words):
                    self.check_font(self.first_font(near) or
                                    ("+%s-lt" % {"major": "mj"}.get(ref.get("idx"), "mn")
                                     if ref is not None and ref.get("idx") != "none" else None) or
                                    self.first_font(far) or "+mn-lt", label)
                if own is not None and own.find(A + "hlinkClick") is not None \
                        and own.find(A + "solidFill") is None:
                    link = ET.Element(A + "schemeClr", val="hlink")
                    self.check_color(link, label + " link")
                    continue
                if self.first_fill(near, label):
                    continue
                if table:
                    continue  # comes from the table style, which isn't checked
                if ref is not None and len(ref):
                    self.check_color(ref[0], label)
                else:
                    self.first_fill(far, label)

    @staticmethod
    def first_font(props):
        for p in props:
            latin = p.find(A + "latin")
            if latin is not None and latin.get("typeface"):
                return latin.get("typeface")
        return None

    def first_fill(self, props, label):
        return any(self.check_fill(p, label) for p in props)

    def frame(self, el, props):
        name = printable(props.get("name", "")) if props is not None else ""
        for tbl in el.iter(A + "tbl"):
            for cell in tbl.iter(A + "tc"):
                pr = cell.find(A + "tcPr")
                words = printable("".join(t.text or "" for t in cell.iter(A + "t")))
                label = 'table cell "%s"' % words if words else "table " + name
                if pr is not None:
                    self.check_fill(pr, label)
                    for edge in ("lnL", "lnR", "lnT", "lnB"):
                        line = pr.find(A + edge)
                        if line is not None:
                            self.check_fill(line, label + " border")
                body = cell.find(A + "txBody")
                if body is not None:
                    self.text(body, None, [], table=True)
        rels = self.deck.rels(self.part)
        for chart in el.iter(C + "chart"):
            _, target, external = rels.get(chart.get(R + "id"), ("", "", True))
            if not external and target in self.deck.names:
                self.chart(self.deck.xml(target), name or "chart")
        if any(n.tag.endswith("/diagram}relIds") for n in el.iter()):
            for kind, target, external in rels.values():
                if kind == "diagramDrawing" and not external and target in self.deck.names:
                    self.loose(self.deck.xml(target), "SmartArt " + name)

    def chart(self, root, name):
        self.loose(root, name)
        for kind in ("barChart", "bar3DChart", "lineChart", "areaChart", "scatterChart"):
            for group in root.iter(C + kind):
                for n, ser in enumerate(group.findall(C + "ser")):
                    if ser.find(C + "spPr") is None:  # PowerPoint uses the theme's accents
                        auto = ET.Element(A + "schemeClr", val="accent%d" % (n % 6 + 1))
                        self.check_color(auto, name)
        if next(root.iter(A + "latin"), None) is None:
            self.check_font("+mn-lt", name + " labels")

    def loose(self, root, label):
        for el in root.iter():
            if el.find(A + "solidFill") is not None or el.find(A + "gradFill") is not None:
                self.check_fill(el, label)
            if el.tag == A + "latin" and el.get("typeface"):
                self.check_font(el.get("typeface"), label)

    def image(self, fill, box, scale, label):
        blip = fill.find(A + "blip")
        if blip is None or not box or fill.find(A + "tile") is not None:
            return
        _, target, external = self.deck.rels(self.part).get(
            blip.get(R + "embed"), ("", "", True))
        if external or target not in self.deck.names:
            return
        real = image_ratios(self.deck.zip.read(target))
        if not real:
            self.unmeasured.add(target)
            return
        ratios, smallest = real
        if smallest < 8:
            return  # thin strips and single pixels are stretched on purpose

        def inside(node):
            edge = {k: percent(node.get(k, "0")) or 0 for k in "lrtb"} if node is not None \
                else dict.fromkeys("lrtb", 0)
            return 1 - edge["l"] - edge["r"], 1 - edge["t"] - edge["b"]

        crop = inside(fill.find(A + "srcRect"))
        rect = inside(fill.find(A + "stretch/" + A + "fillRect"))
        if min(crop + rect) <= 0:
            return
        shown = (box[0] * scale[0] * rect[0]) / (box[1] * scale[1] * rect[1])
        change = min((shown / (r * crop[0] / crop[1]) for r in ratios),
                     key=lambda c: abs(math.log(c)))
        if abs(math.log(change)) > math.log(1 + max(self.stretch, 1 / smallest)):
            way = "wide" if change > 1 else "tall"
            off = round((change if change > 1 else 1 / change) * 100 - 100)
            self.add(self.found, "stretched", label, "", percent=off, direction=way)

    # -- the whole deck

    def run(self):
        slides = self.deck.slides()
        shared = {}
        for number, part in enumerate(slides, 1):
            layout = self.deck.related(part, "slideLayout")
            master = self.deck.related(layout, "slideMaster") if layout else None
            if not master:
                raise DeckError("The deck is damaged: slide %d has no template." % number)
            root = self.deck.xml(part)
            shows = root.get("showMasterSp") not in ("0", "false")
            has_bg = root.find(P + "cSld/" + P + "bg") is not None
            if shows or not has_bg:
                shared.setdefault((layout, master, "layout"), []).append(number)
                if self.deck.xml(layout).get("showMasterSp") not in ("0", "false"):
                    shared.setdefault((None, master, "master"), []).append(number)
            self.check_part(part, number, Theme(self.deck, master, layout, part), layout, master)
        used = {}
        for (layout, master, _), numbers in shared.items():
            part = layout or master
            title = self.deck.xml(part).find(P + "cSld").get("name")
            place = "layout: " + printable(title or part) if layout else "slide master"
            while place in used:
                place += " (2)"
            used[place] = numbers
            self.check_part(part, place, Theme(self.deck, master, layout),
                            None, master, template=True)
        slide_items = [i for i in self.found.values() if isinstance(i["place"], int)]
        template = [dict(i, slides=used[i["place"]]) for i in self.found.values()
                    if not isinstance(i["place"], int)]
        order = {"color": 0, "font": 1, "stretched": 2}
        slide_items.sort(key=lambda i: (i["place"], order[i["kind"]]))
        return dict(
            brand=self.brand.name,
            slides=len(slides),
            slides_with_problems=len({i["place"] for i in slide_items}),
            problems=[dict(i, slide=i["place"]) for i in slide_items],
            template_problems=template,
            notes=list(self.notes.values()),
            images_not_measured=sorted(self.unmeasured),
            checked=dict(colors=bool(self.brand.colors), fonts=bool(self.brand.fonts), images=True),
            ok=not self.found,
        )


def size(xfrm, tag):
    node = xfrm.find(A + tag)
    try:
        w, h = int(node.get("cx")), int(node.get("cy"))
        return (w, h) if w > 0 and h > 0 else None
    except (AttributeError, TypeError, ValueError):
        return None


def check(deck_path, brand, **options):
    return Checker(Deck(deck_path), brand, **options).run()


# ---------------------------------------------------------------- report

def plural(n, word):
    return "%d %s%s" % (n, word, "" if n == 1 else "s")


def describe(i, fonts):
    if i["kind"] == "color":
        name = " " + i["closest_name"] if i["closest_name"] else ""
        near = "Almost" if i["difference"] < 5 else "Closest:"
        line = "%s is not a brand color. %s%s %s." % (i["value"], near, name, i["closest"])
    elif i["kind"] == "font":
        line = "%s is not a brand font. Use %s." % (i["value"], " or ".join(fonts))
    else:
        line = "%s is stretched %d%% too %s." % (i["value"], i["percent"], i["direction"])
    if i["where"]:
        more = len(i["where"]) - 2
        line += "\n      in " + ", ".join(i["where"][:2])
        line += " and %d more" % more if more > 0 else ""
    return "  - " + line


def ranges(numbers):
    out = []
    for n in numbers:
        if out and out[-1][1] == n - 1:
            out[-1][1] = n
        else:
            out.append([n, n])
    return ", ".join(str(a) if a == b else "%d-%d" % (a, b) for a, b in out)


def report(result, brand):
    lines = []
    total = len(result["problems"]) + len(result["template_problems"])
    who = " for " + printable(brand.name) if brand.name else ""
    if result["ok"]:
        lines.append("On brand%s. No problems on %s." % (who, plural(result["slides"], "slide")))
    else:
        lines.append("%s found%s. %d of %s need a fix." % (
            plural(total, "problem"), who, result["slides_with_problems"],
            plural(result["slides"], "slide")))
    common = {}
    for i in result["problems"]:
        if i["kind"] != "stretched":
            common.setdefault((i["kind"], i["value"]), []).append(i)
    top = sorted((v for v in common.values() if len(v) > 2), key=len, reverse=True)[:5]
    if top:
        lines.append("\nFix these first")
        for items in top:
            line = describe(dict(items[0], where=[]), brand.fonts)
            lines.append("%s On %s." % (line, plural(len(items), "slide")))
    current = None
    for i in result["problems"]:
        if i["slide"] != current:
            current = i["slide"]
            lines.append("\nSlide %d" % current)
        lines.append(describe(i, brand.fonts))
    current = None
    for i in result["template_problems"]:
        if i["place"] != current:
            current = i["place"]
            lines.append("\nTemplate, %s (used by slide %s)" % (current, ranges(i["slides"])))
        lines.append(describe(i, brand.fonts))

    extra = []
    for kind, words in (("tint", "a lighter or darker version of a brand color"),
                        ("neutral", "plain black or white, not in your brand colors")):
        items = [n for n in result["notes"] if n["kind"] == kind]
        if items:
            values = sorted({n["value"] for n in items})
            shown = ", ".join(values[:4]) + (" and %d more" % (len(values) - 4)
                                             if len(values) > 4 else "")
            extra.append("  - %s: %s. Use --strict to count it." % (shown, words))
    if not brand.colors:
        extra.append("  - Colors weren't checked: no brand colors given.")
    if not brand.fonts:
        extra.append("  - Fonts weren't checked: no brand fonts given.")
    if result["images_not_measured"]:
        extra.append("  - %s couldn't be measured." % plural(
            len(result["images_not_measured"]), "image file"))
    if extra:
        lines += ["\nNot counted"] + extra
    lines.append("\nNot checked: colors inside pictures, whether a logo is the current version, "
                 "and colors from table styles.")
    return "\n".join(lines)


def main(argv=None):
    ap = argparse.ArgumentParser(
        prog="deck-check", description="Find off-brand colors, fonts and stretched images "
        "in a PowerPoint file. Runs on your computer; nothing is uploaded.")
    ap.add_argument("deck", help="the .pptx file")
    ap.add_argument("--brand", help="brand file: JSON, W3C design tokens or a DESIGN.md")
    ap.add_argument("--colors", default="", help='brand colors, like "#FF6B00,#111827"')
    ap.add_argument("--fonts", default="", help='brand fonts, like "Inter,Georgia"')
    ap.add_argument("--strict", action="store_true",
                    help="also count tints of brand colors and plain black or white")
    ap.add_argument("--tolerance", type=float, default=1.0, metavar="N",
                    help="color difference to accept (default 1: too small to see)")
    ap.add_argument("--stretch", type=float, default=3.0, metavar="PERCENT",
                    help="image distortion to accept (default 3)")
    ap.add_argument("--json", action="store_true", help="print the result as JSON")
    ap.add_argument("--version", action="version", version=__version__)
    args = ap.parse_args(argv)
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    try:
        brand = load_brand(args.brand, args.colors, args.fonts)
        result = check(args.deck, brand, tolerance=args.tolerance,
                       stretch=args.stretch, strict=args.strict)
    except DeckError as e:
        print("Error: %s" % e, file=sys.stderr)
        return 2
    print(json.dumps(result, indent=2, ensure_ascii=False) if args.json
          else report(result, brand))
    return 0 if result["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
