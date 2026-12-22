# Deck Checker

Find every off-brand slide before your audience does.

Give it a PowerPoint file and your brand's colors and fonts. It lists every wrong color, wrong font and stretched image, slide by slide.

```
5 problems found for Northwind. 3 of 4 slides need a fix.

Slide 2
  - #F26A21 is not a brand color. Almost orange #FF6B00.
      in Rectangle 4, Rectangle 5

Slide 3
  - Arial is not a brand font. Use Inter.
      in "Pasted from last year's deck"
  - Northwind logo is stretched 42% too wide.
```

- **Private.** It runs on your computer. Your deck is never uploaded by this tool.
- **Same answer every time.** It reads the file itself, with no AI in the check.
- **Nothing to install** beyond Python 3.9 or newer.

## Get it

```bash
git clone https://github.com/iframefonts/deck-checker.git
cd deck-checker
```

## Use it with Claude

For Claude Code, copy the skill into your skills folder:

```bash
mkdir -p ~/.claude/skills && cp -R skills/deck-checker ~/.claude/skills/
```

Then ask:

> Is this deck on brand? Our colors are #FF6B00 and #1B1F3B, and our font is Inter.

When you use it through Claude, the deck is handled under your Claude plan's terms like any other file you share.

## Use it as a command

```bash
python3 skills/deck-checker/scripts/deck_check.py deck.pptx --colors "#FF6B00,#1B1F3B" --fonts "Inter"
python3 skills/deck-checker/scripts/deck_check.py deck.pptx --brand brand.json
```

Try it on the example, a made-up deck with mistakes on purpose:

```bash
python3 skills/deck-checker/scripts/deck_check.py examples/northwind-deck.pptx --brand examples/northwind-brand.json
```

| Option | What it does |
|---|---|
| `--brand FILE` | Your brand: JSON, W3C design tokens or a DESIGN.md |
| `--colors`, `--fonts` | The same, typed in |
| `--strict` | Also counts tints of brand colors, and plain black or white |
| `--tolerance N` | How different a color may be. Default 1, too small to see |
| `--stretch PERCENT` | How distorted an image may be. Default 3 |
| `--json` | Prints data instead of text |

It exits with 0 when the deck is on brand, 1 when it finds problems and 2 when it can't read a file.

## The brand file

```json
{
  "name": "Northwind",
  "colors": { "orange": "#FF6B00", "ink": "#1B1F3B", "white": "#FFFFFF" },
  "fonts": ["Inter"]
}
```

If you keep your brand in [Sinqlo](https://sinqlo.com/), use the DESIGN.md or JSON tokens of your brand kit as the brand file. With [Sinqlo MCP](https://sinqlo.com/mcp/) connected, Claude gets the current colors and fonts itself. You don't need an account to use Deck Checker.

## What it checks

- **Colors** of text, shapes, outlines, backgrounds, table cells, charts and SmartArt, including those that come from the theme or the slide master.
- **Fonts**, including the default font a text box falls back to when nobody picked one. Weights count as the same family, so Inter SemiBold passes as Inter.
- **Images** that are wider or taller than the original file, with cropping and grouping taken into account.

## What it can't check

- Colors inside a picture, or whether a logo is an old version.
- Colors that come from a table style, and some automatic chart colors, such as pie slices.
- Fonts used for Chinese, Japanese, Korean, Arabic or Hebrew text.
- Old `.ppt` files and files with a password. Save them as `.pptx` first.

## Development

```bash
uv run --with pytest --with python-pptx --with pillow pytest
```

## Support

Questions or a wrong result? Email [info@sinqlo.com](mailto:info@sinqlo.com). Please don't send confidential decks.

Made by [Sinqlo](https://sinqlo.com/). MIT license.
