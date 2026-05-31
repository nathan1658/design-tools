---
name: editable-pptx-builder
description: Build a fully-editable PowerPoint (.pptx) with python-pptx — real text boxes, vector shapes, placed images, NO screenshot-per-slide. Specialised for Swiss International Typographic style with the 12-column grid, hairline rules, red square bullets, Helvetica/PingFang, and bilingual stacked text (EN + 中文 or any pair of languages). Ships with a PIL-based validation renderer that re-reads the saved .pptx and flags text overflow on every slide. Use this skill whenever the user wants to convert HTML, Markdown, web decks or structured content into an EDITABLE PowerPoint, asks for a Swiss / Bauhaus / grid-based PPTX, needs a bilingual PowerPoint, wants to programmatically build a .pptx with python-pptx and have it laid out well, or wants to validate an existing .pptx file for layout issues like text overflow. Also use when the user says "editable pptx", "convert HTML to PowerPoint", "bilingual slides", "Swiss style deck", or wants a .pptx they can open in PowerPoint or Keynote and edit.
---

# Editable Swiss-Style PPTX Builder

## What this skill does

Builds a **native editable** `.pptx` — with real text boxes, vector rectangles, and
placed pictures — using `python-pptx`. Swiss International Typographic style
(black / white / red, 12-column grid, Helvetica + PingFang, hairline rules, red square
bullets) is the default aesthetic. Ships with a validation renderer
(`scripts/render_check.py`) that opens the saved file with PIL, redraws every slide
with real fonts and real text wrapping, and flags any text overflow.

**Why this matters:** the easy-but-wrong alternative is taking a screenshot of each
slide of an HTML deck and pasting one image per slide. That `.pptx` *looks* right but
is **not editable** — text can't be changed, shapes can't be moved. This skill
produces a file someone can open in PowerPoint or Keynote and actually edit.

## When to use

Use this skill whenever the user wants any of:

- Convert an HTML, Markdown, or web deck into an **editable** `.pptx`
- A Swiss International, Bauhaus, or strict-grid PowerPoint from scratch
- A bilingual PowerPoint (English + Chinese, or any two languages stacked per element)
- Programmatically generate a `.pptx` with python-pptx, laid out well
- Validate an existing `.pptx` for text overflow / layout issues

## Prerequisites

```bash
pip install python-pptx Pillow
```

Latin font: Helvetica / Helvetica Neue (on macOS). CJK font: PingFang SC (declared in
the file). For the PIL validation render, PingFang.ttc can't be opened by Pillow on
macOS — `render_check.py` uses STHeiti Medium as a stand-in (visual sanity only;
the saved `.pptx` still specifies PingFang SC, which PowerPoint / Keynote render
correctly).

## Workflow

### 1. Gather the content

You need, per slide:

- Section name (for the running header) — EN + secondary-language
- Slide number / page count
- Headline (EN + secondary)
- Body content: paragraphs / bullets / numbered points / callouts
- Image paths (local files) — pictures are embedded, not linked
- Captions (EN + secondary)

### 2. Plan light / dark rhythm

Each slide is either light (`invert=False`, white background, black text) or dark
(`invert=True`, black background, white text). Mix them — 3+ consecutive same-theme
slides feel monotonous. Cover and closing slides usually go dark.

For a fully-light deck pass `invert=False` everywhere.

### 3. Pick a layout per slide

See `references/layouts.md` for the 10 patterns:

| Pattern | Use for |
|---|---|
| `COVER` | Opening title slide |
| `TEXT_2COL` | Head + lead + 2 labelled bullet columns |
| `NUM4` | Head + 4 numbered cards in a row |
| `MIMICS6` | Head + para + 6 small numbered cards (3×2) |
| `SPLIT` | Text column + image column (5/7 split) |
| `WIDE` | Head + para + a wide image full width |
| `IMG2_TEXT` | Head + para + 2 side-by-side images |
| `IMG2_BIG` | Head + 2 large side-by-side images (no body) |
| `IMG1` | Head + a single centred image |
| `SUMMARY_2X2` | Head + 4 numbered cards in a 2×2 grid |
| `CLOSE` | Closing slide (Thank you / signature image) |

### 4. Build with the helpers in `scripts/swisslib.py`

Import the library, create a presentation, build each slide with the component
helpers — they handle font, colour, spacing, and CJK font fallback automatically.

```python
import sys
sys.path.insert(0, "<skill-path>/scripts")
from swisslib import *

prs = new_presentation()                                 # 13.333 × 7.5 in, 16:9
s = new_slide(prs, invert=False)
header(s, False, "Background · The Disease", "背景 · 疾病本身", page=2, total=25)
y = kicker(s, MX, Y_TOP, 9, "Pathology", "病理", False)
y = h1(s, MX, y, 11, "What is CNS lymphoma", "什么是中枢神经系统淋巴瘤", False)
y = para(s, MX, y + 0.12, 10,
         "95% are diffuse large B-cell type.",
         "95% 属于弥漫大 B 细胞类型。",
         False, lead=True)
# … two-column section, etc.
footer(s, False, left="My deck title", right="Author · Org")
prs.save("output.pptx")
```

See `examples/cns_lymphomas_build.py` for a complete 25-slide bilingual reference
build using every layout.

### 5. Validate

```bash
python3 <skill-path>/scripts/render_check.py output.pptx
```

For each slide it prints `slide NN: ok` or `slide NN: OVERFLOW [...]`, saves
per-slide PNGs to `/tmp/swiss_NN.png`, and a contact sheet to `/tmp/swiss_contact.png`.
Open the contact sheet to eyeball the layout — that's the visual validation.

If a slide flags **OVERFLOW**, the usual fixes are:

- Reduce image height(s) on that slide
- Trim paragraph content
- Reduce font sizes on labels / captions

### 6. Open in PowerPoint or Keynote

Double-click — the `.pptx` opens natively and is fully editable. Keynote imports
PPTX cleanly. **Avoid AppleScript automation** for headless export on macOS — the
Automation-permission prompt blocks it; validate via `render_check.py` plus
`qlmanage -t -s 1400 -o /tmp/ql output.pptx` (QuickLook thumbnail of slide 1)
instead.

## How to think about layout

- **Coordinates are in inches.** Slide is 13.333 × 7.5 (16:9). `Y_TOP = 1.02` is the
  default content top (just below the header rule); `Y_BOT = 6.66` is the bottom
  (just above the footer rule).
- **Stack vertically.** Most component helpers return the bottom `y`. Pass that as
  the starting `y` for the next block. Add a small gap (`0.1`–`0.3`") between blocks.
- **Use `gspan(a, b)` for columns.** `gx(1) … gx(13)` are the 12 grid lines.
  `gspan(1, 6)` gives a 5-column block at the left; `gspan(7, 13)` gives a 6-column
  block on the right.
- **Never hardcode `WHITE` or `BLACK` in run colours.** Use `fg(invert)` and
  `zhc(invert)`. A slide that flips theme should look correct without code changes —
  the helpers handle it.

## References (read as needed)

- `references/design-system.md` — palette, type scale, 12-column grid math, line-height conventions
- `references/layouts.md` — the 10 layout patterns with copy-paste code blocks
- `references/gotchas.md` — known issues and fixes (PIL+PingFang, AppleScript wall, hardcoded-colour trap, image contain letterboxing)

## What ships with the skill

- `scripts/swisslib.py` — geometry, palette, font handling, all component helpers
  (`header`, `footer`, `kicker`, `h1`, `para`, `bullets`, `lab`, `numbox`, `callout`,
  `figure`, `image_contain`)
- `scripts/render_check.py` — the validation renderer (takes a `.pptx` path as arg)
- `examples/cns_lymphomas_build.py` — a complete 25-slide bilingual build (a medical
  radiology talk: "CNS Lymphomas — A Great Mimicker on MRI"), using every layout
  pattern. The skill grew out of this build.

## Quality bar

A finished deck should:

1. Open without warnings in PowerPoint **and** Keynote.
2. Pass `render_check.py` with **zero overflow**.
3. Look uncluttered on the contact sheet — pictures intact, text not crashing into
   the footer, hairline rules straight and full-width.
4. Have **no hardcoded `WHITE`/`BLACK`** in run colours (grep your build script).
5. Have a consistent light / dark rhythm — not 5+ same-theme slides in a row.
