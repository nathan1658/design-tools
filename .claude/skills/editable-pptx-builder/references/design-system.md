# Design system

The Swiss International Typographic system used by `swisslib`. Tune by overriding
the constants or by passing `en_sz` / `zh_sz` to `h1()`.

## Slide

| | |
|---|---|
| Size | 13.333 × 7.5 in (16:9) |
| Margins | `MX = 0.55` left / right; `~0.42` top / bottom |
| Grid | 12 columns, `G = 0.16` in gutter |
| `gx(a)` | x position of grid line `a` (1..13) |
| `gspan(a, b)` | (x, width) of cols from line a to b — CSS-grid style |
| `Y_TOP` | 1.02 in — default content top |
| `Y_BOT` | 6.66 in — default content bottom |

## Palette

| Token | Hex | Use |
|---|---|---|
| `BLACK` | `#000000` | text on light, background on dark |
| `WHITE` | `#FFFFFF` | text on dark, background on light |
| `RED` | `#E3000F` | accent: kicker text, page number, square bullets, callout bar, numbox `n` |
| `GREY` | `#7C7C7C` | captions, secondary meta |
| `ZH_W` | `#262626` | CJK body on white slide |
| `ZH_B` | `#CFCFCF` | CJK body on black slide |

**Never hardcode `WHITE` or `BLACK` in run colours.** Use `fg(invert)` for primary
text and `zhc(invert)` for secondary-language body. Theme-flips Just Work that way.

For image / "image panel" backgrounds use `panel(invert)`:

| Invert | Panel |
|---|---|
| `False` | `#EDEDED` |
| `True` | `#171717` |

## Fonts

| Token | Font |
|---|---|
| `LAT` | `"Helvetica Neue"` |
| `ZH` | `"PingFang SC"` |

For CJK or any non-Latin-script run, set `zh=True` on the run. `_runfonts()` sets
both `a:latin` AND `a:ea` typefaces so PowerPoint picks the CJK font for CJK
glyphs even in mixed-script runs.

## Type scale (points)

| Element | EN size | ZH size | Notes |
|---|---|---|---|
| `kicker` | 9 bold uppercase, spc 1.3 | 10 bold | Red |
| `h1` (default) | 29 bold | 18 bold | line 1.04 / 1.20 |
| `h1` (cover) | 50–58 bold | 32–33 bold | manual |
| `lead` (in `para(lead=True)`) | 15 | 12.5 | line 1.42 / 1.58 |
| body (in `para`) | 12 | 11 | line 1.42 / 1.58 |
| `bullets` | 12 bold | 10.5 | line 1.32 / 1.46 |
| `lab` | 12 bold uppercase, spc 0.6 | 12 bold | with 3-pt top rule |
| `numbox.n` | 18 bold RED | — | red number marker |
| `numbox.t` | 13 bold | 11 bold | line 1.12 / 1.25 |
| `numbox.d` | 10 | 9 | description, optional |
| `callout` | 12 bold | 10.5 | red left bar |
| `callout.src` | 8 bold RED uppercase, spc 1.0 | — | citation line |
| `figcaption` | 8 bold uppercase, spc 1.0 | 9 | colour `GREY` |
| `header` / `footer` meta | 8 bold uppercase, spc 0.7–0.8 | 8 | spc = letter-spacing |

## Line-height / spacing conventions

- Headings: `line 1.04–1.20` (tight)
- Body paragraphs: `line 1.42` (EN), `1.58` (ZH — CJK reads better with more leading)
- Bullets: `line 1.32` (EN), `1.46` (ZH)
- Always pair EN with its translation as two paragraphs in **one** text box — they
  stay editable as a unit and the user can tweak each line independently.
- Between an EN line and its ZH twin, use `space_before: 2–3 pt` on the ZH para.

## Letter-spacing

Set with the run-level `"spc"` key (in points). Swiss uppercase meta runs use
`0.6–1.3`. Larger values look "more Swiss" but become hard to read above ~1.5.

## Hairline rules

Use `rect(..., h=0.022, fg(inv))` for the standard hairline. `0.026` for the numbox
top rule, `0.032` for the `lab` separator (a little stronger so the label has weight).
The cover's red accent bar is `h=0.05–0.06`.

## Image conventions

- All images go through `image_contain()` — never naked `add_picture()`. The helper
  adds a background panel + computes the contain-fit rect + centres the image. Edges
  that would otherwise letterbox onto bare slide background become tasteful panels.
- For ultra-wide montages, constrain the box width so the panel doesn't grow huge:
  `figure(..., x=MX + (CONTENT_W - bw)/2, w=bw, h=h, ...)` with `bw = h * image_ar`
  (capped at `CONTENT_W`). See the `WIDE` layout pattern.

## Verification

After writing a build script:

```bash
python3 scripts/render_check.py out.pptx
open /tmp/swiss_contact.png
```

The contact sheet shows all slides at once. **Zero overflow** is the ship bar.
