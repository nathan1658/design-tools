# Styles — visual catalogue

Seven presets. Two produce editable PPTX, five produce HTML decks.

## 1. Swiss-Bright

| Attribute | Value |
|---|---|
| Output | Editable `.pptx` |
| Driver | `editable-pptx-builder` |
| Background | White (#FFFFFF) |
| Ink | Black (#000000) |
| Accent | Red square (#E3000F) |
| Type | Helvetica Neue (Latin) + PingFang SC (CJK) |
| Grid | 12 columns × hairline rules |
| Best for | Clinical / academic / corporate / any English-first context |

`new_slide(prs, invert=False)`. Apply Swiss-style rule blocks via `kicker` / `lab` / `bullets` / `callout`.

## 2. Swiss-Dark

| Attribute | Value |
|---|---|
| Output | Editable `.pptx` |
| Driver | `editable-pptx-builder` |
| Background | Black (#000000) |
| Ink | White (#FFFFFF) |
| Accent | Red square (#E3000F) |
| Type | Helvetica Neue + PingFang SC |
| Best for | Cinematic openings, late-night creative pitches, contrast with bright section dividers |

`new_slide(prs, invert=True)`. The skill defaults to invert=True for cover + closing slides, with the body inverting between True / False to maintain rhythm. If the user wants "all dark", pass invert=True to every slide.

## 3. Magazine · Ink Classic (墨水经典)

| Attribute | Value |
|---|---|
| Output | Single-file HTML deck |
| Driver | `guizang-ppt-skill` |
| Theme block | `--ink:#0a0a0b; --paper:#f1efea` (or Swiss-Bright tighter `#f4f3ee`) |
| Type | Noto Serif SC + Playfair Display (display) · Noto Sans SC + Inter (body) · IBM Plex Mono (meta) |
| WebGL background | Holographic Dispersion (dark) + Spiral Vortex (light) |
| Best for | General-purpose talks, product launches, mixed creative + technical |

Default when the user doesn't have strong opinions about style.

## 4. Magazine · Indigo Porcelain (靛蓝瓷)

| Attribute | Value |
|---|---|
| Theme block | `--ink:#0a1f3d; --paper:#f1f3f5` |
| Tone | Deep indigo + porcelain white — academic, technical, considered |
| Best for | AI / engineering / research / data / methodology talks |

Use when content is technical and the audience appreciates restraint.

## 5. Magazine · Forest Ink (森林墨)

| Attribute | Value |
|---|---|
| Theme block | `--ink:#1a2e1f; --paper:#f5f1e8` |
| Tone | Deep forest + ivory — like old National Geographic |
| Best for | Sustainability / nature / non-fiction / culture talks |

## 6. Magazine · Kraft Paper (牛皮纸)

| Attribute | Value |
|---|---|
| Theme block | `--ink:#2a1e13; --paper:#eedfc7` |
| Tone | Warm brown on cream — like a paper envelope or old notebook |
| Best for | Humanities / literature / nostalgia / independent magazine vibes |

## 7. Magazine · Dune (沙丘)

| Attribute | Value |
|---|---|
| Theme block | `--ink:#1f1a14; --paper:#f0e6d2` |
| Tone | Charcoal on sand — minimal, high-end, gallery |
| Best for | Design / art / fashion / creative-led brands |

---

## Choosing fast

| If the request mentions… | Pick |
|---|---|
| "editable PowerPoint" / ".pptx" / "presentation file" | Swiss-Bright or Swiss-Dark |
| "magazine" / "editorial" / "Monocle" / "horizontal swipe" | Magazine · Ink Classic (default) |
| "tech talk" / "demo day" / "AI" / "engineering" | Magazine · Indigo Porcelain |
| "nature" / "sustainability" / "culture" | Magazine · Forest Ink |
| "humanities" / "books" / "warm" / "vintage" | Magazine · Kraft Paper |
| "art" / "design" / "brand" / "gallery" | Magazine · Dune |
| Clinical / medical / professional | Swiss-Bright (the most legible) |
| Dark venue / projector with weak black levels | Swiss-Bright > Swiss-Dark > all Magazine bright themes |

## Non-negotiables

- **Cannot mix theme colours.** Each deck uses exactly one preset.
- **Cannot output editable PPTX from Magazine.** HTML is the only Magazine output.
- **Cannot output HTML deck from Swiss.** PPTX is the only Swiss output.
  (If both formats are needed, run the skill twice with different style answers.)
