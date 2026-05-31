---
name: deck-builder
description: Compound skill that orchestrates editable-pptx-builder and guizang-ppt-skill behind a short interview. Asks for style, language, speaker-notes mode, speaker-note audience, and source path, then ships PPTX (Swiss styles) or HTML (Magazine styles), plus an optional Swiss-style speaker-notes DOCX. Use when the user says "make a deck", "build a presentation", "convert this PPT", "I need slides", "speaker notes too" — anything that benefits from a guided, multi-format deck pipeline.
---

# Deck Builder — compound skill

Single entry point that wraps two underlying skills:

| Underlying skill | Produces |
|---|---|
| `editable-pptx-builder` | **Editable Swiss-style .pptx** (real text boxes, vector shapes, hairline rules, red square bullets, Helvetica + PingFang) |
| `guizang-ppt-skill` | **Single-file Magazine HTML deck** (horizontal swipe, WebGL fluid background, serif + sans, 5 preset themes) |

Both are content-driven. Both validated. This skill picks the right one based on a short interview, then drives the build.

## When to use

- "Convert this PPT into something nicer"
- "Build a deck from this outline"
- "I want a Swiss / Magazine / editorial / bilingual presentation"
- "Make slides + speaker notes for [topic]"
- Any time the source is unstructured prose or a deck and the user wants a polished output

## Workflow

### Step 1 · Interview (4 to 5 questions)

Use `AskUserQuestion`. Ask them **in this order** — never skip Q1 / Q2 / Q3 / Q5, and only skip Q4 if Q3 = no notes.

| # | Question | Options |
|---|---|---|
| **Q1 Style** | Which visual style? | Swiss-Bright · Swiss-Dark · Magazine · Ink Classic · Magazine · Indigo Porcelain · Magazine · Forest Ink · Magazine · Kraft Paper · Magazine · Dune |
| **Q2 Language** | Slide / deck language? | English only · Chinese only · Bilingual (EN + 中文 stacked) |
| **Q3 Speaker notes** | Notes mode? | Embedded in deck only · Embedded + separate DOCX · No notes |
| **Q4 Notes audience** | (Only if Q3 ≠ no notes) Notes language? | Same as deck · English only · Chinese only · Bilingual |
| **Q5 Source** | Where is the source content? | Path to a file (.pptx / .md / .txt / .docx) · Use the outline already in this conversation |

You may ask Q1+Q2+Q3 in one `AskUserQuestion` call (4-question max per call). Then Q4 conditionally + Q5 in a second call.

If a file path or attachment is **obvious** in the user's first message, prefill it and still confirm in Q5.

### Step 2 · Pick the build path

Use this matrix:

```
Q1 = Swiss-Bright / Swiss-Dark
  → Build path: SWISS
  → Driver:    editable-pptx-builder
  → Templates: templates/build_pptx_en.py  (Q2 = English only)
               templates/build_pptx_zh.py  (Q2 = Chinese only)
               templates/build_pptx_bi.py  (Q2 = Bilingual)
  → Output:    <output_dir>/<deck_slug>.pptx

Q1 = Magazine · *
  → Build path: MAGAZINE
  → Driver:    guizang-ppt-skill
  → Theme:     Ink Classic → 墨水经典   |   Indigo Porcelain → 靛蓝瓷
               Forest Ink → 森林墨       |   Kraft Paper → 牛皮纸   |   Dune → 沙丘
  → Output:    <output_dir>/index.html  +  <output_dir>/images/  +  <output_dir>/assets/

Q3 contains DOCX
  → Also build: templates/build_docx.py
  → Output:    <output_dir>/<deck_slug>_SpeakerNotes.docx
```

### Step 3 · Distil the source

If Q5 = file path:

```bash
python3 -c "
from pptx import Presentation
prs = Presentation('<path>')
for i, slide in enumerate(prs.slides, 1):
    # extract title, body text, notes
    ...
"
```

For `.md` / `.txt` / `.docx` sources, read directly with `Read` (or `python-docx` for docx).

Then **distil** to roughly 22-28 slides. Hard rules:

- Drop duplicate / near-duplicate source slides
- Drop AI-generated cue cards or transition reminders unless they are content
- Group by act (3-6 acts is typical) — title each act for the divider slides
- Keep at most 1 case study slide per case; merge multi-page cases
- For every distilled slide, write: title (≤ 6 words), body (3-5 bullets OR a quote OR a stat), speaker note (60-150 words)

### Step 4 · Plan rhythm

**SWISS path** — alternate `invert=False` (bright) and `invert=True` (dark). No 3 consecutive same-theme slides. Cover usually dark; takeaway often dark; closing often dark; everything else bright by default.

**MAGAZINE path** — alternate `light` / `dark` / `hero light` / `hero dark`. Cover = `hero dark`. Act dividers alternate. Body = light/dark mix. See `~/.claude/skills/guizang-ppt-skill/references/layouts.md` for the exact rules.

If the user explicitly asks for "all bright" or "all dark", honour it and skip rhythm planning.

### Step 5 · Build

Copy the appropriate template into the output folder, fill in slide-by-slide.

**Default output folder:** `<source_directory>/ppt/`

If Q5 = "use outline from conversation", default to `~/Downloads/<deck_slug>/ppt/`.

`<deck_slug>` = the deck title in `lower_snake_case`, trimmed to 60 chars.

#### SWISS build commands

```bash
mkdir -p "<output_dir>"
cp "<SKILL_ROOT>/templates/build_pptx_<lang>.py" "<output_dir>/build_pptx.py"
# Edit the script — replace SLIDE_FUNCTIONS and SPEAKER_NOTES with distilled content.
# All build_pptx_*.py templates share the same skeleton; only the EN/ZH/BI helpers differ.
cd "<output_dir>" && python3 build_pptx.py

# Validate — zero-overflow gate
python3 ~/.claude/skills/editable-pptx-builder/scripts/render_check.py <deck_slug>.pptx
```

If `render_check.py` reports any `OVERFLOW`, follow the fixes in
`~/.claude/skills/editable-pptx-builder/references/gotchas.md` (shrink images, trim copy, reduce font sizes on labels/captions).

#### MAGAZINE build commands

```bash
mkdir -p "<output_dir>/images" "<output_dir>/assets"
cp ~/.claude/skills/guizang-ppt-skill/assets/template.html "<output_dir>/index.html"
cp ~/.claude/skills/guizang-ppt-skill/assets/motion.min.js "<output_dir>/assets/motion.min.js"

# Replace the theme :root block (see guizang-ppt-skill/references/themes.md)
# Replace the <title>
# Inject distilled slides at the <!-- SLIDES_HERE --> marker
# Verify class rhythm: grep 'class="slide ' index.html
```

Open `index.html` directly in a browser — no server needed.

#### DOCX build commands (when Q3 ≠ no notes)

```bash
cp "<SKILL_ROOT>/templates/build_docx.py" "<output_dir>/build_docx.py"
# Edit SLIDE_TITLES and confirm SPEAKER_NOTES is shared with build_pptx.py
cd "<output_dir>" && python3 build_docx.py
```

The DOCX is **Swiss-styled regardless of deck style** — that's a deliberate constraint: speaker notes are read at a podium, Swiss is the most legible.

### Step 6 · Verify and report

For SWISS: run `render_check.py` and confirm `slide NN: ok` on every line.
For MAGAZINE: open in browser via `open <output_dir>/index.html`.
For DOCX: open via `qlmanage -t -s 1200 -o /tmp/ql <output_dir>/<deck>_SpeakerNotes.docx` for a thumbnail, or just `open` the file.

Report to the user:

- Absolute path of each deliverable
- Slide count
- Validation summary (overflow count = 0)
- Which style and language were used
- Anything notable in the distillation (dropped slides, merged cases)

## Resource files

```
deck-builder/
├── SKILL.md                          ← this file
├── references/
│   ├── styles.md                     ← visual catalogue + when to use each
│   ├── language-modes.md             ← EN / ZH / bilingual rules
│   └── recipes.md                    ← detailed build recipes per (style × language)
└── templates/
    ├── build_pptx_en.py              ← Swiss EN-only seed
    ├── build_pptx_zh.py              ← Swiss ZH-only seed (PingFang + Noto Serif SC)
    ├── build_pptx_bi.py              ← Swiss bilingual stacked seed
    └── build_docx.py                 ← Swiss speaker-notes DOCX (any language)
```

**Load order:**

1. After Q1 + Q2 are answered, read `references/styles.md` to confirm the chosen style's quirks
2. Read `references/language-modes.md` for content rules in the chosen language
3. Read `references/recipes.md` for the specific (style × language) recipe
4. Copy the matching template

## Hard rules

1. **Never produce a screenshot-per-slide .pptx.** Magazine HTML cannot become an editable .pptx without losing typography. If the user picks Magazine and asks for editable .pptx — flag it and ask them to pick Swiss instead, or accept HTML for the Magazine look.
2. **Validate every Swiss build with `render_check.py`.** Zero overflow before reporting done.
3. **Speaker notes DOCX is always Swiss-styled.** Even if the deck is Magazine.
4. **Default output folder is `<source_dir>/ppt/`** — never write next to system files or in the skill folder itself.
5. **Magazine themes are not customisable.** Only the 5 presets in `guizang-ppt-skill/references/themes.md`.
6. **Swiss colours are not customisable.** Black + white + red. Inverting bright/dark is allowed; recolouring is not.

## Why a compound skill

Without it, every deck request triggers a 30-minute decision loop:
which skill, which theme, English or bilingual, notes separate or embedded, where to write,
which template to copy. With it: 4 questions, then build.

The skill also captures lessons from the May 2026 prenatal-genetic-counselling
session — bilingual content needs *its own* template variant (you can't just pass
empty strings to the bilingual helpers and expect clean spacing), and the speaker-notes
DOCX is much more useful in Swiss than in Magazine style. Those lessons are baked in.
