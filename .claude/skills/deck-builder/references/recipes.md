# Recipes — exact build steps per (style × language)

Six recipes for Swiss × {EN, ZH, BI} and five recipes for Magazine × {EN, ZH, BI}. Pick the row that matches the interview answers.

## Quick lookup

| Style | Language | Recipe |
|---|---|---|
| Swiss-Bright | EN | `recipe_swiss_en(invert=False)` |
| Swiss-Bright | ZH | `recipe_swiss_zh(invert=False)` |
| Swiss-Bright | BI | `recipe_swiss_bi(invert=False)` |
| Swiss-Dark | EN | `recipe_swiss_en(invert=True)` |
| Swiss-Dark | ZH | `recipe_swiss_zh(invert=True)` |
| Swiss-Dark | BI | `recipe_swiss_bi(invert=True)` |
| Magazine · Ink Classic | EN / ZH / BI | `recipe_mag('mono_default', lang)` |
| Magazine · Indigo Porcelain | EN / ZH / BI | `recipe_mag('indigo', lang)` |
| Magazine · Forest Ink | EN / ZH / BI | `recipe_mag('forest', lang)` |
| Magazine · Kraft Paper | EN / ZH / BI | `recipe_mag('kraft', lang)` |
| Magazine · Dune | EN / ZH / BI | `recipe_mag('dune', lang)` |

## Recipe SWISS (any language)

```
1. Copy template
   cp <SKILL_ROOT>/templates/build_pptx_<lang>.py <output_dir>/build_pptx.py

2. Fill SLIDE_FUNCTIONS — one function per distilled slide (~22-28 functions).
   Each function:
     - Calls new_slide(prs, invert=<bright_or_dark>)
     - Calls header(s, section, page, total=N)
     - Builds the body with kicker / h1 / para / bullets / lab / numbox / callout
     - Calls footer(s, left=DECK_TITLE, right=AUTHOR)

3. Fill SPEAKER_NOTES — a dict {page_num: str}, one entry per slide.
   The notes language follows Q4; if Q4 = same as deck, follow Q2.

4. Save and run:
   cd <output_dir> && python3 build_pptx.py

5. Validate:
   python3 ~/.claude/skills/editable-pptx-builder/scripts/render_check.py *.pptx
   Expect: every line "slide NN: ok".

6. If overflow:
   - Reduce image heights on flagged slides
   - Trim paragraph copy
   - Reduce font size on labels / captions
   Re-run. Repeat until clean.

7. If Q3 includes DOCX:
   cp <SKILL_ROOT>/templates/build_docx.py <output_dir>/
   cd <output_dir> && python3 build_docx.py
```

### Theme inversion rules

| Q1 | Default invert |
|---|---|
| Swiss-Bright | False for body slides; True for cover, takeaway, closing |
| Swiss-Dark | True for body slides; False for breakouts / divider variety |

If the user explicitly says "all bright" or "all dark", honour it — pass the same `invert` to every `new_slide` call.

## Recipe MAGAZINE (any language)

```
1. Copy template + assets:
   mkdir -p <output_dir>/images <output_dir>/assets
   cp ~/.claude/skills/guizang-ppt-skill/assets/template.html <output_dir>/index.html
   cp ~/.claude/skills/guizang-ppt-skill/assets/motion.min.js <output_dir>/assets/motion.min.js

2. Replace <title>:
   <title>{deck_title} · {author}</title>

3. Replace the :root theme block based on Q1 → see ~/.claude/skills/guizang-ppt-skill/references/themes.md.
   Each theme is a copy-paste block of --ink / --ink-rgb / --paper / --paper-rgb / --paper-tint / --ink-tint.

4. Plan the slide list with a rhythm table BEFORE writing HTML:
   slide 1  = hero dark  (cover)
   slide 2  = light      (objectives)
   slide 3  = hero light (Act I)
   ...
   No 3 consecutive same-theme slides.
   For 8+ slide decks, must include ≥1 hero light AND ≥1 hero dark.

5. For each slide, pick a layout from ~/.claude/skills/guizang-ppt-skill/references/layouts.md.
   Paste the layout's <section class="slide ..."> block at the <!-- SLIDES_HERE --> marker.
   Replace placeholder content. Keep ALL data-anim attributes.

6. Build content language per Q2:
   EN: all visible text in English
   ZH: replace all visible text with 简体中文; keep IBM Plex Mono for kickers (uppercase becomes mixed-case)
   BI: EN primary content + a ZH subtitle / annotation per element (often as a smaller second h-sub or extra .lead)

7. Validate rhythm:
   grep 'class="slide' <output_dir>/index.html
   Confirm: no 3-in-a-row of same theme

8. Open:
   open <output_dir>/index.html

9. If Q3 includes DOCX:
   cp <SKILL_ROOT>/templates/build_docx.py <output_dir>/
   # build_docx.py is Swiss-styled even though the deck is Magazine — by design.
   cd <output_dir> && python3 build_docx.py
```

## DOCX-only side trip

If Q3 = "embedded + separate DOCX" or "no notes" then DOCX is conditional:

- **Embedded + DOCX** → always run `build_docx.py`.
- **No notes** → skip both `SPEAKER_NOTES` population in the build script and the DOCX step.
- **Embedded only** → populate `SPEAKER_NOTES` but skip the DOCX step.

For Swiss decks, embedded notes go in the slide's `notes_slide.notes_text_frame`. For Magazine decks, embed notes as `data-notes="..."` attributes on each `<section class="slide">` — the template's JS doesn't render them by default, but they're queryable in the DOM and stay with the file.

## Where things land

After a successful run, the output folder contains:

```
<output_dir>/
├── build_pptx.py          (Swiss path) or index.html + assets/ (Magazine path)
├── <deck_slug>.pptx       (Swiss) or images/ (Magazine, with placeholder images)
├── build_docx.py          (if Q3 includes DOCX)
└── <deck_slug>_SpeakerNotes.docx  (if Q3 includes DOCX)
```

Report each absolute path back to the user. Done.

## Edge cases

| Situation | Handling |
|---|---|
| User picks Magazine + asks for editable .pptx | Stop. Explain the trade-off. Ask them to re-pick Q1 OR accept HTML. |
| Source has images | Swiss path: place them with `figure(s, x, y, w, h, path, ...)`. Magazine path: copy to `<output_dir>/images/` and reference relatively. |
| Source has 100+ slides | Distil aggressively — aim for 22-28 final slides. Tell the user how many were merged. |
| Source has zero distillable content | Use the outline already in conversation. If still nothing, stop and ask. |
| User wants 3 languages | Not supported. Pick the two most important — others can go in speaker notes. |
| User wants a custom theme colour | Stop. Show the 5 Magazine presets + 2 Swiss inversions. No custom colours. |
