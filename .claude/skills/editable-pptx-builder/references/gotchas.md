# Gotchas

Issues that took real time to debug during the first build of this library. Read
this when something looks wrong.

---

## 1. Hardcoded colour trap (theme-flip bug)

**Symptom:** A slide originally designed for a dark background is flipped to light,
and the headline disappears — white text on white background.

**Cause:** A run was constructed with `"c": WHITE` directly instead of `"c": fg(invert)`.
When the slide's `invert` flag changes, those runs don't follow.

**Fix:** Always use `fg(invert)` and `zhc(invert)`. If the slide hand-places text
(e.g., COVER, CLOSE), capture `CFG, CZH = fg(invert), zhc(invert)` once and use the
locals — that way a later theme change in one place propagates.

**Grep your build script for** `"c": WHITE` and `"c": BLACK` to catch this.

---

## 2. PIL can't open PingFang.ttc

**Symptom:** `render_check.py` errors out with `cannot open resource` for PingFang.

**Cause:** Pillow has trouble with some `.ttc` font collection files on macOS,
including `PingFang.ttc`. It's not a path / install issue.

**Fix:** `render_check.py` already uses `STHeiti Medium.ttc` as a stand-in for
PingFang in the validation render. The visual approximation is close enough to spot
overflow and layout problems. The saved `.pptx` itself still declares PingFang SC,
which PowerPoint and Keynote render correctly natively — the substitution only
affects MY validation render.

If you need a closer PingFang preview, use `qlmanage -t -s 1400 -o /tmp/ql foo.pptx`
to generate a QuickLook thumbnail of slide 1 with the real PowerPoint renderer (no
Automation-permission needed).

---

## 3. macOS Automation-permission wall (Keynote / PowerPoint)

**Symptom:** AppleScript trying to drive Keynote or PowerPoint headlessly (e.g. to
export a PDF) hangs and times out, even with `with timeout of 600 seconds`. Tries
return error `(-1712) AppleEvent timed out.`

**Cause:** First-time AppleEvent control needs Automation permission via a system
prompt. Headless contexts (Claude Code, background scripts) can't click that prompt.

**Fix:** Don't depend on AppleScript automation for validation. Use:
- `scripts/render_check.py` — PIL re-render of every slide (the workhorse validator)
- `qlmanage -t -s 1400 -o /tmp/ql output.pptx` — QuickLook thumbnail of slide 1
  (no Automation prompt because QuickLook is a system service)

If you really need a multi-page native PDF render, open Keynote / PowerPoint
manually from Finder and let the user grant the Automation prompt once, then retry.

---

## 4. `image_contain` letterboxing on ultra-wide images

**Symptom:** A panoramic montage (aspect ratio ~3.2 or wider) placed full-width
shows as a small image floating in a huge grey panel.

**Cause:** The figure box is the slide width (~12.2") but the image's contained
height is small, so the contain-fit leaves bare panel on left/right of the image.

**Fix:** Constrain the figure's width so the box matches the image's aspect ratio
within a comfortable height:

```python
from PIL import Image
iw, ih = Image.open(img).size
box_h = 2.95
box_w = min(CONTENT_W, box_h * (iw / ih) + 0.4)
figure(s, MX + (CONTENT_W - box_w) / 2, y, box_w, box_h, img, …)
```

This is the WIDE layout pattern. See `layouts.md`.

---

## 5. CJK text in mixed-script runs uses the wrong font

**Symptom:** A run mixes English and Chinese (e.g. "Section · 章节") — the Chinese
characters render in a fallback font that looks wrong.

**Cause:** OOXML run properties only set `<a:latin>` by default. PowerPoint needs
`<a:ea>` (East Asian) to know which font to use for CJK glyphs.

**Fix:** Pass `zh=True` on the run — `swisslib._runfonts()` sets both `a:latin` AND
`a:ea` to the CJK font (`PingFang SC`). For mixed-script runs, split into two runs
in the same paragraph: one English with `zh=False`, one CJK with `zh=True`. The
helper `kicker()`, `lab()`, `header()` etc. already do this.

---

## 6. Text overflow under load

**Symptom:** `render_check.py` flags `OVERFLOW` on a slide whose content seemed to
fit during typing.

**Cause:** The bilingual stacking nearly doubles vertical space per item, and
viewport-narrow ratios (e.g. very wide-but-short displays) tighten things further.

**Fix:** When `render_check.py` flags overflow:

- Reduce image heights by 0.3–0.5 in (e.g. `img_h=2.6` instead of `2.95`)
- Trim paragraph copy — try a tighter translation
- Drop `bullets` font sizes by 1–2 pt if you have many items
- Reduce row gap between numbox rows from `1.95` to `1.8`

**Prevention:** budget vertical space mentally before writing the slide. Available
content height ≈ `Y_BOT - Y_TOP ≈ 5.65"`. Headline + lead consumes ~1.5". A
bilingual numbox row is ~1.6". Two image rows with captions ~6". Don't try to fit
both numboxes AND large images on the same slide.

---

## 7. The "screenshot per slide" temptation

When converting an HTML deck, the fastest path is to render each slide to PNG and
paste one image per slide into a `.pptx`. The result *looks* identical to the HTML
but is **not editable** — the user can't change text, fix typos, move shapes, or
re-style.

That's not what this skill produces. Every text element is a real text box. Every
rule is a real rectangle. Every image is positioned and sized as a real picture
shape. Slower to build, but the user can actually use the file in PowerPoint /
Keynote.

If the user genuinely wants screenshots-in-a-deck (e.g., for an archive), that's
a 10-line script that doesn't need this skill.

---

## 8. `cns lymphomas` example: lessons baked in

The example build is `examples/cns_lymphomas_build.py`. A few things that file
gets right that took iteration:

- **The `ALL_LIGHT` flag pattern.** A module-level toggle that forces every slide
  light (overrides per-slide `invert` to `False`). Useful when the user wants a
  light-only variant of an alternating-theme deck.
- **Per-slide image heights.** The 2-image text slides (Cases 5, 7, 9, 20) use
  shorter heights (~2.6–3.0) because the body paragraph is long. The IMG2_BIG
  slides (19, 22) use ~3.7 because there's no body.
- **The wide-montage width-cap.** Cases 2, 3, 6 use the `box_w = min(CONTENT_W,
  box_h * ar + 0.4)` pattern to avoid the letterbox problem.
- **The Needle slide** (slide 23) is a custom layout — text-bullets in left 7
  columns, portrait image in right 5 columns, ultra-wide strip image full-width
  below. Worth studying as a "compose two patterns together" example.
