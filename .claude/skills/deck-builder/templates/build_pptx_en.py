"""
SEED TEMPLATE — Swiss-style PPTX, ENGLISH ONLY.

Copy this file into your deck's output folder, then:
  1. Set DECK_TITLE, AUTHOR, TOTAL
  2. Fill in one slide function per distilled slide
  3. Populate SPEAKER_NOTES dict (page_num → str). Leave empty {} if no notes.
  4. Wire the functions into main() in order
  5. Run:  python3 build_pptx.py
  6. Validate: python3 ~/.claude/skills/editable-pptx-builder/scripts/render_check.py *.pptx

The EN-only helpers below mirror swisslib's API but skip the secondary-language row.
For bilingual decks use build_pptx_bi.py. For Chinese-only use build_pptx_zh.py.
"""
import sys
sys.path.insert(0, "/Users/nathancheng/.claude/skills/editable-pptx-builder/scripts")

from swisslib import (
    new_presentation, new_slide,
    textbox, rect, fg, est_lines,
    MX, Y_TOP, Y_BOT, CONTENT_W, SW, SH, gx, gspan,
    BLACK, WHITE, RED, GREY,
)
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

# ============ Deck metadata (EDIT) ============
DECK_TITLE = "Your Deck Title"
AUTHOR     = "Your Name · Your Org"
TOTAL      = 26
LAT        = "Helvetica Neue"


# ============ EN-only component helpers ============
def header(s, en_section, page, total=None, inv=False):
    total = total or TOTAL
    textbox(s, MX, 0.34, 9.6, 0.30, [{"runs": [
        {"t": en_section.upper(), "sz": 8, "b": True, "c": fg(inv), "spc": 0.8},
    ]}])
    textbox(s, SW - MX - 2.6, 0.34, 2.6, 0.30, [{"runs": [
        {"t": f"{page:02d}", "sz": 8, "b": True, "c": RED},
        {"t": f" / {total}", "sz": 8, "b": True, "c": fg(inv)},
    ], "align": PP_ALIGN.RIGHT}])
    rect(s, MX, 0.70, CONTENT_W, 0.022, fg(inv))


def footer(s, left="", right="", inv=False):
    rect(s, MX, 6.78, CONTENT_W, 0.022, fg(inv))
    if left:
        textbox(s, MX, 6.86, 8.5, 0.3, [{"runs": [
            {"t": left.upper(), "sz": 8, "b": True, "c": fg(inv), "spc": 0.7}]}])
    if right:
        textbox(s, SW - MX - 3.5, 6.86, 3.5, 0.3, [{"runs": [
            {"t": right.upper(), "sz": 8, "b": True, "c": fg(inv), "spc": 0.7}],
            "align": PP_ALIGN.RIGHT}])


def kicker(s, x, y, w, en, inv=False):
    textbox(s, x, y, w, 0.30, [{"runs": [
        {"t": en.upper(), "sz": 9.5, "b": True, "c": RED, "spc": 1.4},
    ]}])
    return y + 0.32


def h1(s, x, y, w, en, inv=False, en_sz=30):
    el = est_lines(en, w, en_sz)
    eh = el * en_sz * 1.06 / 72
    textbox(s, x, y, w, eh + 0.10,
            [{"runs": [{"t": en, "sz": en_sz, "b": True, "c": fg(inv)}], "line": 1.04}])
    return y + eh + 0.06


def para(s, x, y, w, en, inv=False, lead=False, sz=None):
    en_sz = sz if sz else (15 if lead else 12)
    el = est_lines(en, w, en_sz)
    h = el * en_sz * 1.45 / 72 + 0.10
    textbox(s, x, y, w, h + 0.1, [
        {"runs": [{"t": en, "sz": en_sz, "c": fg(inv)}], "line": 1.42},
    ])
    return y + h


def bullets(s, x, y, w, items, inv=False, sz=12):
    cy = y
    for en in items:
        el = est_lines(en, w - 0.28, sz)
        ih = el * sz * 1.36 / 72 + 0.06
        rect(s, x, cy + 0.06, 0.105, 0.105, RED)
        textbox(s, x + 0.28, cy, w - 0.28, ih + 0.1, [
            {"runs": [{"t": en, "sz": sz, "c": fg(inv)}], "line": 1.36},
        ])
        cy += ih + 0.12
    return cy


def lab(s, x, y, w, en, inv=False):
    rect(s, x, y, w, 0.032, fg(inv))
    textbox(s, x, y + 0.10, w, 0.32, [{"runs": [
        {"t": en.upper(), "sz": 11.5, "b": True, "c": fg(inv), "spc": 1.0},
    ]}])
    return y + 0.50


def numbox(s, x, y, w, n, t_en, d_en="", inv=False):
    rect(s, x, y, w, 0.026, fg(inv))
    textbox(s, x, y + 0.08, w, 0.34,
            [{"runs": [{"t": n, "sz": 20, "b": True, "c": RED}]}])
    textbox(s, x, y + 0.54, w, 0.7, [
        {"runs": [{"t": t_en, "sz": 14, "b": True, "c": fg(inv)}], "line": 1.18},
    ])
    if d_en:
        dy = y + 0.54 + (est_lines(t_en, w, 14) * 14 * 1.18) / 72 + 0.14
        textbox(s, x, dy, w, 1.6, [
            {"runs": [{"t": d_en, "sz": 10.5, "c": fg(inv)}], "line": 1.42},
        ])


def callout(s, x, y, w, en, src, inv=False):
    el = est_lines(en, w - 0.22, 12.5)
    h = el * 12.5 * 1.42 / 72 + 0.32
    rect(s, x, y, 0.045, h, RED)
    textbox(s, x + 0.22, y, w - 0.22, h + 0.1, [
        {"runs": [{"t": en, "sz": 12.5, "b": True, "c": fg(inv)}], "line": 1.40},
        {"runs": [{"t": src.upper(), "sz": 8, "b": True, "c": RED, "spc": 1.0}], "sb": 6},
    ])
    return y + h


# ============ Slide functions (EDIT — one per slide) ============

def slide_cover(prs):
    s = new_slide(prs, invert=True)               # cover usually dark for Swiss-Bright deck
    header(s, "SECTION · DATE", 1)
    CFG = fg(True)
    kicker(s, MX, 1.55, 11, "Subtitle hint")
    textbox(s, MX, 1.92, 12, 1.4,
            [{"runs": [{"t": "Big Title Here", "sz": 58, "b": True, "c": CFG}], "line": 1.0}])
    rect(s, MX, 3.25, 3.6, 0.07, RED)
    textbox(s, MX, 3.50, 12, 0.9,
            [{"runs": [{"t": "Subtitle line one", "sz": 26, "b": True, "c": CFG}], "line": 1.1}])
    textbox(s, MX, 4.55, 12, 0.5,
            [{"runs": [{"t": "An optional descriptive sentence.", "sz": 16, "c": CFG}]}])
    textbox(s, MX, 5.95, 12, 0.7, [
        {"runs": [{"t": "AUTHOR — ORG", "sz": 10, "b": True, "c": CFG, "spc": 1.0}]},
        {"runs": [{"t": "Credentials or affiliations", "sz": 11, "c": CFG}], "sb": 4},
    ])
    footer(s, left=DECK_TITLE, right="Location · Date", inv=True)


def slide_two_col(prs):
    s = new_slide(prs, invert=False)
    header(s, "Section name", 2)
    y = kicker(s, MX, Y_TOP, 11, "Kicker label")
    y = h1(s, MX, y, 11, "Big headline.")
    gy = y + 0.30
    xa, wa = gspan(1, 7); xb, wb = gspan(7, 13)
    ya = lab(s, xa, gy, wa, "Left column")
    bullets(s, xa, ya, wa, [
        "First point.",
        "Second point.",
        "Third point.",
    ])
    yb = lab(s, xb, gy, wb, "Right column")
    callout(s, xb, yb + 0.05, wb,
            "A pull-quote that summarises the right column.",
            "Source / Citation")
    footer(s, left=DECK_TITLE, right=AUTHOR)


def slide_num4(prs):
    s = new_slide(prs, invert=False)
    header(s, "Section name", 3)
    y = kicker(s, MX, Y_TOP, 11, "Four cards")
    y = h1(s, MX, y, 11, "One headline.")
    ny = y + 0.50
    cols = [gspan(1, 4), gspan(4, 7), gspan(7, 10), gspan(10, 13)]
    data = [
        ("01", "Card one", "Description of card one."),
        ("02", "Card two", "Description of card two."),
        ("03", "Card three", "Description of card three."),
        ("04", "Card four", "Description of card four."),
    ]
    for (cx, cw), d in zip(cols, data):
        numbox(s, cx, ny, cw, *d)
    footer(s, left=DECK_TITLE, right=AUTHOR)


# … add more slide functions here. Aim for 22-28 slides total.


def slide_close(prs):
    s = new_slide(prs, invert=True)
    header(s, "Closing · Q & A", TOTAL, inv=True)
    CFG = fg(True)
    kicker(s, MX, 1.40, 12, "The closing")
    textbox(s, MX, 1.78, 13, 1.4,
            [{"runs": [{"t": "A closing line you want", "sz": 52, "b": True, "c": CFG}],
              "line": 1.04}])
    textbox(s, MX, 2.55, 13, 1.4,
            [{"runs": [{"t": "to read out loud.", "sz": 52, "b": True, "c": CFG}],
              "line": 1.04}])
    rect(s, MX, 3.95, 4.8, 0.07, RED)
    textbox(s, MX, 4.25, 13, 0.5,
            [{"runs": [{"t": "Three short adjectives.", "sz": 20, "b": True, "c": CFG}]}])
    textbox(s, MX, 5.40, 13, 0.5,
            [{"runs": [{"t": "Thank-you line plus contact details.", "sz": 13, "c": CFG}]}])
    footer(s, left="Thank you — Q & A", right="Location · Date", inv=True)


# ============ Speaker notes (EDIT — page_num → str) ============
SPEAKER_NOTES = {
    1:  "Cover · welcome and self-introduction.",
    2:  "Section 1 · talking points.",
    3:  "Section 2 · talking points.",
    # … fill in for each slide
    TOTAL: "Closing · final line and thank-you.",
}


def add_notes(prs):
    for i, slide in enumerate(prs.slides, start=1):
        text = SPEAKER_NOTES.get(i, "")
        if not text:
            continue
        tf = slide.notes_slide.notes_text_frame
        tf.text = ""
        first = True
        for para_text in text.split("\n"):
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            run = p.add_run()
            run.text = para_text
            run.font.size = Pt(11)
            run.font.name = LAT


def main():
    prs = new_presentation()
    slide_cover(prs)
    slide_two_col(prs)
    slide_num4(prs)
    # … add more slides here
    slide_close(prs)
    add_notes(prs)
    out = "deck.pptx"  # rename to <deck_slug>.pptx in the output folder
    prs.save(out)
    print(f"Saved: {out}")
    print(f"Slides: {len(prs.slides)}")


if __name__ == "__main__":
    main()
