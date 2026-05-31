"""
swisslib — building blocks for editable PowerPoint decks in Swiss International
Typographic style.

Conventions
-----------
- All coordinates are in INCHES. The slide is 13.333 × 7.5 in (16:9).
- All component helpers take a slide + coordinates and return the bottom `y`,
  so blocks can be stacked vertically by passing one helper's return into the
  next helper's `y`.
- Light vs dark theme is per-slide via the `invert` parameter. White slide =
  `invert=False`, black slide = `invert=True`.
- For text/panel colours, use `fg(invert)` / `zhc(invert)` / `panel(invert)`.
  NEVER hardcode WHITE or BLACK in run colours — that breaks if the slide flips
  theme later.
- For East-Asian text, set `zh=True` on the run. The helper sets both `a:latin`
  AND `a:ea` typefaces so PowerPoint uses the CJK font for CJK glyphs even when
  a run mixes scripts.

See SKILL.md for the workflow and references/layouts.md for layout patterns.
"""
import math
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from PIL import Image

# ============ geometry (inches) ============
SW, SH = 13.333, 7.5
MX = 0.55                                # left/right margin
G = 0.16                                 # column gutter
CONTENT_W = SW - 2 * MX
COL_W = (CONTENT_W - 11 * G) / 12
TRACK = COL_W + G
Y_TOP = 1.02                             # default content top (below header rule)
Y_BOT = 6.66                             # default content bottom (above footer rule)


def gx(a):
    """x position of grid line `a` (1..13)."""
    return MX + (a - 1) * TRACK


def gspan(a, b):
    """(x, width) of a block spanning columns from line `a` to line `b` (CSS-grid style)."""
    return gx(a), (b - a) * TRACK - G


# ============ palette ============
BLACK = RGBColor(0, 0, 0)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RED   = RGBColor(0xE3, 0x00, 0x0F)
GREY  = RGBColor(0x7C, 0x7C, 0x7C)
ZH_W  = RGBColor(0x26, 0x26, 0x26)       # CJK body on white slide
ZH_B  = RGBColor(0xCF, 0xCF, 0xCF)       # CJK body on black slide
LAT = "Helvetica Neue"
ZH  = "PingFang SC"


def fg(inv):    return WHITE if inv else BLACK
def zhc(inv):   return ZH_B if inv else ZH_W
def panel(inv): return RGBColor(0x17, 0x17, 0x17) if inv else RGBColor(0xED, 0xED, 0xED)


# ============ low-level shape / text ============
def rect(s, x, y, w, h, fill):
    """Filled rectangle with no border and no shadow (the Swiss hairline / red square)."""
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = fill
    sh.line.fill.background()
    sh.shadow.inherit = False
    return sh


def _runfonts(run, zh=False):
    """Set both `latin` AND `ea` typefaces so CJK glyphs use the CJK font."""
    rPr = run._r.get_or_add_rPr()
    run.font.name = ZH if zh else LAT
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {}); rPr.append(el)
        el.set("typeface", ZH if zh else LAT)


def _spc(run, pts):
    """Character spacing in points. Swiss uses ~0.6–1.3pt on uppercase meta runs."""
    run._r.get_or_add_rPr().set("spc", str(int(pts * 100)))


def textbox(s, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP):
    """
    Lowest-level text helper. `paras` is a list of paragraph dicts:

        [{"runs": [{"t": str, "sz": pt, "b"?: bool, "c"?: RGBColor,
                    "zh"?: bool, "spc"?: pt}, ...],
          "line"?: float, "sb"?: pt, "sa"?: pt, "align"?: PP_ALIGN}, ...]

    Used by the higher-level helpers below. Most code calls those instead.
    """
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = para.get("align", PP_ALIGN.LEFT)
        if para.get("line"):           p.line_spacing = para["line"]
        if para.get("sb") is not None: p.space_before = Pt(para["sb"])
        p.space_after = Pt(para.get("sa", 0))
        for run in para["runs"]:
            r = p.add_run(); r.text = run["t"]
            f = r.font
            f.size = Pt(run["sz"]); f.bold = run.get("b", False)
            f.color.rgb = run.get("c", BLACK)
            _runfonts(r, run.get("zh", False))
            if run.get("spc"): _spc(r, run["spc"])
    return tb


def est_lines(text, w, sz, zh=False):
    """Rough line-count estimate for `text` of `sz` pt rendered in a `w`-inch box.
    Used by the stacking helpers to size text boxes; conservative but not exact."""
    if not text: return 0
    cpl = (w * 72) / (sz * 1.04) if zh else (w * 72) / (sz * 0.52)
    return max(1, math.ceil(len(text) / max(cpl, 1)))


def image_contain(s, path, x, y, w, h, inv):
    """Place an image with `object-fit: contain` into the box (x,y,w,h). Adds a
    backing panel rectangle so contain-letterbox edges aren't bare slide background."""
    rect(s, x, y, w, h, panel(inv))
    iw, ih = Image.open(path).size
    ar = iw / ih
    if ar > w / h: dw, dh = w, w / ar
    else:          dw, dh = h * ar, h
    s.shapes.add_picture(
        path,
        Inches(x + (w - dw) / 2),
        Inches(y + (h - dh) / 2),
        Inches(dw), Inches(dh),
    )


# ============ component helpers (each returns the bottom y) ============
def kicker(s, x, y, w, en, zh, inv):
    """Red kicker line — uppercase EN + secondary-language label. Use above a headline."""
    textbox(s, x, y, w, 0.28, [{"runs": [
        {"t": en.upper(), "sz": 9, "b": True, "c": RED, "spc": 1.3},
        {"t": "   " + zh, "sz": 10, "b": True, "c": RED, "zh": True},
    ]}])
    return y + 0.30


def h1(s, x, y, w, en, zh, inv, en_sz=29, zh_sz=18):
    """Big headline — EN over secondary-language. Returns the bottom y."""
    el = est_lines(en, w, en_sz)
    eh = el * en_sz * 1.06 / 72
    textbox(s, x, y, w, eh + 0.05,
            [{"runs": [{"t": en, "sz": en_sz, "b": True, "c": fg(inv)}], "line": 1.04}])
    zy = y + eh + 0.04
    zh_h = zh_sz * 1.3 / 72
    textbox(s, x, zy, w, zh_h + 0.05,
            [{"runs": [{"t": zh, "sz": zh_sz, "b": True, "c": fg(inv), "zh": True}], "line": 1.2}])
    return zy + zh_h + 0.04


def para(s, x, y, w, en, zh, inv, lead=False):
    """A paragraph: EN line above its secondary-language line, in one editable text box."""
    en_sz, zh_sz = (15, 12.5) if lead else (12, 11)
    el = est_lines(en, w, en_sz); zl = est_lines(zh, w, zh_sz, zh=True)
    h = el * en_sz * 1.42 / 72 + zl * zh_sz * 1.6 / 72 + 0.10
    textbox(s, x, y, w, h + 0.1, [
        {"runs": [{"t": en, "sz": en_sz, "c": fg(inv)}], "line": 1.42},
        {"runs": [{"t": zh, "sz": zh_sz, "c": zhc(inv), "zh": True}], "line": 1.58, "sb": 3},
    ])
    return y + h


def bullets(s, x, y, w, items, inv, en_sz=12, zh_sz=10.5):
    """Bilingual bulleted list. `items = [(en, zh), ...]`. Red square markers."""
    cy = y
    for en, zh in items:
        el = est_lines(en, w - 0.28, en_sz); zl = est_lines(zh, w - 0.28, zh_sz, zh=True)
        ih = el * en_sz * 1.36 / 72 + zl * zh_sz * 1.5 / 72 + 0.07
        rect(s, x, cy + 0.045, 0.105, 0.105, RED)
        textbox(s, x + 0.28, cy, w - 0.28, ih + 0.1, [
            {"runs": [{"t": en, "sz": en_sz, "b": True, "c": fg(inv)}], "line": 1.32},
            {"runs": [{"t": zh, "sz": zh_sz, "c": zhc(inv), "zh": True}], "line": 1.46, "sb": 2},
        ])
        cy += ih + 0.155
    return cy


def lab(s, x, y, w, en, zh, inv):
    """Section / group label with a 3-pt top rule. Use above a column of bullets."""
    rect(s, x, y, w, 0.032, fg(inv))
    textbox(s, x, y + 0.08, w, 0.32, [{"runs": [
        {"t": en.upper(), "sz": 12, "b": True, "c": fg(inv), "spc": 0.6},
        {"t": "  " + zh, "sz": 12, "b": True, "c": fg(inv), "zh": True},
    ]}])
    return y + 0.46


def numbox(s, x, y, w, n, t_en, t_zh, d_en="", d_zh="", inv=False):
    """Numbered card: top hairline + big red number + bilingual title + optional description.
    Use in 1×3, 1×4, 2×2 or 3×2 grids."""
    rect(s, x, y, w, 0.026, fg(inv))
    textbox(s, x, y + 0.07, w, 0.34,
            [{"runs": [{"t": n, "sz": 18, "b": True, "c": RED}]}])
    textbox(s, x, y + 0.46, w, 0.7, [
        {"runs": [{"t": t_en, "sz": 13, "b": True, "c": fg(inv)}], "line": 1.12},
        {"runs": [{"t": t_zh, "sz": 11, "b": True, "c": fg(inv), "zh": True}], "line": 1.25, "sb": 1},
    ])
    if d_en:
        dy = y + 0.46 + (est_lines(t_en, w, 13) * 13 * 1.12 + 11 * 1.25) / 72 + 0.12
        textbox(s, x, dy, w, 1.2, [
            {"runs": [{"t": d_en, "sz": 10, "c": fg(inv)}], "line": 1.4},
            {"runs": [{"t": d_zh, "sz": 9, "c": zhc(inv), "zh": True}], "line": 1.5, "sb": 2},
        ])


def callout(s, x, y, w, en, zh, src, inv):
    """A pull-quote block with a red vertical bar at the left."""
    el = est_lines(en, w - 0.2, 12); zl = est_lines(zh, w - 0.2, 10.5, zh=True)
    h = el * 12 * 1.4 / 72 + zl * 10.5 * 1.6 / 72 + 0.34
    rect(s, x, y, 0.045, h, RED)
    textbox(s, x + 0.2, y, w - 0.2, h + 0.1, [
        {"runs": [{"t": en, "sz": 12, "b": True, "c": fg(inv)}], "line": 1.38},
        {"runs": [{"t": zh, "sz": 10.5, "c": zhc(inv), "zh": True}], "line": 1.58, "sb": 3},
        {"runs": [{"t": src.upper(), "sz": 8, "b": True, "c": RED, "spc": 1.0}], "sb": 6},
    ])
    return y + h


def figure(s, x, y, w, h, img, cap_en, cap_zh, inv):
    """Place a contain-fit image with a bilingual caption underneath."""
    image_contain(s, img, x, y, w, h, inv)
    textbox(s, x, y + h + 0.05, w, 0.42, [
        {"runs": [{"t": cap_en.upper(), "sz": 8, "b": True, "c": GREY, "spc": 1.0}]},
        {"runs": [{"t": cap_zh, "sz": 9, "c": GREY, "zh": True}], "sb": 1},
    ])


# ============ chrome ============
def header(s, inv, sec_en, sec_zh, page, total=25):
    """Top running header: section label (left, uppercase EN + secondary), page count
    (right, page-number in RED), and a hairline rule under it."""
    textbox(s, MX, 0.34, 9.6, 0.30, [{"runs": [
        {"t": sec_en.upper(), "sz": 8, "b": True, "c": fg(inv), "spc": 0.8},
        {"t": "   " + sec_zh, "sz": 8, "c": fg(inv), "zh": True},
    ]}])
    textbox(s, SW - MX - 2.6, 0.34, 2.6, 0.30, [{"runs": [
        {"t": f"{page:02d}", "sz": 8, "b": True, "c": RED},
        {"t": f" / {total}", "sz": 8, "b": True, "c": fg(inv)},
    ], "align": PP_ALIGN.RIGHT}])
    rect(s, MX, 0.70, CONTENT_W, 0.022, fg(inv))


def footer(s, inv, left="", right=""):
    """Bottom hairline + running foot. `left` and `right` are uppercased automatically."""
    rect(s, MX, 6.78, CONTENT_W, 0.022, fg(inv))
    if left:
        textbox(s, MX, 6.86, 8.5, 0.3, [{"runs": [
            {"t": left.upper(), "sz": 8, "b": True, "c": fg(inv), "spc": 0.7}]}])
    if right:
        textbox(s, SW - MX - 3.5, 6.86, 3.5, 0.3, [{"runs": [
            {"t": right.upper(), "sz": 8, "b": True, "c": fg(inv), "spc": 0.7}],
            "align": PP_ALIGN.RIGHT}])


# ============ presentation + slide constructors ============
def new_presentation():
    """Create a 16:9 (13.333 × 7.5 in) PowerPoint presentation."""
    prs = Presentation()
    prs.slide_width = Inches(SW)
    prs.slide_height = Inches(SH)
    return prs


def new_slide(prs, invert=False):
    """Add a blank slide with the appropriate background colour."""
    blank = prs.slide_layouts[6]
    s = prs.slides.add_slide(blank)
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = BLACK if invert else WHITE
    return s
