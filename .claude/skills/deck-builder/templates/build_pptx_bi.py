"""
SEED TEMPLATE — Swiss-style PPTX, BILINGUAL (English primary + 中文 secondary stacked).

Copy this file into your deck's output folder, then:
  1. Set DECK_TITLE, AUTHOR, TOTAL
  2. Fill in one slide function per distilled slide; each helper takes (en, zh)
  3. Populate SPEAKER_NOTES dict (page_num → str, bilingual recommended)
  4. Wire the functions into main() in order
  5. Run:  python3 build_pptx.py
  6. Validate: python3 ~/.claude/skills/editable-pptx-builder/scripts/render_check.py *.pptx

This template uses swisslib's built-in bilingual helpers directly — they are
already designed for EN-line-over-中文-line stacking with the correct font fallbacks.
"""
import sys
sys.path.insert(0, "/Users/nathancheng/.claude/skills/editable-pptx-builder/scripts")

# Use swisslib's helpers directly — they already handle bilingual stacking.
from swisslib import (
    new_presentation, new_slide,
    textbox, rect, fg, zhc, est_lines,
    header, footer,
    kicker, h1, para, bullets, lab, numbox, callout, figure, image_contain,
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


# ============ Slide functions (EDIT — every helper takes EN + 中文) ============

def slide_cover(prs):
    s = new_slide(prs, invert=True)
    header(s, True, "Section · Date", "章节 · 日期", page=1, total=TOTAL)
    CFG, CZH = fg(True), zhc(True)
    kicker(s, MX, 1.55, 11, "Subtitle hint", "副标题提示", True)
    textbox(s, MX, 1.92, 12, 1.4,
            [{"runs": [{"t": "Big Title Here", "sz": 58, "b": True, "c": CFG}], "line": 1.0}])
    rect(s, MX, 3.25, 3.6, 0.07, RED)
    textbox(s, MX, 3.50, 12, 0.9,
            [{"runs": [{"t": "Subtitle line one", "sz": 26, "b": True, "c": CFG}], "line": 1.1}])
    textbox(s, MX, 4.30, 12, 0.6,
            [{"runs": [{"t": "中文副标题第一行", "sz": 22, "b": True, "c": CFG, "zh": True}],
              "line": 1.15}])
    textbox(s, MX, 5.10, 12, 0.5,
            [{"runs": [{"t": "An optional descriptive sentence.", "sz": 15, "c": CFG}]}])
    textbox(s, MX, 5.45, 12, 0.5,
            [{"runs": [{"t": "可选的描述性句子。", "sz": 12, "c": CZH, "zh": True}]}])
    textbox(s, MX, 6.05, 12, 0.7, [
        {"runs": [{"t": "AUTHOR — ORG", "sz": 10, "b": True, "c": CFG, "spc": 1.0}]},
        {"runs": [{"t": "作者 — 机构", "sz": 11, "c": CFG, "zh": True}], "sb": 4},
    ])
    footer(s, True, left=DECK_TITLE, right="Location · Date")


def slide_two_col(prs):
    s = new_slide(prs, invert=False)
    header(s, False, "Section name", "章节名称", 2, TOTAL)
    y = kicker(s, MX, Y_TOP, 11, "Kicker label", "栏目标签", False)
    y = h1(s, MX, y, 11, "Big headline.", "大标题。", False)
    gy = y + 0.34
    xa, wa = gspan(1, 7); xb, wb = gspan(7, 13)
    ya = lab(s, xa, gy, wa, "Left column", "左栏", False)
    bullets(s, xa, ya, wa, [
        ("First point.", "第一点。"),
        ("Second point.", "第二点。"),
        ("Third point.", "第三点。"),
    ], False)
    yb = lab(s, xb, gy, wb, "Right column", "右栏", False)
    callout(s, xb, yb + 0.05, wb,
            "Pull-quote that summarises the right column.",
            "右栏的引用句,概括要点。",
            "Source · 出处", False)
    footer(s, False, left=DECK_TITLE, right=AUTHOR)


def slide_num4(prs):
    s = new_slide(prs, invert=False)
    header(s, False, "Section name", "章节名称", 3, TOTAL)
    y = kicker(s, MX, Y_TOP, 11, "Four cards", "四个卡片", False)
    y = h1(s, MX, y, 11, "One headline.", "一个标题。", False)
    ny = y + 0.40
    cols = [gspan(1, 4), gspan(4, 7), gspan(7, 10), gspan(10, 13)]
    data = [
        ("01", "Card one", "卡片一", "Description.", "描述。"),
        ("02", "Card two", "卡片二", "Description.", "描述。"),
        ("03", "Card three", "卡片三", "Description.", "描述。"),
        ("04", "Card four", "卡片四", "Description.", "描述。"),
    ]
    for (cx, cw), d in zip(cols, data):
        numbox(s, cx, ny, cw, *d, inv=False)
    footer(s, False, left=DECK_TITLE, right=AUTHOR)


def slide_close(prs):
    s = new_slide(prs, invert=True)
    header(s, True, "Closing · Q & A", "结束 · 答问", TOTAL, TOTAL)
    CFG, CZH = fg(True), zhc(True)
    kicker(s, MX, 1.40, 12, "The closing", "结语", True)
    textbox(s, MX, 1.78, 13, 1.4,
            [{"runs": [{"t": "Closing line in English.", "sz": 50, "b": True, "c": CFG}],
              "line": 1.04}])
    textbox(s, MX, 2.62, 13, 1.4,
            [{"runs": [{"t": "中文结尾句子。", "sz": 36, "b": True, "c": CFG, "zh": True}],
              "line": 1.20}])
    rect(s, MX, 4.30, 4.8, 0.07, RED)
    textbox(s, MX, 4.60, 13, 0.5, [
        {"runs": [{"t": "CLEAR  ·  CALM  ·  CONFIDENT",
                   "sz": 11, "b": True, "c": CFG, "spc": 1.2}]}])
    textbox(s, MX, 5.00, 13, 0.5, [
        {"runs": [{"t": "清晰 · 沉稳 · 自信", "sz": 11, "c": CFG, "zh": True}]}])
    textbox(s, MX, 6.20, 13, 0.7, [
        {"runs": [{"t": "AUTHOR  —  EMAIL", "sz": 10, "b": True, "c": CFG, "spc": 1.0}]},
        {"runs": [{"t": "作者 — 机构", "sz": 11, "c": CFG, "zh": True}], "sb": 4},
    ])
    footer(s, True, left="Thank you — Q & A", right="Location · Date")


# ============ Speaker notes (EDIT — page_num → str, can be EN, ZH or mixed) ============
SPEAKER_NOTES = {
    1:  "Cover · welcome and self-introduction.\n"
        "封面 · 欢迎与自我介绍。",
    2:  "Section 1 · talking points.\n"
        "第一章 · 谈话要点。",
    TOTAL: "Closing · final line and thank-you.\n"
           "结束 · 收尾句与致谢。",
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
            # Mixed-language notes — PingFang SC handles Latin too.
            run.font.name = "PingFang SC"


def main():
    prs = new_presentation()
    slide_cover(prs)
    slide_two_col(prs)
    slide_num4(prs)
    # … add more slides
    slide_close(prs)
    add_notes(prs)
    out = "deck.pptx"
    prs.save(out)
    print(f"Saved: {out}")
    print(f"Slides: {len(prs.slides)}")


if __name__ == "__main__":
    main()
