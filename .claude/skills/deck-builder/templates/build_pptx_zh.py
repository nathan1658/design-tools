"""
SEED TEMPLATE — Swiss-style PPTX, CHINESE ONLY (简体中文 / PingFang SC).

Copy this file into your deck's output folder, then:
  1. Set DECK_TITLE, AUTHOR, TOTAL
  2. Fill in one slide function per distilled slide (中文 content)
  3. Populate SPEAKER_NOTES dict (page_num → str, 中文)
  4. Wire the functions into main() in order
  5. Run:  python3 build_pptx.py
  6. Validate: python3 ~/.claude/skills/editable-pptx-builder/scripts/render_check.py *.pptx

The ZH-only helpers set both `latin` and `ea` typefaces to PingFang SC so the
saved .pptx renders correctly in PowerPoint / Keynote without falling back.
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
DECK_TITLE = "您的演示标题"
AUTHOR     = "您的姓名 · 机构"
TOTAL      = 26


# ============ ZH-only component helpers ============
# Every run uses zh=True so PingFang SC is set on both Latin and EA.

def header(s, zh_section, page, total=None, inv=False):
    total = total or TOTAL
    textbox(s, MX, 0.34, 9.6, 0.30, [{"runs": [
        {"t": zh_section, "sz": 9, "b": True, "c": fg(inv), "zh": True},
    ]}])
    textbox(s, SW - MX - 2.6, 0.34, 2.6, 0.30, [{"runs": [
        {"t": f"{page:02d}", "sz": 9, "b": True, "c": RED, "zh": True},
        {"t": f" / {total}", "sz": 9, "b": True, "c": fg(inv), "zh": True},
    ], "align": PP_ALIGN.RIGHT}])
    rect(s, MX, 0.70, CONTENT_W, 0.022, fg(inv))


def footer(s, left="", right="", inv=False):
    rect(s, MX, 6.78, CONTENT_W, 0.022, fg(inv))
    if left:
        textbox(s, MX, 6.86, 8.5, 0.3, [{"runs": [
            {"t": left, "sz": 9, "b": True, "c": fg(inv), "zh": True}]}])
    if right:
        textbox(s, SW - MX - 3.5, 6.86, 3.5, 0.3, [{"runs": [
            {"t": right, "sz": 9, "b": True, "c": fg(inv), "zh": True}],
            "align": PP_ALIGN.RIGHT}])


def kicker(s, x, y, w, zh, inv=False):
    """红色短标签 · 中文 kicker。"""
    textbox(s, x, y, w, 0.30, [{"runs": [
        {"t": zh, "sz": 10, "b": True, "c": RED, "zh": True},
    ]}])
    return y + 0.32


def h1(s, x, y, w, zh, inv=False, sz=32):
    """中文大标题。CJK uses ~1.4× line for breathing room."""
    el = max(1, len(zh) // max(int(w * 72 / (sz * 1.04)), 1) + (1 if len(zh) % max(int(w * 72 / (sz * 1.04)), 1) else 0))
    eh = el * sz * 1.30 / 72
    textbox(s, x, y, w, eh + 0.10,
            [{"runs": [{"t": zh, "sz": sz, "b": True, "c": fg(inv), "zh": True}],
              "line": 1.20}])
    return y + eh + 0.06


def para(s, x, y, w, zh, inv=False, lead=False, sz=None):
    """中文正文段落。"""
    zh_sz = sz if sz else (15 if lead else 12.5)
    el = est_lines(zh, w, zh_sz, zh=True)
    h = el * zh_sz * 1.60 / 72 + 0.10
    textbox(s, x, y, w, h + 0.1, [
        {"runs": [{"t": zh, "sz": zh_sz, "c": fg(inv), "zh": True}], "line": 1.58},
    ])
    return y + h


def bullets(s, x, y, w, items, inv=False, sz=12.5):
    """中文项目符号列表,红色方块。items = [str, ...]"""
    cy = y
    for zh in items:
        el = est_lines(zh, w - 0.28, sz, zh=True)
        ih = el * sz * 1.55 / 72 + 0.06
        rect(s, x, cy + 0.06, 0.105, 0.105, RED)
        textbox(s, x + 0.28, cy, w - 0.28, ih + 0.1, [
            {"runs": [{"t": zh, "sz": sz, "c": fg(inv), "zh": True}], "line": 1.52},
        ])
        cy += ih + 0.12
    return cy


def lab(s, x, y, w, zh, inv=False):
    rect(s, x, y, w, 0.032, fg(inv))
    textbox(s, x, y + 0.10, w, 0.32, [{"runs": [
        {"t": zh, "sz": 12, "b": True, "c": fg(inv), "zh": True},
    ]}])
    return y + 0.50


def numbox(s, x, y, w, n, t_zh, d_zh="", inv=False):
    rect(s, x, y, w, 0.026, fg(inv))
    textbox(s, x, y + 0.08, w, 0.34,
            [{"runs": [{"t": n, "sz": 20, "b": True, "c": RED}]}])   # number stays Arabic
    textbox(s, x, y + 0.54, w, 0.9, [
        {"runs": [{"t": t_zh, "sz": 14.5, "b": True, "c": fg(inv), "zh": True}], "line": 1.30},
    ])
    if d_zh:
        dy = y + 0.54 + (est_lines(t_zh, w, 14.5, zh=True) * 14.5 * 1.30) / 72 + 0.14
        textbox(s, x, dy, w, 1.8, [
            {"runs": [{"t": d_zh, "sz": 11, "c": fg(inv), "zh": True}], "line": 1.58},
        ])


def callout(s, x, y, w, zh, src, inv=False):
    el = est_lines(zh, w - 0.22, 13, zh=True)
    h = el * 13 * 1.60 / 72 + 0.36
    rect(s, x, y, 0.045, h, RED)
    textbox(s, x + 0.22, y, w - 0.22, h + 0.1, [
        {"runs": [{"t": zh, "sz": 13, "b": True, "c": fg(inv), "zh": True}], "line": 1.55},
        {"runs": [{"t": src, "sz": 9, "b": True, "c": RED, "zh": True}], "sb": 6},
    ])
    return y + h


# ============ Slide functions (EDIT — 中文 内容) ============

def slide_cover(prs):
    s = new_slide(prs, invert=True)
    header(s, "章节 · 日期", 1, inv=True)
    CFG = fg(True)
    kicker(s, MX, 1.55, 11, "副标题提示", inv=True)
    textbox(s, MX, 1.95, 12, 1.4,
            [{"runs": [{"t": "封面大标题", "sz": 60, "b": True, "c": CFG, "zh": True}],
              "line": 1.05}])
    rect(s, MX, 3.30, 3.6, 0.07, RED)
    textbox(s, MX, 3.55, 12, 0.9,
            [{"runs": [{"t": "副标题第一行", "sz": 28, "b": True, "c": CFG, "zh": True}],
              "line": 1.15}])
    textbox(s, MX, 4.55, 12, 0.5,
            [{"runs": [{"t": "可选的描述性句子。", "sz": 16, "c": CFG, "zh": True}]}])
    textbox(s, MX, 5.95, 12, 0.7, [
        {"runs": [{"t": "作者 — 机构", "sz": 11, "b": True, "c": CFG, "zh": True}]},
        {"runs": [{"t": "资历或所属单位", "sz": 11, "c": CFG, "zh": True}], "sb": 4},
    ])
    footer(s, left=DECK_TITLE, right="地点 · 日期", inv=True)


def slide_two_col(prs):
    s = new_slide(prs, invert=False)
    header(s, "章节名称", 2)
    y = kicker(s, MX, Y_TOP, 11, "栏目标签")
    y = h1(s, MX, y, 11, "大标题。")
    gy = y + 0.30
    xa, wa = gspan(1, 7); xb, wb = gspan(7, 13)
    ya = lab(s, xa, gy, wa, "左栏")
    bullets(s, xa, ya, wa, [
        "第一点。",
        "第二点。",
        "第三点。",
    ])
    yb = lab(s, xb, gy, wb, "右栏")
    callout(s, xb, yb + 0.05, wb,
            "右栏的引用句,概括要点。",
            "出处 · 引用")
    footer(s, left=DECK_TITLE, right=AUTHOR)


def slide_close(prs):
    s = new_slide(prs, invert=True)
    header(s, "结束 · 答问", TOTAL, inv=True)
    CFG = fg(True)
    kicker(s, MX, 1.40, 12, "结语", inv=True)
    textbox(s, MX, 1.78, 13, 1.4,
            [{"runs": [{"t": "想要朗读的结尾句", "sz": 54, "b": True, "c": CFG, "zh": True}],
              "line": 1.10}])
    rect(s, MX, 3.30, 4.8, 0.07, RED)
    textbox(s, MX, 3.60, 13, 0.5,
            [{"runs": [{"t": "三个简短形容词。", "sz": 22, "b": True, "c": CFG, "zh": True}]}])
    textbox(s, MX, 5.40, 13, 0.5,
            [{"runs": [{"t": "致谢与联系方式。", "sz": 14, "c": CFG, "zh": True}]}])
    footer(s, left="谢谢 — 答问", right="地点 · 日期", inv=True)


# ============ Speaker notes (EDIT — page_num → 中文 str) ============
SPEAKER_NOTES = {
    1:  "封面 · 欢迎与自我介绍。",
    2:  "第一章 · 谈话要点。",
    TOTAL: "结束 · 收尾句与致谢。",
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
            run.font.name = "PingFang SC"


def main():
    prs = new_presentation()
    slide_cover(prs)
    slide_two_col(prs)
    # … add more slides here
    slide_close(prs)
    add_notes(prs)
    out = "deck.pptx"
    prs.save(out)
    print(f"Saved: {out}")
    print(f"Slides: {len(prs.slides)}")


if __name__ == "__main__":
    main()
