# Layouts

Ten layout patterns. Each block is copy-paste-ready code — just edit content,
keep the geometry. All examples assume `from swisslib import *` at the top.

For every slide:

```python
s = new_slide(prs, invert=False)        # or True for a dark slide
header(s, False, "Section name", "二级语言", page=N, total=TOTAL)
# … layout-specific body …
footer(s, False, left="Deck title", right="Author · Org")
```

---

## 1. COVER

Big-type opening slide. Usually `invert=True`.

```python
s = new_slide(prs, invert=True)
header(s, True, "Section · Date", "二级", page=1, total=TOTAL)
CFG, CZH = fg(True), zhc(True)            # captured because the cover hand-places text
kicker(s, MX, 1.55, 8, "Subtitle hint", "副标题", True)
textbox(s, MX, 1.86, 11, 1.2,
        [{"runs": [{"t": "Big Title", "sz": 58, "b": True, "c": CFG}], "line": 1.0}])
rect(s, MX, 3.18, 3.4, 0.06, RED)
textbox(s, MX, 3.40, 11, 0.9,
        [{"runs": [{"t": "二级语言大标题", "sz": 33, "b": True, "c": CFG, "zh": True}], "line": 1.1}])
textbox(s, MX, 4.36, 11, 0.4, [{"runs": [{"t": "Subtitle line", "sz": 16, "c": CFG}]}])
textbox(s, MX, 4.74, 11, 0.4, [{"runs": [{"t": "副标题翻译", "sz": 13, "c": CZH, "zh": True}]}])
textbox(s, MX, 5.55, 11, 0.7, [
    {"runs": [{"t": "AUTHOR — ORGANISATION", "sz": 9, "b": True, "c": CFG, "spc": 0.7}]},
    {"runs": [{"t": "作者 — 机构", "sz": 10, "c": CFG, "zh": True}], "sb": 3},
])
footer(s, True, left="Deck title", right="Suzhou · 2026")
```

---

## 2. TEXT_2COL — head + lead + 2 labelled bullet columns

```python
s = new_slide(prs, invert=False)
header(s, False, "Background", "背景", 2, TOTAL)
y = kicker(s, MX, Y_TOP, 9, "Pathology", "病理", False)
y = h1(s, MX, y, 11, "What is X", "什么是 X", False)
y = para(s, MX, y + 0.12, 10, "Lead sentence.", "引语。", False, lead=True)
gy = y + 0.34
xa, wa = gspan(1, 7); xb, wb = gspan(7, 13)
ya = lab(s, xa, gy, wa, "Primary", "原发性", False)
bullets(s, xa, ya, wa, [
    ("First point", "第一点"),
    ("Second point", "第二点"),
], False)
yb = lab(s, xb, gy, wb, "Secondary", "继发性", False)
bullets(s, xb, yb, wb, [
    ("First point", "第一点"),
    ("Second point", "第二点"),
], False)
footer(s, False)
```

---

## 3. NUM4 — head + 4 numbered cards in a row

```python
s = new_slide(prs, invert=False)
header(s, False, "Section", "章节", 4, TOTAL)
y = kicker(s, MX, Y_TOP, 9, "Sub-title", "副标题", False)
y = h1(s, MX, y, 11, "Big headline", "大标题", False)
ny = y + 0.40
cols = [gspan(1,4), gspan(4,7), gspan(7,10), gspan(10,13)]
data = [
    ("01", "Title one", "标题一", "Description.", "描述。"),
    ("02", "Title two", "标题二", "Description.", "描述。"),
    ("03", "Title three", "标题三", "Description.", "描述。"),
    ("04", "Title four", "标题四", "Description.", "描述。"),
]
for (cx, cw), d in zip(cols, data):
    numbox(s, cx, ny, cw, *d, inv=False)
footer(s, False)
```

---

## 4. MIMICS6 — head + para + 6 small numbered cards (3×2)

```python
s = new_slide(prs, invert=True)
header(s, True, "Section", "章节", 5, TOTAL)
y = kicker(s, MX, Y_TOP, 11, "Kicker", "副标题", True)
y = h1(s, MX, y, 11, "Headline", "大标题", True)
y = para(s, MX, y + 0.10, 10.6, "Intro paragraph.", "引言。", True)
r1 = y + 0.26
items = [
    ("01", "Item one", "项目一"), ("02", "Item two", "项目二"), ("03", "Item three", "项目三"),
    ("04", "Item four", "项目四"), ("05", "Item five", "项目五"), ("06", "Item six", "项目六"),
]
tcols = [gspan(1,5), gspan(5,9), gspan(9,13)]
for i, mm in enumerate(items):
    cx, cw = tcols[i % 3]
    ry = r1 if i < 3 else r1 + 1.02
    numbox(s, cx, ry, cw, mm[0], mm[1], mm[2], inv=True)
para(s, MX, r1 + 2.05, 10.6, "Closing remark.", "收尾。", True)
footer(s, True)
```

---

## 5. SPLIT — text column + image column (5/7 grid split)

```python
s = new_slide(prs, invert=False)
header(s, False, "Case Files", "病例集", 6, TOTAL)
lx, lw = gspan(1, 6)
y = kicker(s, lx, 1.30, lw, "Case 01", "病例 01", False)
y = h1(s, lx, y, lw, "Headline", "大标题", False, en_sz=27, zh_sz=17)
y = para(s, lx, y + 0.16, lw, "Body sentence.", "正文。", False)
callout(s, lx, y + 0.34, lw,
        "Pull-quote sentence in English.",
        "中文引用句。",
        "Source · 来源", False)
ix, iw = gspan(7, 13)
figure(s, ix, 1.45, iw, 4.45, "images/my-image.png",
       "Caption EN", "图注", False)
footer(s, False)
```

---

## 6. WIDE — head + para + wide image full-width

For ultra-wide images (panoramic montages). Use a narrower box centred horizontally
so the contain-letterbox doesn't dominate.

```python
from PIL import Image
s = new_slide(prs, invert=False)
header(s, False, "Section", "章节", 8, TOTAL)
y = kicker(s, MX, Y_TOP, 11, "Case 02", "病例 02", False)
y = h1(s, MX, y, 11, "Headline", "大标题", False)
y = para(s, MX, y + 0.10, 10.8, "Brief body.", "简要正文。", False)
img = "images/wide-montage.png"
iw, ih = Image.open(img).size
box_h = 2.95
box_w = min(CONTENT_W, box_h * (iw / ih) + 0.4)
figure(s, MX + (CONTENT_W - box_w) / 2, y + 0.30, box_w, box_h, img,
       "Caption EN", "图注", False)
footer(s, False)
```

---

## 7. IMG2_TEXT — head + body para + 2 images side by side

```python
s = new_slide(prs, invert=True)
header(s, True, "Section", "章节", 11, TOTAL)
y = kicker(s, MX, Y_TOP, 11, "Case 05", "病例 05", True)
y = h1(s, MX, y, 11, "Headline", "大标题", True)
y = para(s, MX, y + 0.10, 10.8, "Body sentence.", "正文。", True)
iy = y + 0.30
x1, w1 = gspan(1, 7); x2, w2 = gspan(7, 13)
img_h = 2.6                                   # shrink if body is long
figure(s, x1, iy, w1, img_h, "images/a.png", "Caption A", "图注 A", True)
figure(s, x2, iy, w2, img_h, "images/b.png", "Caption B", "图注 B", True)
footer(s, True)
```

---

## 8. IMG2_BIG — head + 2 large images (no body)

```python
s = new_slide(prs, invert=False)
header(s, False, "Section", "章节", 19, TOTAL)
y = kicker(s, MX, Y_TOP, 11, "Theme", "主题", False)
y = h1(s, MX, y, 11, "Headline", "大标题", False)
iy = y + 0.34
ih = Y_BOT - iy - 0.40
x1, w1 = gspan(1, 7); x2, w2 = gspan(7, 13)
figure(s, x1, iy, w1, ih, "images/a.jpg", "Caption A", "图注 A", False)
figure(s, x2, iy, w2, ih, "images/b.jpg", "Caption B", "图注 B", False)
footer(s, False)
```

---

## 9. IMG1 — head + single centred image

```python
from PIL import Image
s = new_slide(prs, invert=False)
header(s, False, "Section", "章节", 21, TOTAL)
y = kicker(s, MX, Y_TOP, 11, "In Practice", "实际操作", False)
y = h1(s, MX, y, 11, "Setup", "安装", False)
iy = y + 0.34
ih = Y_BOT - iy - 0.40
img = "images/setup.jpg"
iw, ih_ = Image.open(img).size
bw = min(CONTENT_W, ih * (iw / ih_) + 0.3)
figure(s, MX + (CONTENT_W - bw) / 2, iy, bw, ih, img,
       "Caption EN", "图注", False)
footer(s, False)
```

---

## 10. SUMMARY_2x2 — head + 4 numboxes in a 2×2 grid

```python
s = new_slide(prs, invert=True)
header(s, True, "Summary", "小结", 24, TOTAL)
y = kicker(s, MX, Y_TOP, 11, "What to Carry Home", "带走的要点", True)
y = h1(s, MX, y, 11, "Summary", "小结", True)
ny = y + 0.34
xa, wa = gspan(1, 7); xb, wb = gspan(7, 13)
items = [
    ("01", "Point one", "要点一", "Description.", "描述。"),
    ("02", "Point two", "要点二", "Description.", "描述。"),
    ("03", "Point three", "要点三", "Description.", "描述。"),
    ("04", "Point four", "要点四", "Description.", "描述。"),
]
numbox(s, xa, ny, wa, *items[0], inv=True)
numbox(s, xb, ny, wb, *items[1], inv=True)
numbox(s, xa, ny + 1.95, wa, *items[2], inv=True)
numbox(s, xb, ny + 1.95, wb, *items[3], inv=True)
footer(s, True)
```

---

## 11. CLOSE — "Thank you" + signature image

```python
s = new_slide(prs, invert=True)
header(s, True, "End", "结束", TOTAL, TOTAL)
CFG, CZH = fg(True), zhc(True)
lx, lw = gspan(1, 7)
y = kicker(s, lx, 1.7, lw, "End of Talk", "演讲结束", True)
textbox(s, lx, y + 0.05, lw, 1.0,
        [{"runs": [{"t": "Thank you", "sz": 50, "b": True, "c": CFG}]}])
textbox(s, lx, y + 1.05, lw, 0.8,
        [{"runs": [{"t": "谢谢", "sz": 32, "b": True, "c": CFG, "zh": True}]}])
rect(s, lx, y + 1.85, 1.5, 0.055, RED)
textbox(s, lx, y + 2.10, lw, 0.7, [
    {"runs": [{"t": "AUTHOR — ORGANISATION", "sz": 9, "b": True, "c": CFG, "spc": 0.7}]},
    {"runs": [{"t": "作者 — 机构", "sz": 10, "c": CFG, "zh": True}], "sb": 3},
])
rx, rw = gspan(7, 13)
figure(s, rx, 1.45, rw, 4.4, "images/signature-photo.jpg",
       "Caption EN", "图注", True)
footer(s, True, left="Deck title", right="Suzhou · 2026")
```

---

## Tips

- **Stack vertically with `y =` returns.** Most helpers return the bottom y. Pass
  it as the starting `y` for the next block, add a small gap (`0.1`–`0.3`).
- **`gspan(a, b)` is exclusive on `b`** — same as CSS grid lines. `gspan(1, 7)` is
  6 columns wide (cols 1..6).
- **For 5/7 splits**, `gspan(1, 6)` and `gspan(7, 13)` skips column 6 — the natural
  asymmetric Swiss spacing.
- **For full-width sections**, use `MX` for x and `CONTENT_W` for width — no
  `gspan` needed.
- **Image heights are budgeted.** If a slide has body text and 2 images, drop image
  heights to ~`2.6–2.8`. If body is short, `3.0–3.2`. If no body, up to `~3.7`.
