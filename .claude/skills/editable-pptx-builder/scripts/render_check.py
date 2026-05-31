#!/usr/bin/env python3
"""Re-read the generated .pptx and render every slide with PIL using real fonts
and real text wrapping — independent validation of file integrity + layout/overflow."""
import io, math, sys
from pptx import Presentation
from pptx.util import Emu
from pptx.enum.shapes import MSO_SHAPE_TYPE
from PIL import Image, ImageDraw, ImageFont

PPTX = sys.argv[1] if len(sys.argv) > 1 else "cns-lymphomas-swiss.pptx"
SCALE = 150  # px per inch  -> 2000 x 1125
HN = "/System/Library/Fonts/Helvetica.ttc"          # 0 reg, 1 bold
ZHF = "/System/Library/Fonts/STHeiti Medium.ttc"
_cache = {}
def font(zh, bold, px):
    key = (zh, bold, px)
    if key not in _cache:
        if zh:
            _cache[key] = ImageFont.truetype(ZHF, px)
        else:
            _cache[key] = ImageFont.truetype(HN, px, index=1 if bold else 0)
    return _cache[key]

def emu_px(v): return int(Emu(v).inches * SCALE)

def tokens(text, zh):
    """split run text into flow tokens (words for latin, chars for zh)."""
    if zh:
        return list(text)
    out, cur = [], ""
    for ch in text:
        if ch == " ":
            if cur: out.append(cur); cur = ""
            out.append(" ")
        else:
            cur += ch
    if cur: out.append(cur)
    return out

def render_slide(slide, idx):
    W, H = int(13.333 * SCALE), int(7.5 * SCALE)
    # background
    bg = (255, 255, 255)
    try:
        c = slide.background.fill.fore_color.rgb
        bg = (c[0], c[1], c[2])
    except Exception:
        pass
    img = Image.new("RGB", (W, H), bg)
    d = ImageDraw.Draw(img)
    overflow = []

    for sh in slide.shapes:
        x, y = emu_px(sh.left), emu_px(sh.top)
        w, h = emu_px(sh.width), emu_px(sh.height)
        if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
            try:
                pi = Image.open(io.BytesIO(sh.image.blob)).convert("RGB")
                pi = pi.resize((max(1, w), max(1, h)))
                img.paste(pi, (x, y))
            except Exception as e:
                d.rectangle([x, y, x + w, y + h], outline=(255, 0, 255), width=3)
        elif sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
            try:
                c = sh.fill.fore_color.rgb
                d.rectangle([x, y, x + w, y + h], fill=(c[0], c[1], c[2]))
            except Exception:
                pass
        elif sh.has_text_frame:
            cy = y
            for para in sh.text_frame.paragraphs:
                runs = para.runs
                if not runs:
                    continue
                sizes = [r.font.size.pt if r.font.size else 12 for r in runs]
                base_px = int(max(sizes) * SCALE / 72)
                ls = para.line_spacing if para.line_spacing else 1.2
                sb = para.space_before.pt if para.space_before else 0
                cy += int(sb * SCALE / 72)
                align = str(para.alignment) if para.alignment else "LEFT (1)"
                # build flow tokens with their fonts/colors
                flow = []
                for r in runs:
                    zh = (r.font.name == "PingFang SC")
                    px = int((r.font.size.pt if r.font.size else 12) * SCALE / 72)
                    fnt = font(zh, bool(r.font.bold), px)
                    col = (0, 0, 0)
                    try:
                        rc = r.font.color.rgb; col = (rc[0], rc[1], rc[2])
                    except Exception:
                        pass
                    for tok in tokens(r.text, zh):
                        flow.append((tok, fnt, col, zh))
                # wrap
                lines, cur, curw = [], [], 0
                for tok, fnt, col, zh in flow:
                    tw = fnt.getlength(tok)
                    if tok == " " and not cur:
                        continue
                    if curw + tw > w and cur:
                        lines.append(cur); cur, curw = [], 0
                        if tok == " ":
                            continue
                    cur.append((tok, fnt, col)); curw += tw
                if cur:
                    lines.append(cur)
                line_h = int(base_px * ls)
                for ln in lines:
                    lw = sum(f.getlength(t) for t, f, c in ln)
                    if "RIGHT" in align:
                        lx = x + w - lw
                    elif "CENTER" in align:
                        lx = x + (w - lw) / 2
                    else:
                        lx = x
                    for t, f, c in ln:
                        d.text((lx, cy), t, font=f, fill=c)
                        lx += f.getlength(t)
                    cy += line_h
            # overflow check: text bottom vs box bottom (allow 6px slack)
            if cy > y + h + 6:
                overflow.append((sh.shape_id, cy - (y + h)))
    return img, overflow

prs = Presentation(PPTX)
thumbs = []
report = []
for i, slide in enumerate(prs.slides, 1):
    im, ov = render_slide(slide, i)
    im.save(f"/tmp/swiss_{i:02d}.png")
    thumbs.append(im)
    if ov:
        report.append(f"slide {i:02d}: OVERFLOW {ov}")
    else:
        report.append(f"slide {i:02d}: ok")

# contact sheets: 5 cols x 5 rows
tw, th = thumbs[0].size
cols, sc = 5, 0.34
cw, ch = int(tw * sc), int(th * sc)
rows = math.ceil(len(thumbs) / cols)
sheet = Image.new("RGB", (cols * cw + (cols + 1) * 12, rows * ch + (rows + 1) * 12), (40, 40, 40))
for n, t in enumerate(thumbs):
    r, c = divmod(n, cols)
    sheet.paste(t.resize((cw, ch)), (12 + c * (cw + 12), 12 + r * (ch + 12)))
sheet.save("/tmp/swiss_contact.png")
print("\n".join(report))
print("contact sheet: /tmp/swiss_contact.png")
