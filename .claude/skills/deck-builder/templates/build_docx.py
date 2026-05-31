"""
SEED TEMPLATE — Swiss-style speaker-notes DOCX.

Works alongside ANY of build_pptx_en.py / build_pptx_zh.py / build_pptx_bi.py.

Usage:
  1. Copy into the same folder as build_pptx.py
  2. Set DECK_TITLE_EN, DECK_TITLE_ZH (use one or both), AUTHOR, AUDIENCE, DURATION, LANGUAGE
  3. Update SLIDE_TITLES = [(page, "Slide title", "Slide subtitle"), ...]
  4. Optionally update ACT_DIVIDERS = {page: "ACT NAME", ...}
  5. Run:  python3 build_docx.py
"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# Imports SPEAKER_NOTES from whichever build_pptx.py is in the same folder.
from build_pptx import SPEAKER_NOTES

# ============ Deck metadata (EDIT) ============
DECK_TITLE_EN = "Your Deck Title"
DECK_TITLE_ZH = ""                     # leave empty if EN-only deck
AUTHOR        = "Your Name · Your Org"
AUDIENCE      = "Your audience"
DURATION      = "~45 minutes plus Q & A"
LANGUAGE      = "English only"          # or "Chinese only" / "Bilingual (EN + 中文)"

# (page, title, subtitle) — fill with your slide list
SLIDE_TITLES = [
    (1,  "Cover",              "Welcome & self-introduction"),
    (2,  "Section name",       "What you will be able to do"),
    (3,  "Section name",       "Four key drivers"),
    # …
]

# Optional act dividers — page → label
ACT_DIVIDERS = {
    # 1:  "ACT I · CONTEXT",
    # 6:  "ACT II · FOUNDATIONS",
}

LAT = "Helvetica Neue"
ZH  = "PingFang SC"
RED = RGBColor(0xE3, 0x00, 0x0F)
BLACK = RGBColor(0x10, 0x10, 0x10)
GREY = RGBColor(0x80, 0x80, 0x80)


def set_run_font(run, name=LAT, size=11, bold=False, color=BLACK, italic=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    el = rpr.find(qn("w:rFonts"))
    if el is None:
        el = OxmlElement("w:rFonts"); rpr.append(el)
    el.set(qn("w:ascii"), name)
    el.set(qn("w:hAnsi"), name)
    el.set(qn("w:cs"), name)
    el.set(qn("w:eastAsia"), ZH)


def add_hairline(doc, color="000000", width=6):
    p = doc.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(width))
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom); pPr.append(pBdr)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)


def add_thick_red_rule(doc, width=24):
    p = doc.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(width))
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "E3000F")
    pBdr.append(bottom); pPr.append(pBdr)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.space_before = Pt(0)


def add_kicker(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(text.upper())
    set_run_font(r, size=9, bold=True, color=RED)


def add_heading_line(doc, page_num, total, title, subtitle):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    r1 = p.add_run(f"P{page_num:02d} / {total}   ")
    set_run_font(r1, size=10, bold=True, color=RED)
    r2 = p.add_run(title.upper())
    set_run_font(r2, size=10, bold=True, color=RGBColor(0, 0, 0))
    p2 = doc.add_paragraph()
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(4)
    r3 = p2.add_run(subtitle)
    set_run_font(r3, size=22, bold=True, color=RGBColor(0, 0, 0))


def add_body_paragraph(doc, text, size=11.5, color=BLACK, bold=False, italic=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.42
    r = p.add_run(text)
    set_run_font(r, size=size, color=color, bold=bold, italic=italic)


def add_bullet(doc, text, size=11):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.left_indent = Cm(0.6)
    p.paragraph_format.first_line_indent = Cm(-0.6)
    p.paragraph_format.line_spacing = 1.4
    r1 = p.add_run("■  ")
    set_run_font(r1, size=size, bold=True, color=RED)
    r2 = p.add_run(text)
    set_run_font(r2, size=size, color=BLACK)


def render_note_block(doc, text):
    for raw in text.split("\n"):
        line = raw.rstrip()
        if not line.strip():
            sp = doc.add_paragraph()
            sp.paragraph_format.space_before = Pt(0)
            sp.paragraph_format.space_after = Pt(4)
            continue
        stripped = line.lstrip()
        if stripped.startswith(("• ", "- ", "* ")):
            add_bullet(doc, stripped[2:].strip())
        elif stripped[:3] in (" 1.", " 2.", " 3.", " 4.", " 5.", " 6.", " 7.", " 8.", " 9."):
            add_bullet(doc, stripped[3:].strip())
        elif stripped[:2] in ("1.", "2.", "3.", "4.", "5.", "6.", "7.", "8.", "9."):
            add_bullet(doc, stripped[2:].strip())
        elif stripped.startswith('"') and stripped.endswith('"') and len(stripped) > 6:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = 1.4
            pPr = p._p.get_or_add_pPr()
            pBdr = OxmlElement("w:pBdr")
            left = OxmlElement("w:left")
            left.set(qn("w:val"), "single")
            left.set(qn("w:sz"), "18")
            left.set(qn("w:space"), "8")
            left.set(qn("w:color"), "E3000F")
            pBdr.append(left); pPr.append(pBdr)
            r = p.add_run(stripped)
            set_run_font(r, size=11.5, italic=True, color=BLACK)
        else:
            add_body_paragraph(doc, line)


def build():
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Cm(1.8)
    section.bottom_margin = Cm(1.8)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)

    # ---- Title page ----
    add_kicker(doc, "Speaker Notes")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(36)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(DECK_TITLE_EN)
    set_run_font(r, size=42, bold=True, color=RGBColor(0, 0, 0))
    if DECK_TITLE_ZH:
        p2 = doc.add_paragraph()
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after = Pt(0)
        r = p2.add_run(DECK_TITLE_ZH)
        set_run_font(r, size=30, bold=True, color=BLACK)
    add_thick_red_rule(doc)

    for label, value in [
        ("SPEAKER",  AUTHOR),
        ("AUDIENCE", AUDIENCE),
        ("LANGUAGE", LANGUAGE),
        ("DURATION", DURATION),
    ]:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        r1 = p.add_run(f"{label}   ")
        set_run_font(r1, size=9, bold=True, color=RED)
        r2 = p.add_run(value)
        set_run_font(r2, size=11, color=BLACK)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(36)
    r = p.add_run("How to use this document")
    set_run_font(r, size=14, bold=True, color=RGBColor(0, 0, 0))
    add_hairline(doc)
    add_body_paragraph(doc,
        "One section per slide. Each section has a header line — page number, "
        "section title, and a one-line subtitle echoing the slide's main idea — "
        "followed by the lecturer's lines. Quoted lines are direct sentences "
        "you can read aloud verbatim. Bulleted items are talking points to "
        "synthesise in your own voice.")
    add_body_paragraph(doc,
        "Notes are also embedded in the PPTX speaker-notes pane for live "
        "presentation. This document is paginated one slide per page for "
        "podium use or print rehearsal.")
    doc.add_page_break()

    # ---- Per-slide pages ----
    total = max(p for p, _, _ in SLIDE_TITLES) if SLIDE_TITLES else len(SPEAKER_NOTES)
    for page_num, title, subtitle in SLIDE_TITLES:
        if page_num in ACT_DIVIDERS:
            add_kicker(doc, ACT_DIVIDERS[page_num])
        add_heading_line(doc, page_num, total, title, subtitle)
        add_thick_red_rule(doc)

        note = SPEAKER_NOTES.get(page_num, "")
        if note:
            render_note_block(doc, note)
        else:
            add_body_paragraph(doc, "(No speaker notes for this slide.)",
                               italic=True, color=GREY)

        add_hairline(doc)
        p = doc.add_paragraph()
        r = p.add_run(f"{AUTHOR.upper()}  ·  {DECK_TITLE_EN.upper()}  ·  P{page_num:02d} / {total}")
        set_run_font(r, size=8, bold=True, color=GREY)

        if page_num != total:
            doc.add_page_break()

    out = f"{DECK_TITLE_EN.replace(' ', '_')}_SpeakerNotes.docx"
    doc.save(out)
    print(f"Saved: {out}")


if __name__ == "__main__":
    build()
