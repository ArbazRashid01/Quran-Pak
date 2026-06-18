#!/usr/bin/env python3
"""Convert the Traceable Quran 'Juz-01.html' workbook into a fully editable .docx.

The HTML is a paginated tracing workbook (Al-Fatihah + Al-Baqarah, Juz 1).
This script extracts the meaningful content and rebuilds it as a clean,
structured, fully editable Word document:
  - Juz opening
  - Surah opening pages (Arabic name, English name, meta, Bismillah)
  - Per page: verse meanings (number + translation) and a word-by-word table
    (Transliteration | Arabic | Meaning), with verse-end and ruku markers.
"""

import sys
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Pt, RGBColor, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

SRC = "Juz-01.html"
OUT = "Juz-01.docx"

ARABIC_FONT = "Traditional Arabic"  # graceful fallback handled by Word
ACCENT = RGBColor(0x1F, 0x4E, 0x3D)   # deep green
GREY = RGBColor(0x60, 0x60, 0x60)


def txt(node):
    return node.get_text(" ", strip=True) if node else ""


def set_rtl(paragraph):
    pPr = paragraph._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    pPr.append(bidi)


def style_arabic_run(run, size=20):
    run.font.size = Pt(size)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:cs"), ARABIC_FONT)
    rFonts.set(qn("w:ascii"), ARABIC_FONT)
    rFonts.set(qn("w:hAnsi"), ARABIC_FONT)
    # mark run as complex-script / rtl
    rtl = OxmlElement("w:rtl")
    rPr.append(rtl)


def shade_cell(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def add_centered(doc, text, size=12, bold=False, color=None, italic=False, space_after=6):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(space_after)
    r = p.add_run(text)
    r.bold = bold
    r.italic = italic
    r.font.size = Pt(size)
    if color is not None:
        r.font.color.rgb = color
    return p, r


def add_arabic_centered(doc, text, size=24, color=None, space_after=6):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(space_after)
    set_rtl(p)
    r = p.add_run(text)
    style_arabic_run(r, size)
    if color is not None:
        r.font.color.rgb = color
    return p


def main():
    with open(SRC, "r", encoding="utf-8") as f:
        soup = BeautifulSoup(f.read(), "lxml")

    doc = Document()

    # base styles / margins
    section = doc.sections[0]
    section.top_margin = Mm(18)
    section.bottom_margin = Mm(18)
    section.left_margin = Mm(18)
    section.right_margin = Mm(18)
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)

    # Title page
    add_centered(doc, "Traceable Qur'an", size=28, bold=True, color=ACCENT, space_after=2)
    add_centered(doc, "Juz 1 (Para 1)", size=16, color=GREY, space_after=2)
    add_centered(doc, "Word-by-word: Transliteration \u00b7 Arabic \u00b7 Meaning", size=11, italic=True, color=GREY, space_after=2)
    doc.add_paragraph()

    pages = soup.select("div.page")
    current_surah = None

    for page in pages:
        open_juz = page.select_one(".open-juz")
        open_surah = page.select_one(".open-surah")
        body = page.select_one(".body")

        if open_juz:
            doc.add_page_break()
            eyebrow = txt(open_juz.select_one(".o-eyebrow"))
            bignum = txt(open_juz.select_one(".o-bignum"))
            arlabel = txt(open_juz.select_one(".o-arlabel"))
            intro = txt(open_juz.select_one(".o-intro"))
            add_centered(doc, eyebrow, size=12, color=GREY, space_after=2)
            add_centered(doc, bignum, size=48, bold=True, color=ACCENT, space_after=2)
            if arlabel:
                add_arabic_centered(doc, arlabel, size=26, color=ACCENT)
            doc.add_paragraph()
            if intro:
                add_centered(doc, intro, size=12, italic=True, space_after=6)
            continue

        if open_surah:
            doc.add_page_break()
            s_ar = txt(open_surah.select_one(".s-ar"))
            s_en = txt(open_surah.select_one(".s-en"))
            s_meta = txt(open_surah.select_one(".s-meta"))
            s_bism = txt(open_surah.select_one(".s-bism"))
            current_surah = s_en
            if s_ar:
                add_arabic_centered(doc, s_ar, size=34, color=ACCENT, space_after=2)
            add_centered(doc, s_en, size=20, bold=True, color=ACCENT, space_after=2)
            add_centered(doc, s_meta, size=11, color=GREY, space_after=8)
            if s_bism:
                add_arabic_centered(doc, s_bism, size=24, space_after=8)
            continue

        if not body:
            continue

        # ---- a body (tracing) page ----
        page_label = txt(page.select_one(".h-mid")).replace("\u2726", "").strip()
        page_no = txt(page.select_one(".h-side.h-r"))
        heading = doc.add_heading(level=2)
        hr = heading.add_run(f"{page_label}  \u2014  {page_no}")
        hr.font.color.rgb = ACCENT

        # Verse meanings panel
        panel = body.select_one(".panel")
        if panel:
            slots = panel.select(".pslot")
            if slots:
                sub = doc.add_paragraph()
                sr = sub.add_run("Verse meanings")
                sr.bold = True
                sr.font.size = Pt(11)
                sr.font.color.rgb = GREY
                for slot in slots:
                    pnum_el = slot.select_one(".pnum")
                    ptxt = txt(slot.select_one(".ptxt"))
                    is_cont = pnum_el is not None and "pcont" in pnum_el.get("class", [])
                    num = txt(pnum_el)
                    p = doc.add_paragraph()
                    p.paragraph_format.space_after = Pt(3)
                    rn = p.add_run(("" if is_cont else num + ". ") if not is_cont else "\u2026 ")
                    rn.bold = True
                    rn.font.color.rgb = ACCENT
                    p.add_run(ptxt)

        # Word-by-word table
        words = body.select_one(".words")
        rows = words.select(".row") if words else []
        # flatten cells in document order
        cells = []
        for row in rows:
            for cell in row.find_all("div", recursive=False):
                classes = cell.get("class", [])
                if "marker" in classes:
                    mk = txt(cell.select_one(".ar.mk"))
                    cells.append(("marker", mk))
                else:
                    ruku = cell.select_one(".ruku")
                    if ruku:
                        rn = txt(cell.select_one(".ruku-n"))
                        cells.append(("ruku", rn))
                    else:
                        tr = txt(cell.select_one(".tr"))
                        ar = txt(cell.select_one(".ar"))
                        mn = txt(cell.select_one(".mn"))
                        if tr or ar or mn:
                            cells.append(("word", (tr, ar, mn)))

        if cells:
            sub = doc.add_paragraph()
            sr = sub.add_run("Word by word")
            sr.bold = True
            sr.font.size = Pt(11)
            sr.font.color.rgb = GREY

            table = doc.add_table(rows=1, cols=3)
            table.style = "Table Grid"
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            hdr = table.rows[0].cells
            for i, label in enumerate(("Transliteration", "Arabic", "Meaning")):
                shade_cell(hdr[i], "1F4E3D")
                hp = hdr[i].paragraphs[0]
                hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                hrn = hp.add_run(label)
                hrn.bold = True
                hrn.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                hrn.font.size = Pt(10)

            for kind, data in cells:
                if kind == "word":
                    tr, ar, mn = data
                    row = table.add_row().cells
                    # transliteration
                    p0 = row[0].paragraphs[0]
                    r0 = p0.add_run(tr)
                    r0.italic = True
                    r0.font.size = Pt(11)
                    # arabic
                    p1 = row[1].paragraphs[0]
                    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    set_rtl(p1)
                    r1 = p1.add_run(ar)
                    style_arabic_run(r1, 18)
                    # meaning
                    p2 = row[2].paragraphs[0]
                    r2 = p2.add_run(mn)
                    r2.font.size = Pt(11)
                elif kind == "marker":
                    row = table.add_row().cells
                    a = row[0].merge(row[1]).merge(row[2])
                    shade_cell(a, "EAF2EE")
                    pp = a.paragraphs[0]
                    pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    set_rtl(pp)
                    rr = pp.add_run(f"\u2014 end of verse  {data} \u2014")
                    style_arabic_run(rr, 14)
                    rr.font.color.rgb = ACCENT
                elif kind == "ruku":
                    row = table.add_row().cells
                    a = row[0].merge(row[1]).merge(row[2])
                    shade_cell(a, "F3EFE0")
                    pp = a.paragraphs[0]
                    pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    rr = pp.add_run(f"Ruku {data} \u06de")
                    rr.bold = True
                    rr.font.color.rgb = GREY

        contnote = body.select_one(".contnote")
        if contnote:
            add_centered(doc, "\u2737  Continued verse meanings", size=10, italic=True, color=GREY, space_after=4)

    doc.save(OUT)
    print(f"Saved {OUT}")


if __name__ == "__main__":
    sys.exit(main())
