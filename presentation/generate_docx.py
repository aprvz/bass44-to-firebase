#!/usr/bin/env python3
"""Generate an A4 Word document for the Heritage Museum transit itinerary."""

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent
ASSETS = ROOT / "assets"
OUT = ROOT / "Hong-Kong-Heritage-Museum-Transit.docx"

TEAL = RGBColor(0x1F, 0x7A, 0x6B)
INK = RGBColor(0x0E, 0x1C, 0x24)
MUTED = RGBColor(0x3D, 0x53, 0x50)
BUS = RGBColor(0xE8, 0x5D, 0x04)


def set_run_font(run, *, name="Calibri", size=11, bold=False, color=INK):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = color


def add_horizontal_line(paragraph):
    p = paragraph._p
    pPr = p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "12")
    bottom.set(qn("w:space"), "8")
    bottom.set(qn("w:color"), "1F7A6B")
    pBdr.append(bottom)
    pPr.append(pBdr)


def set_cell_shading(cell, hex_color: str):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), hex_color)
    shd.set(qn("w:val"), "clear")
    tcPr.append(shd)


def main():
    doc = Document()

    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.left_margin = Mm(18)
    section.right_margin = Mm(18)
    section.top_margin = Mm(16)
    section.bottom_margin = Mm(16)

    # Eyebrow
    eyebrow = doc.add_paragraph()
    eyebrow.alignment = WD_ALIGN_PARAGRAPH.LEFT
    eyebrow.paragraph_format.space_after = Pt(2)
    r = eyebrow.add_run("NIGHT TRANSIT  ·  HONG KONG")
    set_run_font(r, name="Calibri", size=10, bold=True, color=TEAL)

    # Title
    title = doc.add_paragraph()
    title.paragraph_format.space_before = Pt(0)
    title.paragraph_format.space_after = Pt(4)
    r = title.add_run("Hong Kong Heritage Museum")
    set_run_font(r, name="Georgia", size=26, bold=True, color=INK)

    # Subtitle
    sub = doc.add_paragraph()
    sub.paragraph_format.space_after = Pt(8)
    r = sub.add_run("Caribbean Coast, Tung Chung  →  Sha Tin via Citybus E42")
    set_run_font(r, size=12, color=MUTED)

    add_horizontal_line(sub)

    # Summary table
    summary = doc.add_table(rows=1, cols=3)
    summary.autofit = True
    cells = summary.rows[0].cells
    labels = [
        ("Duration", "1 hr 22 min"),
        ("Depart", "10:34 PM"),
        ("Arrive", "11:56 PM"),
    ]
    for cell, (label, value) in zip(cells, labels):
        set_cell_shading(cell, "E8F2F0")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = p.add_run(label + "\n")
        set_run_font(r1, size=9, bold=True, color=TEAL)
        r2 = p.add_run(value)
        set_run_font(r2, size=14, bold=True, color=INK)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(6)
    spacer.paragraph_format.space_after = Pt(2)

    # Section heading
    heading = doc.add_paragraph()
    heading.paragraph_format.space_before = Pt(10)
    heading.paragraph_format.space_after = Pt(8)
    r = heading.add_run("TONIGHT'S ROUTE")
    set_run_font(r, size=11, bold=True, color=TEAL)

    steps = [
        {
            "time": "10:34 PM",
            "mode": "Walk · 25 min · 1.8 km",
            "place": "Your location",
            "detail": "Caribbean Coast → Fu Tung Plaza bus stop",
            "mode_color": TEAL,
        },
        {
            "time": "10:59 PM",
            "mode": "Bus E42 · 10 stops · 56 min",
            "place": "Fu Tung Plaza",
            "detail": "Toward Pok Hong Bus Terminus · also in 40 & 53 min",
            "mode_color": BUS,
        },
        {
            "time": "11:55 PM",
            "mode": "Walk · 2 min · 80 m",
            "place": "Hong Kong Heritage Museum",
            "detail": "Alight · short walk to the entrance",
            "mode_color": TEAL,
        },
    ]

    for i, step in enumerate(steps, start=1):
        p_meta = doc.add_paragraph()
        p_meta.paragraph_format.space_before = Pt(4 if i > 1 else 0)
        p_meta.paragraph_format.space_after = Pt(0)
        r = p_meta.add_run(f"{i}.  {step['time']}   ")
        set_run_font(r, size=11, bold=True, color=INK)
        r = p_meta.add_run(step["mode"])
        set_run_font(r, size=11, bold=True, color=step["mode_color"])

        p_place = doc.add_paragraph()
        p_place.paragraph_format.space_before = Pt(0)
        p_place.paragraph_format.space_after = Pt(0)
        r = p_place.add_run(step["place"])
        set_run_font(r, name="Georgia", size=14, bold=True, color=INK)

        p_detail = doc.add_paragraph()
        p_detail.paragraph_format.space_before = Pt(0)
        p_detail.paragraph_format.space_after = Pt(8)
        r = p_detail.add_run(step["detail"])
        set_run_font(r, size=11, color=MUTED)

    # Maps section
    maps_heading = doc.add_paragraph()
    maps_heading.paragraph_format.space_before = Pt(6)
    maps_heading.paragraph_format.space_after = Pt(8)
    r = maps_heading.add_run("ROUTE MAPS")
    set_run_font(r, size=11, bold=True, color=TEAL)

    maps = [
        (ASSETS / "origin-map.jpg", "Start — Tung Chung · Caribbean Coast"),
        (ASSETS / "destination-map.jpg", "End — Sha Tin · Hong Kong Heritage Museum"),
    ]

    for path, caption in maps:
        if path.exists():
            doc.add_picture(str(path), width=Cm(17.4))
            cap = doc.add_paragraph()
            cap.alignment = WD_ALIGN_PARAGRAPH.LEFT
            cap.paragraph_format.space_before = Pt(2)
            cap.paragraph_format.space_after = Pt(10)
            r = cap.add_run(caption)
            set_run_font(r, size=10, bold=True, color=MUTED)

    # Footer note
    footer = doc.add_paragraph()
    footer.paragraph_format.space_before = Pt(8)
    add_horizontal_line(footer)
    r = footer.add_run(
        "Public transit itinerary · Walk + Citybus E42 · Printable A4"
    )
    set_run_font(r, size=9, color=MUTED)

    doc.save(OUT)
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
