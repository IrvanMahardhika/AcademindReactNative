#!/usr/bin/env python3
from __future__ import annotations

import shutil
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt
from reportlab.lib.colors import HexColor, white
from reportlab.lib.units import cm, inch
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from reportlab.platypus import Table as RLTable
from reportlab.platypus import TableStyle

ROOT = Path(__file__).resolve().parent
REPO = ROOT.parent
FONTS = Path("/tmp/roboto")
GREEN = HexColor("#1B5E20")
AMBER = HexColor("#FFC107")
BODY = HexColor("#202124")
MUTED = HexColor("#5F6368")
SLIDE_W = 13.333 * inch
SLIDE_H = 7.5 * inch
NOTES_H = 2.4 * inch
PAGE_H = SLIDE_H + NOTES_H

# Raw filmstrip order
RAW = [
    ("Appendix: Field logs", "Backup irradiance logs. Not for the pre-read.", "skip"),
    ("Case Study Yield", "Yield table is the kWh story. Keep in the packet.", "yield"),
    ("Conclusion", "Ask for the board vote this cycle.", "conclusion"),
    ("Case Study Array", "Array still is the layout the engineer signed.", "array"),
    ("Executive Summary", "Draft opener. Counts come later.", "exec"),
    ("Methodology", "Method table lists the three checks.", "method"),
    ("Case Study Cost", "Cost notes flag the inverter line.", "cost"),
    ("Appendix: Sources", "Commons logo credit. Not for the pre-read.", "skip"),
]

SHOW_NOTES = {
    "Executive Summary": "ShowCount is six core slides in the pre-read. SkipCount is two Appendix slides held for live Q and A.",
    "Methodology": "Methodology lists the three checks in the method table. The board can treat that table as the process lock.",
    "Case Study Yield": "The yield table is the kWh evidence for this site. It stays in the packet because the title contains Case Study.",
    "Case Study Array": "The array still is the layout the engineer signed. It follows Yield because that was the original Case Study order.",
    "Case Study Cost": "The cost notes flag the inverter line. They close the Case Study block before Conclusion.",
    "Conclusion": "Conclusion is the executive ask for this cycle. Appendix slides stay out of the PDF.",
}

SECTION_F = (
    '=IF(ISNUMBER(SEARCH("Executive",[@SlideTitle])),"Executive",'
    'IF(ISNUMBER(SEARCH("Methodology",[@SlideTitle])),"Methodology",'
    'IF(ISNUMBER(SEARCH("Case Study",[@SlideTitle])),"Case",'
    'IF(ISNUMBER(SEARCH("Conclusion",[@SlideTitle])),"Conclusion",'
    'IF(ISNUMBER(SEARCH("Appendix",[@SlideTitle])),"Appendix","Other")))))'
)
SKIP_F = '=IF(ISNUMBER(SEARCH("Appendix",[@SlideTitle])),"Skip","Show")'


def rgb(h: str) -> RGBColor:
    h = h.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def fonts():
    pdfmetrics.registerFont(TTFont("Roboto", str(FONTS / "Roboto-Regular.ttf")))
    pdfmetrics.registerFont(TTFont("Roboto-Bold", str(FONTS / "Roboto-Bold.ttf")))


def make_array(path: Path) -> None:
    im = Image.new("RGB", (1600, 900), (28, 64, 42))
    d = ImageDraw.Draw(im)
    for r in range(6):
        for c in range(10):
            x, y = 80 + c * 150, 80 + r * 130
            d.rectangle([x, y, x + 130, y + 100], fill=(18, 48, 90), outline=(180, 200, 220))
    d.rectangle([80, 780, 1520, 860], fill=(27, 94, 32))
    im.save(path, quality=90)


def add_notes(slide, text: str) -> None:
    slide.notes_slide.notes_text_frame.text = text


def add_title(slide, text: str) -> None:
    box = slide.shapes.add_textbox(Inches(0.7), Inches(0.4), Inches(12), Inches(0.6))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.name = "Calibri"
    run.font.size = Pt(28)
    run.font.bold = True
    run.font.color.rgb = rgb("1B5E20")


def add_table(slide, headers, rows, top=1.3):
    table = slide.shapes.add_table(1 + len(rows), len(headers), Inches(0.7), Inches(top), Inches(12), Inches(0.45 * (1 + len(rows)))).table
    data = [headers] + rows
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            cell = table.cell(i, j)
            cell.text = val
            run = cell.text_frame.paragraphs[0].runs[0]
            run.font.size = Pt(14)
            run.font.bold = i == 0


def build_pptx(path: Path, array: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    for title, notes, kind in RAW:
        slide = prs.slides.add_slide(blank)
        add_title(slide, title)
        add_notes(slide, notes)
        if kind == "yield":
            add_table(slide, ["Month", "kWh", "Availability"], [["Jan", "412000", "98%"], ["Feb", "388000", "97%"], ["Mar", "451000", "99%"]])
        elif kind == "method":
            add_table(slide, ["Check", "Owner", "Gate"], [["Irradiance", "Ops", "Weekly"], ["String health", "Field", "Daily"], ["Inverter", "OEM", "Monthly"]])
        elif kind == "array":
            slide.shapes.add_picture(str(array), Inches(1.4), Inches(1.3), width=Inches(10.4), height=Inches(5.2))
        elif kind == "cost":
            box = slide.shapes.add_textbox(Inches(0.7), Inches(1.5), Inches(12), Inches(3))
            tf = box.text_frame
            tf.word_wrap = True
            for i, line in enumerate(["Inverter line is the cost spike this quarter.", "Trackers stay on the baseline bid.", "Hold spare modules in the yard store."]):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                r = p.add_run()
                r.text = line
                r.font.size = Pt(18)
        elif kind == "conclusion":
            box = slide.shapes.add_textbox(Inches(0.7), Inches(2.4), Inches(12), Inches(2))
            r = box.text_frame.paragraphs[0].add_run()
            r.text = "Ask: approve the 24 MW interconnect package this cycle."
            r.font.size = Pt(20)
        elif kind == "skip":
            box = slide.shapes.add_textbox(Inches(0.7), Inches(2.2), Inches(12), Inches(2))
            r = box.text_frame.paragraphs[0].add_run()
            r.text = "Backup only. Hidden from the board pre-read PDF."
            r.font.size = Pt(18)
            r.font.color.rgb = rgb("5F6368")
        elif kind == "exec":
            box = slide.shapes.add_textbox(Inches(0.7), Inches(2.0), Inches(12), Inches(1.5))
            r = box.text_frame.paragraphs[0].add_run()
            r.text = "Draft opener. Metric cards are added after the audit."
            r.font.size = Pt(18)
    prs.save(path)


def header_row(ws, n):
    fill = PatternFill("solid", fgColor="1B5E20")
    font = Font(name="Calibri", bold=True, color="FFFFFF")
    for i in range(1, n + 1):
        ws.cell(1, i).fill = fill
        ws.cell(1, i).font = font


def build_xlsx(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Order"
    ws.append(["SlideTitle", "NotesText", "Section", "Skip"])
    for i, (title, notes, _k) in enumerate(RAW, start=2):
        ws.append([title, notes, None, None])
        ws.cell(i, 3).value = SECTION_F
        ws.cell(i, 4).value = SKIP_F
    header_row(ws, 4)
    last = 1 + len(RAW)
    ws.add_table(
        Table(
            displayName="Order",
            ref=f"A1:D{last}",
            tableStyleInfo=TableStyleInfo(name="TableStyleMedium2", showRowStripes=True),
        )
    )
    for col, w in zip("ABCD", [28, 55, 16, 10]):
        ws.column_dimensions[col].width = w
    sm = wb.create_sheet("Summary")
    sm.append(["Metric", "Value"])
    sm.append(["ShowCount", '=COUNTIF(Order[Skip],"Show")'])
    sm.append(["SkipCount", '=COUNTIF(Order[Skip],"Skip")'])
    header_row(sm, 2)
    wb.save(path)


def chrome(c, logo: Path):
    c.setFillColor(white)
    c.rect(0, NOTES_H, SLIDE_W, SLIDE_H, fill=1, stroke=0)
    c.setFillColor(GREEN)
    c.rect(0, PAGE_H - 0.12 * cm, SLIDE_W, 0.12 * cm, fill=1, stroke=0)
    c.drawImage(str(logo), SLIDE_W - 1.35 * inch, PAGE_H - 1.15 * inch, width=0.85 * inch, height=0.85 * inch, mask="auto")
    c.setFillColor(MUTED)
    c.setFont("Roboto", 12)
    c.drawString(0.70 * inch, NOTES_H + 0.28 * inch, "Solar Farm Operations")
    c.drawRightString(SLIDE_W - 0.55 * inch, NOTES_H + 0.28 * inch, str(c.getPageNumber()))


def notes_band(c, text: str):
    c.setFillColor(HexColor("#F1F3F4"))
    c.rect(0, 0, SLIDE_W, NOTES_H, fill=1, stroke=0)
    c.setFillColor(GREEN)
    c.setFont("Roboto-Bold", 11)
    c.drawString(0.55 * inch, NOTES_H - 0.35 * inch, "Speaker notes")
    c.setFillColor(BODY)
    c.setFont("Roboto", 11)
    words = text.split()
    lines, cur = [], ""
    for w in words:
        trial = (cur + " " + w).strip()
        if c.stringWidth(trial, "Roboto", 11) < SLIDE_W - 1.2 * inch:
            cur = trial
        else:
            lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    y = NOTES_H - 0.65 * inch
    for line in lines[:5]:
        c.drawString(0.55 * inch, y, line)
        y -= 0.28 * inch


def title(c, text: str):
    c.setFillColor(GREEN)
    c.setFont("Roboto-Bold", 28)
    c.drawString(0.70 * inch, PAGE_H - 0.95 * inch, text)


def table_style(data, widths):
    t = RLTable(data, colWidths=widths, rowHeights=[22] * len(data))
    t.setStyle(
        TableStyle(
            [
                ("FONTNAME", (0, 0), (-1, 0), "Roboto-Bold"),
                ("FONTNAME", (0, 1), (-1, -1), "Roboto"),
                ("FONTSIZE", (0, 0), (-1, -1), 12),
                ("TEXTCOLOR", (0, 0), (-1, -1), BODY),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("LINEBELOW", (0, 0), (-1, 0), 2, AMBER),
                ("GRID", (0, 1), (-1, -1), 0.3, GREEN),
            ]
        )
    )
    return t


def card(c, x, y, cw, ch):
    c.setFillColor(AMBER)
    c.setStrokeColor(GREEN)
    c.setLineWidth(1)
    c.roundRect(x, y, cw, ch, 8, fill=1, stroke=1)


def build_pdf(path: Path, logo: Path, array: Path) -> None:
    fonts()
    c = canvas.Canvas(str(path), pagesize=(SLIDE_W, PAGE_H))
    c.setTitle("Solar_Farm_Proposal")
    chrome(c, logo)
    title(c, "Executive Summary")
    card(c, 0.70 * inch, PAGE_H - 3.2 * inch, 4.2 * inch, 1.35 * inch)
    card(c, 5.2 * inch, PAGE_H - 3.2 * inch, 4.2 * inch, 1.35 * inch)
    c.setFillColor(MUTED)
    c.setFont("Roboto", 12)
    c.drawString(0.95 * inch, PAGE_H - 2.15 * inch, "ShowCount")
    c.drawString(5.45 * inch, PAGE_H - 2.15 * inch, "SkipCount")
    c.setFillColor(GREEN)
    c.setFont("Roboto-Bold", 28)
    c.drawString(0.95 * inch, PAGE_H - 2.75 * inch, "6")
    c.drawString(5.45 * inch, PAGE_H - 2.75 * inch, "2")
    notes_band(c, SHOW_NOTES["Executive Summary"])
    c.showPage()

    chrome(c, logo)
    title(c, "Methodology")
    t = table_style(
        [["Check", "Owner", "Gate"], ["Irradiance", "Ops", "Weekly"], ["String health", "Field", "Daily"], ["Inverter", "OEM", "Monthly"]],
        [3.6 * inch, 3.4 * inch, 3.2 * inch],
    )
    tw, th = t.wrap(SLIDE_W, SLIDE_H)
    t.drawOn(c, 0.70 * inch, PAGE_H - 1.3 * inch - th)
    notes_band(c, SHOW_NOTES["Methodology"])
    c.showPage()

    chrome(c, logo)
    title(c, "Case Study Yield")
    t = table_style(
        [["Month", "kWh", "Availability"], ["Jan", "412000", "98%"], ["Feb", "388000", "97%"], ["Mar", "451000", "99%"]],
        [3.2 * inch, 3.6 * inch, 3.4 * inch],
    )
    tw, th = t.wrap(SLIDE_W, SLIDE_H)
    t.drawOn(c, 0.70 * inch, PAGE_H - 1.3 * inch - th)
    notes_band(c, SHOW_NOTES["Case Study Yield"])
    c.showPage()

    chrome(c, logo)
    title(c, "Case Study Array")
    c.drawImage(str(array), 1.4 * inch, NOTES_H + 0.55 * inch, width=10.4 * inch, height=5.0 * inch, mask="auto")
    notes_band(c, SHOW_NOTES["Case Study Array"])
    c.showPage()

    chrome(c, logo)
    title(c, "Case Study Cost")
    c.setFillColor(BODY)
    c.setFont("Roboto", 18)
    y = PAGE_H - 1.7 * inch
    for line in ["Inverter line is the cost spike this quarter.", "Trackers stay on the baseline bid.", "Hold spare modules in the yard store."]:
        c.drawString(0.70 * inch, y, line)
        y -= 0.45 * inch
    notes_band(c, SHOW_NOTES["Case Study Cost"])
    c.showPage()

    chrome(c, logo)
    title(c, "Conclusion")
    c.setFillColor(BODY)
    c.setFont("Roboto", 20)
    c.drawString(0.70 * inch, PAGE_H / 2 + NOTES_H / 2, "Ask: approve the 24 MW interconnect package this cycle.")
    notes_band(c, SHOW_NOTES["Conclusion"])
    c.showPage()
    c.save()


def main():
    ROOT.mkdir(exist_ok=True)
    logo_src = Path("/tmp/solarfarm/GreenEnergy_Logo.png")
    logo = ROOT / "GreenEnergy_Logo.png"
    shutil.copyfile(logo_src, logo)
    array = Path("/tmp/solarfarm/array.jpg")
    make_array(array)
    pptx = ROOT / "Solar_Farm_Proposal.pptx"
    xlsx = ROOT / "slide_order.xlsx"
    pdf = ROOT / "Solar_Farm_Proposal_Restyled.pdf"
    sources = ROOT / "SOURCES.txt"
    build_pptx(pptx, array)
    build_xlsx(xlsx)
    build_pdf(pdf, logo, array)
    sources.write_text(
        "GreenEnergy_Logo.png — File:Solar energy.svg — public domain (Open Clip Art Library)\n"
        "https://commons.wikimedia.org/wiki/File:Solar_energy.svg\n"
        "Case Study Array still is a synthetic diagram (no photograph, no PII).\n",
        encoding="utf-8",
    )
    with ZipFile(REPO / "SolarFarm_Assets.zip", "w", ZIP_DEFLATED) as z:
        z.write(pptx, "SolarFarm/Solar_Farm_Proposal.pptx")
        z.write(logo, "SolarFarm/GreenEnergy_Logo.png")
        z.write(sources, "SolarFarm/SOURCES.txt")
    with ZipFile(REPO / "SolarFarm_Expected.zip", "w", ZIP_DEFLATED) as z:
        z.write(xlsx, "SolarFarm/slide_order.xlsx")
        z.write(pdf, "SolarFarm/Solar_Farm_Proposal_Restyled.pdf")
    print("ok slides", len(RAW), "pdf show 6")


if __name__ == "__main__":
    main()
