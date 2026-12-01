#!/usr/bin/env python3
from __future__ import annotations

import shutil
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document
from docx.shared import Pt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Emu, Inches, Pt as PptPt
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
BLUE = HexColor("#1A73E8")
BODY = HexColor("#202124")
MUTED = HexColor("#5F6368")
CARD = HexColor("#E8F0FE")
SLIDE_W = 13.333 * inch
SLIDE_H = 7.5 * inch
NOTES_H = 2.4 * inch
PAGE_H = SLIDE_H + NOTES_H

# Word order: heading, first para, extra notes, keep?
SECTIONS = [
    ("Market context", "Demand stayed uneven across regions.", "Retail lagged; enterprise held.", False),
    ("Immediate Actions", "Freeze the storefront token set this week.", "Design signs the navy header before Friday.", True),
    ("Revenue", "Recurring revenue beat the plan.", "One-time services missed.", False),
    ("ACTION owners", "Kim Hale owns storefront contrast.", "Jordan Voss owns checkout errors.", True),
    ("Risks", "Vendor lag is the top delivery risk.", "Legal review is still open.", False),
    ("Follow-up action items", "Schedule the token redaction check.", "Put the check on the next release train.", True),
    ("Outlook", "Q4 volume is expected to rise.", "Hiring stays frozen.", False),
    ("Appendix", "Extra tables stay out of the briefing.", "Do not paste appendix charts into Slides.", False),
]


def keep_rows():
    return [s for s in SECTIONS if s[3]]


def sorted_headings():
    keep = [s for s in SECTIONS if s[3]]
    drop = [s for s in SECTIONS if not s[3]]
    return keep + drop


NOTES = {
    "cover": "This briefing keeps only Heading 1 sections that contain Action. Capital letters in the heading do not change the Keep result.",
    "heading": "Heading check lists every Heading 1 from the report. Keep and Drop come from the Excel Headings table.",
    "keep": "Keep copy shows the first paragraph of each Keep section. Drop sections do not appear on this slide.",
    "summary": "Summary reports three Keep headings and five Drop headings. Those values match KeepCount and DropCount.",
    "notes": "Notes extract reads ExtraNotes for each Keep row. Each bullet appears on click.",
}


def fonts():
    pdfmetrics.registerFont(TTFont("Roboto", str(FONTS / "Roboto-Regular.ttf")))
    pdfmetrics.registerFont(TTFont("Roboto-Bold", str(FONTS / "Roboto-Bold.ttf")))


def build_docx(path: Path) -> None:
    doc = Document()
    p = doc.add_paragraph("Q3 2024 operations report")
    p.runs[0].bold = True
    p.runs[0].font.size = Pt(20)
    for heading, first, extra, _k in SECTIONS:
        doc.add_heading(heading, 1)
        doc.add_paragraph(first)
        doc.add_paragraph(extra)
    doc.save(path)


def header_row(ws, n):
    fill = PatternFill("solid", fgColor="1A73E8")
    font = Font(name="Calibri", bold=True, color="FFFFFF")
    for i in range(1, n + 1):
        ws.cell(1, i).fill = fill
        ws.cell(1, i).font = font


def build_xlsx(path: Path) -> None:
    rows = sorted_headings()
    wb = Workbook()
    ws = wb.active
    ws.title = "Headings"
    ws.append(["Heading", "Keep", "FirstParagraph", "ExtraNotes"])
    formula = '=IF(ISNUMBER(SEARCH("action",[@Heading])),"Keep","Drop")'
    for i, (heading, first, extra, _k) in enumerate(rows, start=2):
        ws.append([heading, None, first, extra])
        ws.cell(i, 2).value = formula
    header_row(ws, 4)
    last = 1 + len(rows)
    ws.add_table(
        Table(
            displayName="Headings",
            ref=f"A1:D{last}",
            tableStyleInfo=TableStyleInfo(name="TableStyleMedium2", showRowStripes=True),
        )
    )
    for col, w in zip("ABCD", [28, 10, 48, 52]):
        ws.column_dimensions[col].width = w
    sm = wb.create_sheet("Summary")
    sm.append(["Metric", "Value"])
    sm.append(["KeepCount", '=COUNTIF(Headings[Keep],"Keep")'])
    sm.append(["DropCount", '=COUNTIF(Headings[Keep],"Drop")'])
    header_row(sm, 2)
    wb.save(path)


def chrome(c):
    c.setFillColor(white)
    c.rect(0, NOTES_H, SLIDE_W, SLIDE_H, fill=1, stroke=0)
    c.setFillColor(BLUE)
    c.rect(0, PAGE_H - 0.12 * cm, SLIDE_W, 0.12 * cm, fill=1, stroke=0)
    c.setFillColor(MUTED)
    c.setFont("Roboto", 12)
    c.drawString(0.70 * inch, NOTES_H + 0.28 * inch, "Q3 Briefing Operations")
    c.drawRightString(SLIDE_W - 0.55 * inch, NOTES_H + 0.28 * inch, str(c.getPageNumber()))


def notes_band(c, text: str):
    c.setFillColor(HexColor("#F1F3F4"))
    c.rect(0, 0, SLIDE_W, NOTES_H, fill=1, stroke=0)
    c.setFillColor(BLUE)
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
    for line in lines[:6]:
        c.drawString(0.55 * inch, y, line)
        y -= 0.28 * inch


def title(c, text: str):
    c.setFillColor(BLUE)
    c.setFont("Roboto-Bold", 28)
    c.drawString(0.70 * inch, PAGE_H - 0.95 * inch, text)


def table_style(data, widths):
    t = RLTable(data, colWidths=widths, rowHeights=[20] * len(data))
    t.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), BLUE),
                ("TEXTCOLOR", (0, 0), (-1, 0), white),
                ("FONTNAME", (0, 0), (-1, 0), "Roboto-Bold"),
                ("FONTNAME", (0, 1), (-1, -1), "Roboto"),
                ("FONTSIZE", (0, 0), (-1, -1), 10),
                ("TEXTCOLOR", (0, 1), (-1, -1), BODY),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("GRID", (0, 0), (-1, -1), 0.4, BLUE),
            ]
        )
    )
    return t


def card(c, x, y, cw, ch):
    c.setFillColor(CARD)
    c.setStrokeColor(BLUE)
    c.setLineWidth(1)
    c.roundRect(x, y, cw, ch, 8, fill=1, stroke=1)


def build_pdf(path: Path) -> None:
    fonts()
    c = canvas.Canvas(str(path), pagesize=(SLIDE_W, PAGE_H))
    c.setTitle("Q3_2024_Briefing_Deck")
    chrome(c)
    c.setFillColor(BLUE)
    c.setFont("Roboto-Bold", 32)
    c.drawString(0.70 * inch, PAGE_H / 2 + NOTES_H / 2 + 0.15 * inch, "Q3 2024 Briefing")
    c.setFillColor(MUTED)
    c.setFont("Roboto", 18)
    c.drawString(0.70 * inch, PAGE_H / 2 + NOTES_H / 2 - 0.3 * inch, "Headings that contain Action")
    notes_band(c, NOTES["cover"])
    c.showPage()

    chrome(c)
    title(c, "Heading check")
    data = [["Heading", "Keep"]] + [[h, "Keep" if k else "Drop"] for h, _f, _e, k in sorted_headings()]
    t = table_style(data, [4.8 * inch, 1.6 * inch])
    tw, th = t.wrap(SLIDE_W, SLIDE_H)
    t.drawOn(c, 0.70 * inch, PAGE_H - 1.2 * inch - th)
    notes_band(c, NOTES["heading"])
    c.showPage()

    chrome(c)
    title(c, "Keep copy")
    data = [["Heading", "FirstParagraph"]] + [[h, f] for h, f, _e, _k in keep_rows()]
    t = table_style(data, [3.2 * inch, 8.4 * inch])
    tw, th = t.wrap(SLIDE_W, SLIDE_H)
    t.drawOn(c, 0.70 * inch, PAGE_H - 1.25 * inch - th)
    notes_band(c, NOTES["keep"])
    c.showPage()

    chrome(c)
    title(c, "Summary")
    card(c, 0.70 * inch, PAGE_H - 3.1 * inch, 4.2 * inch, 1.35 * inch)
    card(c, 5.2 * inch, PAGE_H - 3.1 * inch, 4.2 * inch, 1.35 * inch)
    c.setFillColor(MUTED)
    c.setFont("Roboto", 12)
    c.drawString(0.95 * inch, PAGE_H - 2.05 * inch, "KeepCount")
    c.drawString(5.45 * inch, PAGE_H - 2.05 * inch, "DropCount")
    c.setFillColor(BLUE)
    c.setFont("Roboto-Bold", 28)
    c.drawString(0.95 * inch, PAGE_H - 2.65 * inch, "3")
    c.drawString(5.45 * inch, PAGE_H - 2.65 * inch, "5")
    notes_band(c, NOTES["summary"])
    c.showPage()

    chrome(c)
    title(c, "Notes extract")
    c.setFillColor(BODY)
    c.setFont("Roboto", 18)
    y = PAGE_H - 1.6 * inch
    for h, _f, extra, _k in keep_rows():
        c.drawString(0.95 * inch, y, "•  " + h + " — " + extra)
        y -= 0.45 * inch
    notes_band(c, NOTES["notes"])
    c.showPage()
    c.save()


def rgb(h: str) -> RGBColor:
    h = h.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def add_notes(slide, text: str) -> None:
    slide.notes_slide.notes_text_frame.text = text


def style_run(run, size, bold, color):
    run.font.name = "Roboto"
    run.font.size = PptPt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def build_pptx(path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    blue = rgb("1A73E8")
    body = rgb("202124")
    muted = rgb("5F6368")

    def bar(slide):
        sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Emu(int(0.12 * cm)))
        sh.fill.solid()
        sh.fill.fore_color.rgb = blue
        sh.line.fill.background()
        tb = slide.shapes.add_textbox(Inches(0.70), Inches(7.15), Inches(8), Inches(0.28))
        r = tb.text_frame.paragraphs[0].add_run()
        r.text = "Q3 Briefing Operations"
        style_run(r, 12, False, muted)

    s = prs.slides.add_slide(blank)
    bar(s)
    t = s.shapes.add_textbox(Inches(0.70), Inches(3.0), Inches(12), Inches(0.7))
    r = t.text_frame.paragraphs[0].add_run()
    r.text = "Q3 2024 Briefing"
    style_run(r, 32, True, blue)
    t2 = s.shapes.add_textbox(Inches(0.70), Inches(3.7), Inches(12), Inches(0.5))
    r = t2.text_frame.paragraphs[0].add_run()
    r.text = "Headings that contain Action"
    style_run(r, 18, False, muted)
    add_notes(s, NOTES["cover"])

    s = prs.slides.add_slide(blank)
    bar(s)
    t = s.shapes.add_textbox(Inches(0.70), Inches(0.35), Inches(12), Inches(0.5))
    r = t.text_frame.paragraphs[0].add_run()
    r.text = "Heading check"
    style_run(r, 28, True, blue)
    rows, cols = 9, 2
    table = s.shapes.add_table(rows, cols, Inches(0.70), Inches(1.1), Inches(8), Inches(4.6)).table
    data = [["Heading", "Keep"]] + [[h, "Keep" if k else "Drop"] for h, _f, _e, k in sorted_headings()]
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            cell = table.cell(i, j)
            cell.text = val
            p = cell.text_frame.paragraphs[0]
            run = p.runs[0]
            if i == 0:
                style_run(run, 14, True, RGBColor(255, 255, 255))
            else:
                style_run(run, 14, False, body)
    add_notes(s, NOTES["heading"])

    s = prs.slides.add_slide(blank)
    bar(s)
    t = s.shapes.add_textbox(Inches(0.70), Inches(0.35), Inches(12), Inches(0.5))
    r = t.text_frame.paragraphs[0].add_run()
    r.text = "Keep copy"
    style_run(r, 28, True, blue)
    kr = keep_rows()
    table = s.shapes.add_table(1 + len(kr), 2, Inches(0.70), Inches(1.1), Inches(12), Inches(2.4)).table
    data = [["Heading", "FirstParagraph"]] + [[h, f] for h, f, _e, _k in kr]
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            cell = table.cell(i, j)
            cell.text = val
            run = cell.text_frame.paragraphs[0].runs[0]
            style_run(run, 14, i == 0, RGBColor(255, 255, 255) if i == 0 else body)
    add_notes(s, NOTES["keep"])

    s = prs.slides.add_slide(blank)
    bar(s)
    t = s.shapes.add_textbox(Inches(0.70), Inches(0.35), Inches(12), Inches(0.5))
    r = t.text_frame.paragraphs[0].add_run()
    r.text = "Summary"
    style_run(r, 28, True, blue)
    for i, (label, val) in enumerate([("KeepCount", "3"), ("DropCount", "5")]):
        x = Inches(0.70 + i * 4.6)
        sh = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, Inches(1.5), Inches(4.0), Inches(1.4))
        sh.fill.solid()
        sh.fill.fore_color.rgb = rgb("E8F0FE")
        sh.line.color.rgb = blue
        tb = s.shapes.add_textbox(x + Inches(0.2), Inches(1.65), Inches(3.6), Inches(1.1))
        p = tb.text_frame.paragraphs[0]
        run = p.add_run()
        run.text = label
        style_run(run, 12, False, muted)
        p2 = tb.text_frame.add_paragraph()
        run = p2.add_run()
        run.text = val
        style_run(run, 28, True, blue)
    add_notes(s, NOTES["summary"])

    s = prs.slides.add_slide(blank)
    bar(s)
    t = s.shapes.add_textbox(Inches(0.70), Inches(0.35), Inches(12), Inches(0.5))
    r = t.text_frame.paragraphs[0].add_run()
    r.text = "Notes extract"
    style_run(r, 28, True, blue)
    tb = s.shapes.add_textbox(Inches(0.70), Inches(1.2), Inches(12), Inches(4.5))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, (h, _f, extra, _k) in enumerate(keep_rows()):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.level = 0
        run = p.add_run()
        run.text = h + " — " + extra
        style_run(run, 18, False, body)
    add_notes(s, NOTES["notes"])
    prs.save(path)


def main():
    ROOT.mkdir(exist_ok=True)
    docx = ROOT / "Q3_2024_Report.docx"
    working = ROOT / "Q3_2024_Report_working.docx"
    xlsx = ROOT / "heading_register.xlsx"
    pdf = ROOT / "Q3_2024_Briefing_Deck.pdf"
    pptx = ROOT / "Q3_2024_Briefing_Deck.pptx"
    sources = ROOT / "SOURCES.txt"
    build_docx(docx)
    shutil.copyfile(docx, working)
    build_xlsx(xlsx)
    build_pdf(pdf)
    build_pptx(pptx)
    sources.write_text(
        "Q3_2024_Report.docx — synthetic operations report. Fictional names. No PII.\n",
        encoding="utf-8",
    )
    with ZipFile(REPO / "Q3Briefing_Assets.zip", "w", ZIP_DEFLATED) as z:
        z.write(docx, "Q3Briefing/Q3_2024_Report.docx")
        z.write(sources, "Q3Briefing/SOURCES.txt")
    with ZipFile(REPO / "Q3Briefing_Expected.zip", "w", ZIP_DEFLATED) as z:
        z.write(working, "Q3Briefing/Q3_2024_Report_working.docx")
        z.write(xlsx, "Q3Briefing/heading_register.xlsx")
        z.write(pdf, "Q3Briefing/Q3_2024_Briefing_Deck.pdf")
        z.write(pptx, "Q3Briefing/Q3_2024_Briefing_Deck.pptx")
    print("keep", [s[0] for s in keep_rows()], "drop", sum(1 for s in SECTIONS if not s[3]))


if __name__ == "__main__":
    main()
