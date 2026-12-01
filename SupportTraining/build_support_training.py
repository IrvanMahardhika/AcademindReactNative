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
from PIL import Image, ImageDraw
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
BLUE = HexColor("#0066CC")
BODY = HexColor("#202124")
MUTED = HexColor("#5F6368")
CARD = HexColor("#E3F2FD")
SLIDE_W = 13.333 * inch
SLIDE_H = 7.5 * inch
NOTES_H = 2.4 * inch
PAGE_H = SLIDE_H + NOTES_H

# Module, Format, Duration, Description, Exercises, keep
MODULES = [
    ("Welcome quiz", "Interactive", 15, "Short icebreaker on the product map.", "None in live lab.", False),
    ("Policy lecture", "Lecture", 40, "Read-only policy overview.", "None in live lab.", False),
    (
        "Live call handling",
        "Interactive",
        45,
        "Role-play inbound billing calls with a live coach.",
        "Greet and confirm the account. Restate the issue. Offer the next troubleshooting step. Confirm the ticket number. Close the call.",
        True,
    ),
    ("Systems overview", "Lecture", 25, "Walkthrough of the ticket console.", "None in live lab.", False),
    (
        "Ticket triage lab",
        "Interactive",
        30,
        "Sort a mixed queue by severity and next step.",
        "Use a three-column ticket table: Ticket, Severity, Next step.",
        True,
    ),
    ("Knowledge base tour", "Interactive", 20, "Fifteen-minute plus buffer search drill.", "None in live lab.", False),
    (
        "Escalation workshop",
        "Interactive",
        25,
        "Practice the fifteen-minute page and written handoff.",
        "Confirm severity with the playbook. Page the on-call at fifteen minutes. Write the handoff in the ticket.",
        True,
    ),
    ("Closing remarks", "Lecture", 10, "Cohort close and survey.", "None in live lab.", False),
]

KEEP_F = '=IF(AND(ISNUMBER(SEARCH("Interactive",[@Format])),[@Duration]>20),"Keep","Drop")'
NOTES = {
    "cover": "This pack keeps only Interactive modules longer than twenty minutes. Lecture modules and short Interactive modules are Drop.",
    "check": "Module check lists every module from the lesson plan. Keep and Drop come from the Excel Modules table.",
    "keep": "Keep copy shows the description of each retained module. Drop modules do not appear on this slide.",
    "summary": "KeepCount is three hands-on modules. DropCount is five modules cut from live cohort time.",
}


def fonts():
    pdfmetrics.registerFont(TTFont("Roboto", str(FONTS / "Roboto-Regular.ttf")))
    pdfmetrics.registerFont(TTFont("Roboto-Bold", str(FONTS / "Roboto-Bold.ttf")))


def make_logo(path: Path) -> None:
    im = Image.new("RGBA", (512, 512), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle([16, 16, 496, 496], radius=64, fill=(0, 102, 204, 255))
    d.ellipse([150, 90, 362, 280], outline=(255, 255, 255, 255), width=28)
    d.arc([120, 240, 392, 430], 20, 160, fill=(255, 255, 255, 255), width=28)
    d.line([(256, 280), (256, 360)], fill=(255, 255, 255, 255), width=28)
    d.ellipse([228, 360, 284, 416], fill=(255, 255, 255, 255))
    im.save(path)


def add_table_docx(doc: Document, headers: list[str], rows: list[list[str]]) -> None:
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    for i, h in enumerate(headers):
        table.rows[0].cells[i].text = h
    for row in rows:
        cells = table.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = str(val)


def build_source_docx(path: Path) -> None:
    doc = Document()
    t = doc.add_paragraph("Customer Support Operations academy lesson plan")
    t.runs[0].bold = True
    t.runs[0].font.size = Pt(20)
    doc.add_heading("Modules", 1)
    headers = ["Module", "Format", "Duration", "Description", "Exercises"]
    rows = [[m, f, str(d), desc, ex] for m, f, d, desc, ex, _k in MODULES]
    add_table_docx(doc, headers, rows)
    doc.add_heading("Exercises", 1)
    doc.add_paragraph("Hands-on text lives in the Exercises column of the Modules table.")
    doc.save(path)


def build_working_docx(path: Path) -> None:
    doc = Document()
    t = doc.add_paragraph("Customer Support Operations academy lesson plan")
    t.runs[0].bold = True
    t.runs[0].font.size = Pt(20)
    doc.add_heading("Modules", 1)
    keep = [r for r in MODULES if r[5]]
    headers = ["Module", "Format", "Duration", "Description", "Exercises"]
    rows = [[m, f, str(d), desc, ex] for m, f, d, desc, ex, _k in keep]
    add_table_docx(doc, headers, rows)
    doc.add_heading("Exercises", 1)
    doc.add_paragraph("Hands-on text lives in the Exercises column of the Modules table.")
    doc.save(path)


def add_checkbox(paragraph, text: str) -> None:
    run = paragraph.add_run("☐  " + text)
    run.font.size = Pt(12)
    run.font.name = "Calibri"


def build_worksheet_docx(path: Path) -> None:
    doc = Document()
    t = doc.add_paragraph("Student_Worksheet")
    t.runs[0].bold = True
    t.runs[0].font.size = Pt(20)
    doc.add_heading("Live call handling", 1)
    for i, step in enumerate(
        [
            "Greet and confirm the account.",
            "Restate the issue.",
            "Offer the next troubleshooting step.",
            "Confirm the ticket number.",
            "Close the call.",
        ],
        start=1,
    ):
        doc.add_paragraph(f"{i}. {step}")
    doc.add_heading("Ticket triage lab", 1)
    add_table_docx(
        doc,
        ["Ticket", "Severity", "Next step"],
        [
            ["T-101", "High", "Page on-call"],
            ["T-204", "Medium", "Queue to billing"],
            ["T-318", "Low", "Send how-to"],
        ],
    )
    doc.add_heading("Escalation workshop", 1)
    for line in [
        "Confirm severity with the playbook",
        "Page the on-call at fifteen minutes",
        "Write the handoff in the ticket",
    ]:
        p = doc.add_paragraph()
        add_checkbox(p, line)
    doc.save(path)


def header_row(ws, n):
    fill = PatternFill("solid", fgColor="0066CC")
    font = Font(name="Calibri", bold=True, color="FFFFFF")
    for i in range(1, n + 1):
        ws.cell(1, i).fill = fill
        ws.cell(1, i).font = font


def build_xlsx(path: Path) -> None:
    keep = [r for r in MODULES if r[5]]
    drop = [r for r in MODULES if not r[5]]
    rows = keep + drop
    wb = Workbook()
    ws = wb.active
    ws.title = "Modules"
    ws.append(["Module", "Format", "Duration", "Description", "Exercises", "Keep"])
    for i, (m, f, d, desc, ex, _k) in enumerate(rows, start=2):
        ws.append([m, f, d, desc, ex, None])
        ws.cell(i, 6).value = KEEP_F
    header_row(ws, 6)
    last = 1 + len(rows)
    ws.add_table(
        Table(
            displayName="Modules",
            ref=f"A1:F{last}",
            tableStyleInfo=TableStyleInfo(name="TableStyleMedium2", showRowStripes=True),
        )
    )
    for col, w in zip("ABCDEF", [24, 14, 12, 42, 48, 10]):
        ws.column_dimensions[col].width = w
    sm = wb.create_sheet("Summary")
    sm.append(["Metric", "Value"])
    sm.append(["KeepCount", '=COUNTIF(Modules[Keep],"Keep")'])
    sm.append(["DropCount", '=COUNTIF(Modules[Keep],"Drop")'])
    header_row(sm, 2)
    wb.save(path)


def chrome(c, logo: Path):
    c.setFillColor(white)
    c.rect(0, NOTES_H, SLIDE_W, SLIDE_H, fill=1, stroke=0)
    c.drawImage(str(logo), SLIDE_W - 1.35 * inch, PAGE_H - 1.2 * inch, width=0.9 * inch, height=0.9 * inch, mask="auto")
    c.setFillColor(MUTED)
    c.setFont("Roboto", 12)
    c.drawString(0.70 * inch, NOTES_H + 0.28 * inch, "Customer Support Operations")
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
    for line in lines[:5]:
        c.drawString(0.55 * inch, y, line)
        y -= 0.28 * inch


def title(c, text: str, size=24):
    c.setFillColor(BLUE)
    c.setFont("Roboto-Bold", size)
    c.drawString(0.70 * inch, PAGE_H - 0.95 * inch, text)


def table_style(data, widths):
    t = RLTable(data, colWidths=widths, rowHeights=[18] * len(data))
    t.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), BLUE),
                ("TEXTCOLOR", (0, 0), (-1, 0), white),
                ("FONTNAME", (0, 0), (-1, 0), "Roboto-Bold"),
                ("FONTNAME", (0, 1), (-1, -1), "Roboto"),
                ("FONTSIZE", (0, 0), (-1, -1), 9),
                ("TEXTCOLOR", (0, 1), (-1, -1), BODY),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 5),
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


def build_pdf(path: Path, logo: Path) -> None:
    fonts()
    c = canvas.Canvas(str(path), pagesize=(SLIDE_W, PAGE_H))
    c.setTitle("Customer_Support_Training")
    chrome(c, logo)
    title(c, "Customer Support Training", 24)
    c.setFillColor(BODY)
    c.setFont("Roboto", 18)
    c.drawString(0.70 * inch, PAGE_H - 1.5 * inch, "Interactive modules over twenty minutes")
    notes_band(c, NOTES["cover"])
    c.showPage()

    chrome(c, logo)
    title(c, "Module check")
    keep = [r for r in MODULES if r[5]]
    drop = [r for r in MODULES if not r[5]]
    data = [["Module", "Format", "Duration", "Keep"]]
    for m, f, d, _desc, _ex, k in keep + drop:
        data.append([m, f, str(d), "Keep" if k else "Drop"])
    t = table_style(data, [3.4 * inch, 1.8 * inch, 1.4 * inch, 1.2 * inch])
    tw, th = t.wrap(SLIDE_W, SLIDE_H)
    t.drawOn(c, 0.70 * inch, PAGE_H - 1.15 * inch - th)
    notes_band(c, NOTES["check"])
    c.showPage()

    chrome(c, logo)
    title(c, "Keep copy")
    data = [["Module", "Description"]] + [[m, desc] for m, _f, _d, desc, _ex, k in MODULES if k]
    t = table_style(data, [3.2 * inch, 8.6 * inch])
    tw, th = t.wrap(SLIDE_W, SLIDE_H)
    t.drawOn(c, 0.70 * inch, PAGE_H - 1.25 * inch - th)
    notes_band(c, NOTES["keep"])
    c.showPage()

    chrome(c, logo)
    title(c, "Summary")
    card(c, 0.70 * inch, PAGE_H - 3.2 * inch, 4.2 * inch, 1.35 * inch)
    card(c, 5.2 * inch, PAGE_H - 3.2 * inch, 4.2 * inch, 1.35 * inch)
    c.setFillColor(MUTED)
    c.setFont("Roboto", 12)
    c.drawString(0.95 * inch, PAGE_H - 2.15 * inch, "KeepCount")
    c.drawString(5.45 * inch, PAGE_H - 2.15 * inch, "DropCount")
    c.setFillColor(BLUE)
    c.setFont("Roboto-Bold", 28)
    c.drawString(0.95 * inch, PAGE_H - 2.75 * inch, "3")
    c.drawString(5.45 * inch, PAGE_H - 2.75 * inch, "5")
    notes_band(c, NOTES["summary"])
    c.showPage()
    c.save()


def main():
    ROOT.mkdir(exist_ok=True)
    logo = ROOT / "company_logo.png"
    make_logo(logo)
    src = ROOT / "lesson_plan.docx"
    working = ROOT / "lesson_plan_working.docx"
    xlsx = ROOT / "module_register.xlsx"
    pdf = ROOT / "customer_support_training_deck.pdf"
    ws = ROOT / "student_worksheet.docx"
    sources = ROOT / "SOURCES.txt"
    build_source_docx(src)
    build_working_docx(working)
    build_xlsx(xlsx)
    build_pdf(pdf, logo)
    build_worksheet_docx(ws)
    sources.write_text(
        "company_logo.png — original geometric headset mark in #0066CC, released for this pack (no photograph, no PII).\n"
        "Lesson plan modules and names are fictional.\n",
        encoding="utf-8",
    )
    with ZipFile(REPO / "SupportTraining_Assets.zip", "w", ZIP_DEFLATED) as z:
        z.write(src, "SupportTraining/lesson_plan.docx")
        z.write(logo, "SupportTraining/company_logo.png")
        z.write(sources, "SupportTraining/SOURCES.txt")
    with ZipFile(REPO / "SupportTraining_Expected.zip", "w", ZIP_DEFLATED) as z:
        z.write(working, "SupportTraining/lesson_plan_working.docx")
        z.write(xlsx, "SupportTraining/module_register.xlsx")
        z.write(pdf, "SupportTraining/customer_support_training_deck.pdf")
        z.write(ws, "SupportTraining/student_worksheet.docx")
    print("ok keep", sum(1 for r in MODULES if r[5]), "drop", sum(1 for r in MODULES if not r[5]))


if __name__ == "__main__":
    main()
