#!/usr/bin/env python3
from __future__ import annotations

import shutil
from datetime import date, timedelta
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document
from docx.shared import Pt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo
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
BLUE = HexColor("#1565C0")
HEAD_FILL = HexColor("#1565C0")
BODY = HexColor("#202124")
MUTED = HexColor("#5F6368")
CARD = HexColor("#E3F2FD")
HIGH = HexColor("#FFEBEE")
SLIDE_W = 13.333 * inch
SLIDE_H = 7.5 * inch
NOTES_H = 2.4 * inch
PAGE_H = SLIDE_H + NOTES_H
MEETING = date(2024, 3, 12)
WINDOW = timedelta(days=14)

ATTENDEES = [
    ("Dana Ruiz", "Product"),
    ("Omar Blake", "Engineering"),
    ("Priya Shah", "Analytics"),
    ("Lee Santos", "Facilitator"),
]
AGENDA = [
    ("Charter and sponsors", "Dana Ruiz"),
    ("Environments", "Omar Blake"),
    ("Measurement", "Priya Shah"),
]
DECISIONS = [
    ("Scope", "Lock v1 to checkout and account; no marketplace this cycle."),
    ("Cadence", "Standup Tuesday 10:00 in the same room."),
    ("Tools", "Track actions in the recap workbook this cycle."),
]
# Source: table vs notes. Owner, Description, Due
TABLE_ACTIONS = [
    ("Dana Ruiz", "Send charter to sponsors", date(2024, 3, 18)),
    ("Omar Blake", "Book staging environment", date(2024, 3, 22)),
    ("Priya Shah", "Draft RACI", date(2024, 4, 5)),
    ("Dana Ruiz", "Schedule design critique", date(2024, 3, 25)),
]
NOTE_ACTIONS = [
    ("Omar Blake", "Confirm vendor NDA", date(2024, 3, 20)),
    ("Priya Shah", "Publish kickoff notes", date(2024, 3, 15)),
    ("Omar Blake", "Load sample datasets", date(2024, 4, 2)),
    ("Dana Ruiz", "File budget baseline", date(2024, 4, 10)),
    ("Priya Shah", "Align analytics events", date(2024, 3, 26)),
]


def is_high(due: date) -> bool:
    return due <= MEETING + WINDOW


def all_actions():
    rows = list(TABLE_ACTIONS) + list(NOTE_ACTIONS)
    rows.sort(key=lambda r: (r[0], r[2]))
    return rows


def fonts():
    pdfmetrics.registerFont(TTFont("Roboto", str(FONTS / "Roboto-Regular.ttf")))
    pdfmetrics.registerFont(TTFont("Roboto-Bold", str(FONTS / "Roboto-Bold.ttf")))


def build_docx(path: Path) -> None:
    doc = Document()
    t = doc.add_paragraph("Project kickoff minutes")
    t.runs[0].bold = True
    t.runs[0].font.size = Pt(20)
    doc.add_heading("Attendees", 1)
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    table.rows[0].cells[0].text = "Name"
    table.rows[0].cells[1].text = "Role"
    for name, role in ATTENDEES:
        c = table.add_row().cells
        c[0].text, c[1].text = name, role
    doc.add_heading("Agenda", 1)
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    table.rows[0].cells[0].text = "Topic"
    table.rows[0].cells[1].text = "Owner"
    for topic, owner in AGENDA:
        c = table.add_row().cells
        c[0].text, c[1].text = topic, owner
    doc.add_heading("Decisions", 1)
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    table.rows[0].cells[0].text = "Decision"
    table.rows[0].cells[1].text = "Detail"
    for d, detail in DECISIONS:
        c = table.add_row().cells
        c[0].text, c[1].text = d, detail
    doc.add_heading("Notes", 1)
    doc.add_paragraph(
        "Dana walked the charter. Staging is not booked. Analytics wants events named before the first sprint."
    )
    doc.add_paragraph(
        "ACTION: Omar Blake — Confirm vendor NDA — due 2024-03-20"
    )
    doc.add_paragraph(
        "Lee asked for notes in the shared drive the same week."
    )
    doc.add_paragraph(
        "ACTION: Priya Shah — Publish kickoff notes — due 2024-03-15"
    )
    doc.add_paragraph(
        "Sample datasets are still on Omar's laptop."
    )
    doc.add_paragraph(
        "ACTION: Omar Blake — Load sample datasets — due 2024-04-02"
    )
    doc.add_paragraph(
        "Finance wants a baseline even if the full budget lands later."
    )
    doc.add_paragraph(
        "ACTION: Dana Ruiz — File budget baseline — due 2024-04-10"
    )
    doc.add_paragraph(
        "Priya will match checkout events to the RACI after the draft exists."
    )
    doc.add_paragraph(
        "ACTION: Priya Shah — Align analytics events — due 2024-03-26"
    )
    doc.add_heading("Action log", 1)
    doc.add_paragraph("Partial log captured during the meeting. More items sit as ACTION lines under Notes.")
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    for i, h in enumerate(["Owner", "Description", "Due Date"]):
        table.rows[0].cells[i].text = h
    for owner, desc, due in TABLE_ACTIONS:
        c = table.add_row().cells
        c[0].text = owner
        c[1].text = desc
        c[2].text = due.isoformat()
    doc.add_heading("Meeting date", 1)
    doc.add_paragraph("2024-03-12")
    doc.save(path)


def header_row(ws, n, fill="1565C0"):
    fill_c = PatternFill("solid", fgColor=fill)
    font = Font(name="Calibri", bold=True, color="FFFFFF")
    for i in range(1, n + 1):
        ws.cell(1, i).fill = fill_c
        ws.cell(1, i).font = font


def build_xlsx(path: Path) -> None:
    rows = all_actions()
    wb = Workbook()
    ws = wb.active
    ws.title = "Actions"
    ws.append(["Owner", "Description", "Due Date", "Priority"])
    for i, (owner, desc, due) in enumerate(rows, start=2):
        ws.append([owner, desc, due, None])
        ws.cell(i, 3).number_format = "YYYY-MM-DD"
        ws.cell(i, 4).value = '=IF(([@[Due Date]]-Control!$B$1)<=14,"High","Normal")'
    header_row(ws, 4)
    last = 1 + len(rows)
    ws.add_table(
        Table(
            displayName="Actions",
            ref=f"A1:D{last}",
            tableStyleInfo=TableStyleInfo(name="TableStyleMedium2", showRowStripes=True),
        )
    )
    ctrl = wb.create_sheet("Control")
    ctrl["A1"] = "MeetingDate"
    ctrl["B1"] = MEETING
    ctrl["B1"].number_format = "YYYY-MM-DD"
    sm = wb.create_sheet("Summary")
    sm.append(["Metric", "Value"])
    sm.append(["ItemCount", f"=COUNTA(Actions[Description])"])
    sm.append(["HighCount", '=COUNTIF(Actions[Priority],"High")'])
    header_row(sm, 2)
    wb.save(path)


def chrome(c):
    c.setFillColor(white)
    c.rect(0, NOTES_H, SLIDE_W, SLIDE_H, fill=1, stroke=0)
    c.setFillColor(BLUE)
    c.rect(0, PAGE_H - 0.12 * cm, SLIDE_W, 0.12 * cm, fill=1, stroke=0)
    c.setFillColor(MUTED)
    c.setFont("Roboto", 12)
    c.drawString(0.70 * inch, NOTES_H + 0.28 * inch, "Project Kickoff Operations")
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


def title(c, text: str, size=28):
    c.setFillColor(BLUE)
    c.setFont("Roboto-Bold", size)
    c.drawString(0.70 * inch, PAGE_H - 0.95 * inch, text)


def table_style(data, widths, high_rows=None):
    high_rows = high_rows or []
    rh = [20] * len(data)
    t = RLTable(data, colWidths=widths, rowHeights=rh)
    cmds = [
        ("BACKGROUND", (0, 0), (-1, 0), HEAD_FILL),
        ("TEXTCOLOR", (0, 0), (-1, 0), white),
        ("FONTNAME", (0, 0), (-1, 0), "Roboto-Bold"),
        ("FONTNAME", (0, 1), (-1, -1), "Roboto"),
        ("FONTSIZE", (0, 0), (-1, -1), 11),
        ("TEXTCOLOR", (0, 1), (-1, -1), BODY),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("GRID", (0, 0), (-1, -1), 0.4, BLUE),
    ]
    for r in high_rows:
        cmds.append(("BACKGROUND", (0, r), (-1, r), HIGH))
    t.setStyle(TableStyle(cmds))
    return t


def card(c, x, y, cw, ch):
    c.setFillColor(CARD)
    c.setStrokeColor(BLUE)
    c.setLineWidth(1)
    c.roundRect(x, y, cw, ch, 8, fill=1, stroke=1)


NOTES = {
    "cover": "This recap signs off the kickoff for Project Kickoff Operations. The deck tracks actions that fall inside fourteen days of the meeting date.",
    "overview": "Overview lists who was in the room and who owns each agenda topic. Those names match the owners on the action table.",
    "summary": "Summary states nine extracted actions and six High items. High means the due date is at most fourteen days after 2024-03-12.",
    "detail": "Detail groups every action by owner with due date and priority. High rows use the light red fill so standup can scan them first.",
    "decisions": "Decisions records what the room already locked. The standup can treat this table as signed.",
}


def build_pdf(path: Path) -> None:
    fonts()
    c = canvas.Canvas(str(path), pagesize=(SLIDE_W, PAGE_H))
    c.setTitle("Project_Kickoff_Recap_Deck")
    rows = all_actions()
    high_n = sum(1 for r in rows if is_high(r[2]))

    chrome(c)
    c.setFillColor(BLUE)
    c.setFont("Roboto-Bold", 32)
    c.drawString(0.70 * inch, PAGE_H / 2 + NOTES_H / 2 + 0.2 * inch, "Project Kickoff Recap")
    c.setFillColor(MUTED)
    c.setFont("Roboto", 18)
    c.drawString(0.70 * inch, PAGE_H / 2 + NOTES_H / 2 - 0.25 * inch, "Actions due inside fourteen days")
    notes_band(c, NOTES["cover"])
    c.showPage()

    chrome(c)
    title(c, "Overview")
    t1 = table_style([["Name", "Role"]] + [list(a) for a in ATTENDEES], [2.6 * inch, 3.0 * inch])
    tw, th = t1.wrap(SLIDE_W, SLIDE_H)
    t1.drawOn(c, 0.70 * inch, PAGE_H - 1.2 * inch - th)
    t2 = table_style([["Topic", "Owner"]] + [list(a) for a in AGENDA], [3.4 * inch, 2.4 * inch])
    tw2, th2 = t2.wrap(SLIDE_W, SLIDE_H)
    t2.drawOn(c, 7.0 * inch, PAGE_H - 1.2 * inch - th2)
    notes_band(c, NOTES["overview"])
    c.showPage()

    chrome(c)
    title(c, "Summary")
    card(c, 0.70 * inch, PAGE_H - 3.1 * inch, 4.2 * inch, 1.35 * inch)
    card(c, 5.2 * inch, PAGE_H - 3.1 * inch, 4.2 * inch, 1.35 * inch)
    c.setFillColor(MUTED)
    c.setFont("Roboto", 12)
    c.drawString(0.95 * inch, PAGE_H - 2.05 * inch, "ItemCount")
    c.drawString(5.45 * inch, PAGE_H - 2.05 * inch, "HighCount")
    c.setFillColor(BLUE)
    c.setFont("Roboto-Bold", 28)
    c.drawString(0.95 * inch, PAGE_H - 2.65 * inch, str(len(rows)))
    c.drawString(5.45 * inch, PAGE_H - 2.65 * inch, str(high_n))
    notes_band(c, NOTES["summary"])
    c.showPage()

    chrome(c)
    title(c, "Detail")
    data = [["Owner", "Description", "Due Date", "Priority"]]
    high_idx = []
    for i, (owner, desc, due) in enumerate(rows, start=1):
        pri = "High" if is_high(due) else "Normal"
        data.append([owner, desc, due.isoformat(), pri])
        if pri == "High":
            high_idx.append(i)
    t = table_style(data, [2.2 * inch, 4.6 * inch, 1.6 * inch, 1.4 * inch], high_idx)
    tw, th = t.wrap(SLIDE_W, SLIDE_H)
    t.drawOn(c, 0.70 * inch, PAGE_H - 1.15 * inch - th)
    notes_band(c, NOTES["detail"])
    c.showPage()

    chrome(c)
    title(c, "Decisions")
    t = table_style([["Decision", "Detail"]] + [list(d) for d in DECISIONS], [2.2 * inch, 9.6 * inch])
    tw, th = t.wrap(SLIDE_W, SLIDE_H)
    t.drawOn(c, 0.70 * inch, PAGE_H - 1.25 * inch - th)
    notes_band(c, NOTES["decisions"])
    c.showPage()
    c.save()


def main():
    ROOT.mkdir(exist_ok=True)
    docx = ROOT / "Project_Kickoff_Meeting_Minutes.docx"
    working = ROOT / "Project_Kickoff_Meeting_Minutes_working.docx"
    xlsx = ROOT / "kickoff_actions.xlsx"
    pdf = ROOT / "Project_Kickoff_Recap_Deck.pdf"
    sources = ROOT / "SOURCES.txt"
    build_docx(docx)
    shutil.copyfile(docx, working)
    build_xlsx(xlsx)
    build_pdf(pdf)
    sources.write_text(
        "Project_Kickoff_Meeting_Minutes.docx — synthetic minutes. Fictional names. No PII.\n",
        encoding="utf-8",
    )
    with ZipFile(REPO / "ProjectKickoff_Assets.zip", "w", ZIP_DEFLATED) as z:
        z.write(docx, "ProjectKickoff/Project_Kickoff_Meeting_Minutes.docx")
        z.write(sources, "ProjectKickoff/SOURCES.txt")
    with ZipFile(REPO / "ProjectKickoff_Expected.zip", "w", ZIP_DEFLATED) as z:
        z.write(working, "ProjectKickoff/Project_Kickoff_Meeting_Minutes_working.docx")
        z.write(xlsx, "ProjectKickoff/kickoff_actions.xlsx")
        z.write(pdf, "ProjectKickoff/Project_Kickoff_Recap_Deck.pdf")
    rows = all_actions()
    print("items", len(rows), "high", sum(1 for r in rows if is_high(r[2])))


if __name__ == "__main__":
    main()
