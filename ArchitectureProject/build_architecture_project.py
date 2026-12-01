#!/usr/bin/env python3
from __future__ import annotations

from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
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
NAVY = HexColor("#1B3A4B")
BODY = HexColor("#202124")
MUTED = HexColor("#5F6368")
SLIDE_W = 13.333 * inch
SLIDE_H = 7.5 * inch
NOTES_H = 2.4 * inch
PAGE_H = SLIDE_H + NOTES_H

# file, folder, title, notes, keep, kind
SLIDES = [
    ("Site_Analysis.pptx", "Site", "Site context", "APPROVED for client review. North court remains.", True, "site"),
    ("Site_Analysis.pptx", "Site", "Parking counts", "Internal only. Do not present.", False, "drop_text"),
    ("Concept_Design_Phase1.pptx", "Phase1", "Old massing", "Draft massing. Hold from the client.", False, "drop_text"),
    ("Concept_Design_Phase1.pptx", "Phase1", "Massing option", "approved — ship this still.", True, "massing"),
    ("Structural_System_Options.pptx", "Structure", "Frame option A", "APPROVED frame. Concrete + steel hybrid.", True, "frame"),
    ("Structural_System_Options.pptx", "Structure", "Rejected core", "Rejected core. Not for the client.", False, "drop_text"),
    ("Material_Board_Options.pptx", "Materials", "Material palette", "APPROVED palette. Limestone and oak.", True, "palette"),
    ("Material_Board_Options.pptx", "Materials", "Discarded veneer", "Sample veneer. Do not show.", False, "drop_text"),
    ("Client_Feedback_Summary.pptx", "Feedback", "Parking lot notes", "Side comments only. Skip in the deck.", False, "drop_text"),
    ("Client_Feedback_Summary.pptx", "Feedback", "Signed comments", "APPROVED comments. Client signed the list.", True, "comments"),
]

NEW_NOTES = {
    "Site context": "The approved site still shows the north court the client signed.",
    "Massing option": "The approved massing still is the volume for the review.",
    "Frame option A": "The approved frame table is the concrete and steel hybrid.",
    "Material palette": "The approved palette is limestone and oak.",
    "Appendix": "Appendix opens the signed client feedback block.",
    "Signed comments": "The approved comments table is the list the client signed.",
}

KEEP_ORDER = ["Site context", "Massing option", "Frame option A", "Material palette", "Signed comments"]


def rgb(h: str) -> RGBColor:
    h = h.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def fonts():
    pdfmetrics.registerFont(TTFont("Roboto", str(FONTS / "Roboto-Regular.ttf")))
    pdfmetrics.registerFont(TTFont("Roboto-Bold", str(FONTS / "Roboto-Bold.ttf")))


def make_still(path: Path, kind: str) -> None:
    im = Image.new("RGB", (1600, 900), (230, 232, 228))
    d = ImageDraw.Draw(im)
    try:
        font = ImageFont.truetype(str(FONTS / "Roboto-Bold.ttf"), 48)
        small = ImageFont.truetype(str(FONTS / "Roboto-Regular.ttf"), 28)
    except OSError:
        font = small = ImageFont.load_default()
    if kind == "site":
        d.rectangle([80, 80, 1520, 820], fill=(186, 199, 176))
        d.rectangle([200, 200, 700, 700], fill=(201, 184, 154))
        d.ellipse([900, 250, 1400, 750], fill=(120, 148, 122))
        d.text((120, 100), "North court", fill=(27, 58, 75), font=font)
        d.text((120, 170), "Site still", fill=(27, 58, 75), font=small)
    elif kind == "massing":
        d.rectangle([200, 350, 500, 800], fill=(90, 110, 120))
        d.rectangle([520, 220, 900, 800], fill=(70, 92, 104))
        d.rectangle([920, 400, 1300, 800], fill=(110, 128, 136))
        d.text((200, 80), "Massing option", fill=(27, 58, 75), font=font)
    elif kind == "palette":
        d.rectangle([120, 200, 620, 780], fill=(214, 201, 176))
        d.rectangle([680, 200, 1180, 780], fill=(166, 124, 82))
        d.text((120, 80), "Limestone", fill=(27, 58, 75), font=font)
        d.text((680, 80), "Oak", fill=(27, 58, 75), font=font)
    else:
        d.text((80, 400), kind, fill=(27, 58, 75), font=font)
    im.save(path, quality=90)


def add_title(slide, text: str, color: RGBColor) -> None:
    box = slide.shapes.add_textbox(Inches(0.7), Inches(0.35), Inches(12), Inches(0.6))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.name = "Calibri"
    run.font.size = Pt(28)
    run.font.bold = True
    run.font.color.rgb = color


def add_notes(slide, text: str) -> None:
    slide.notes_slide.notes_text_frame.text = text


def add_picture_slide(prs, title: str, img: Path, caption: str, notes: str) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_title(slide, title, rgb("1B3A4B"))
    slide.shapes.add_picture(str(img), Inches(1.2), Inches(1.2), width=Inches(10.8), height=Inches(5.4))
    cap = slide.shapes.add_textbox(Inches(1.2), Inches(6.65), Inches(10.8), Inches(0.4))
    r = cap.text_frame.paragraphs[0].add_run()
    r.text = caption
    r.font.size = Pt(14)
    r.font.color.rgb = rgb("5F6368")
    add_notes(slide, notes)


def add_table_slide(prs, title: str, headers: list[str], rows: list[list[str]], notes: str) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_title(slide, title, rgb("1B3A4B"))
    table = slide.shapes.add_table(1 + len(rows), len(headers), Inches(0.7), Inches(1.3), Inches(12), Inches(2.4)).table
    data = [headers] + rows
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            cell = table.cell(i, j)
            cell.text = val
            run = cell.text_frame.paragraphs[0].runs[0]
            run.font.size = Pt(14)
            run.font.bold = i == 0
    add_notes(slide, notes)


def add_drop_slide(prs, title: str, body: str, notes: str) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_title(slide, title, rgb("5F6368"))
    box = slide.shapes.add_textbox(Inches(0.7), Inches(2.2), Inches(12), Inches(2))
    r = box.text_frame.paragraphs[0].add_run()
    r.text = body
    r.font.size = Pt(18)
    add_notes(slide, notes)


def build_source_pptx(folder: Path, filename: str, items: list) -> None:
    folder.mkdir(parents=True, exist_ok=True)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    img_dir = Path("/tmp/arch")
    img_dir.mkdir(exist_ok=True)
    for title, notes, keep, kind in items:
        if kind == "site":
            p = img_dir / "site.jpg"
            make_still(p, "site")
            add_picture_slide(prs, title, p, "North court, looking east.", notes)
        elif kind == "massing":
            p = img_dir / "massing.jpg"
            make_still(p, "massing")
            add_picture_slide(prs, title, p, "Approved massing volume.", notes)
        elif kind == "palette":
            p = img_dir / "palette.jpg"
            make_still(p, "palette")
            add_picture_slide(prs, title, p, "Limestone field and oak lining.", notes)
        elif kind == "frame":
            add_table_slide(
                prs,
                title,
                ["Member", "Material", "Span"],
                [["Grid A", "Concrete core", "9 m"], ["Grid B", "Steel hybrid", "12 m"], ["Roof", "Steel truss", "18 m"]],
                notes,
            )
        elif kind == "comments":
            add_table_slide(
                prs,
                title,
                ["Item", "Client note", "Status"],
                [["Court", "Keep the north court open", "Signed"], ["Palette", "Limestone and oak", "Signed"], ["Frame", "Hybrid OK", "Signed"]],
                notes,
            )
        else:
            add_drop_slide(prs, title, "Internal working slide. Not for the client deck.", notes)
    prs.save(folder / filename)


def header_row(ws, n):
    fill = PatternFill("solid", fgColor="1B3A4B")
    font = Font(name="Calibri", bold=True, color="FFFFFF")
    for i in range(1, n + 1):
        ws.cell(1, i).fill = fill
        ws.cell(1, i).font = font


def build_xlsx(path: Path) -> None:
    keep = [s for s in SLIDES if s[4]]
    drop = [s for s in SLIDES if not s[4]]
    rows = keep + drop
    wb = Workbook()
    ws = wb.active
    ws.title = "Slides"
    ws.append(["File", "SlideTitle", "NotesText", "Keep"])
    formula = '=IF(ISNUMBER(SEARCH("APPROVED",[@NotesText])),"Keep","Drop")'
    for i, (fn, _fold, title, notes, _k, _kind) in enumerate(rows, start=2):
        ws.append([fn, title, notes, None])
        ws.cell(i, 4).value = formula
    header_row(ws, 4)
    last = 1 + len(rows)
    ws.add_table(
        Table(
            displayName="Slides",
            ref=f"A1:D{last}",
            tableStyleInfo=TableStyleInfo(name="TableStyleMedium2", showRowStripes=True),
        )
    )
    for col, w in zip("ABCD", [32, 22, 55, 10]):
        ws.column_dimensions[col].width = w
    sm = wb.create_sheet("Summary")
    sm.append(["Metric", "Value"])
    sm.append(["KeepCount", '=COUNTIF(Slides[Keep],"Keep")'])
    sm.append(["DropCount", '=COUNTIF(Slides[Keep],"Drop")'])
    header_row(sm, 2)
    wb.save(path)


def chrome(c):
    c.setFillColor(white)
    c.rect(0, NOTES_H, SLIDE_W, SLIDE_H, fill=1, stroke=0)
    c.setFillColor(NAVY)
    c.rect(0, PAGE_H - 0.12 * cm, SLIDE_W, 0.12 * cm, fill=1, stroke=0)
    c.setFillColor(MUTED)
    c.setFont("Roboto", 12)
    c.drawString(0.70 * inch, NOTES_H + 0.28 * inch, "Client Presentation Operations")
    c.drawRightString(SLIDE_W - 0.55 * inch, NOTES_H + 0.28 * inch, str(c.getPageNumber()))


def notes_band(c, text: str):
    c.setFillColor(HexColor("#F1F3F4"))
    c.rect(0, 0, SLIDE_W, NOTES_H, fill=1, stroke=0)
    c.setFillColor(NAVY)
    c.setFont("Roboto-Bold", 11)
    c.drawString(0.55 * inch, NOTES_H - 0.35 * inch, "Speaker notes")
    c.setFillColor(BODY)
    c.setFont("Roboto", 11)
    c.drawString(0.55 * inch, NOTES_H - 0.7 * inch, text)


def title(c, text: str):
    c.setFillColor(NAVY)
    c.setFont("Roboto-Bold", 28)
    c.drawString(0.70 * inch, PAGE_H - 0.95 * inch, text)


def table_style(data, widths):
    t = RLTable(data, colWidths=widths, rowHeights=[22] * len(data))
    t.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), NAVY),
                ("TEXTCOLOR", (0, 0), (-1, 0), white),
                ("FONTNAME", (0, 0), (-1, 0), "Roboto-Bold"),
                ("FONTNAME", (0, 1), (-1, -1), "Roboto"),
                ("FONTSIZE", (0, 0), (-1, -1), 11),
                ("TEXTCOLOR", (0, 1), (-1, -1), BODY),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("GRID", (0, 0), (-1, -1), 0.4, NAVY),
            ]
        )
    )
    return t


def build_pdf(path: Path, imgs: dict[str, Path]) -> None:
    fonts()
    c = canvas.Canvas(str(path), pagesize=(SLIDE_W, PAGE_H))
    c.setTitle("Client_Presentation_Deck")

    def page_img(ttl, img, caption, note):
        chrome(c)
        title(c, ttl)
        c.drawImage(str(img), 1.2 * inch, NOTES_H + 0.7 * inch, width=10.8 * inch, height=4.8 * inch, preserveAspectRatio=True, mask="auto")
        c.setFillColor(MUTED)
        c.setFont("Roboto", 14)
        c.drawString(1.2 * inch, NOTES_H + 0.45 * inch, caption)
        notes_band(c, note)
        c.showPage()

    page_img("Site context", imgs["site"], "North court, looking east.", NEW_NOTES["Site context"])
    page_img("Massing option", imgs["massing"], "Approved massing volume.", NEW_NOTES["Massing option"])

    chrome(c)
    title(c, "Frame option A")
    t = table_style(
        [["Member", "Material", "Span"], ["Grid A", "Concrete core", "9 m"], ["Grid B", "Steel hybrid", "12 m"], ["Roof", "Steel truss", "18 m"]],
        [3.4 * inch, 4.2 * inch, 2.6 * inch],
    )
    tw, th = t.wrap(SLIDE_W, SLIDE_H)
    t.drawOn(c, 0.70 * inch, PAGE_H - 1.3 * inch - th)
    notes_band(c, NEW_NOTES["Frame option A"])
    c.showPage()

    page_img("Material palette", imgs["palette"], "Limestone field and oak lining.", NEW_NOTES["Material palette"])

    chrome(c)
    title(c, "Appendix")
    c.setFillColor(BODY)
    c.setFont("Roboto", 18)
    c.drawString(0.70 * inch, PAGE_H / 2 + NOTES_H / 2, "Client feedback")
    notes_band(c, NEW_NOTES["Appendix"])
    c.showPage()

    chrome(c)
    title(c, "Signed comments")
    t = table_style(
        [["Item", "Client note", "Status"], ["Court", "Keep the north court open", "Signed"], ["Palette", "Limestone and oak", "Signed"], ["Frame", "Hybrid OK", "Signed"]],
        [2.2 * inch, 6.4 * inch, 2.0 * inch],
    )
    tw, th = t.wrap(SLIDE_W, SLIDE_H)
    t.drawOn(c, 0.70 * inch, PAGE_H - 1.3 * inch - th)
    notes_band(c, NEW_NOTES["Signed comments"])
    c.showPage()
    c.save()


def main():
    ROOT.mkdir(exist_ok=True)
    by_file: dict[str, list] = {}
    for fn, folder, title, notes, keep, kind in SLIDES:
        by_file.setdefault((fn, folder), []).append((title, notes, keep, kind))
    for (fn, folder), items in by_file.items():
        build_source_pptx(ROOT / folder, fn, items)
    (ROOT / "Archive").mkdir(exist_ok=True)
    imgs = {
        "site": Path("/tmp/arch/site.jpg"),
        "massing": Path("/tmp/arch/massing.jpg"),
        "palette": Path("/tmp/arch/palette.jpg"),
    }
    xlsx = ROOT / "slide_register.xlsx"
    pdf = ROOT / "Client_Presentation_Deck.pdf"
    sources = ROOT / "SOURCES.txt"
    build_xlsx(xlsx)
    build_pdf(pdf, imgs)
    sources.write_text(
        "Site, massing, and palette stills are synthetic diagrams (no photographs, no PII).\n"
        "Structure and feedback tables are fictional.\n",
        encoding="utf-8",
    )
    with ZipFile(REPO / "ArchitectureProject_Assets.zip", "w", ZIP_DEFLATED) as z:
        for (fn, folder), _items in by_file.items():
            z.write(ROOT / folder / fn, f"ArchitectureProject/{folder}/{fn}")
        z.writestr("ArchitectureProject/Archive/", "")
        z.write(sources, "ArchitectureProject/SOURCES.txt")
    with ZipFile(REPO / "ArchitectureProject_Expected.zip", "w", ZIP_DEFLATED) as z:
        z.write(xlsx, "ArchitectureProject/slide_register.xlsx")
        z.write(pdf, "ArchitectureProject/Client_Presentation_Deck.pdf")
        for (fn, folder), _items in by_file.items():
            z.write(ROOT / folder / fn, f"ArchitectureProject/Archive/{fn}")
    print("ok keep", sum(1 for s in SLIDES if s[4]), "drop", sum(1 for s in SLIDES if not s[4]))


if __name__ == "__main__":
    main()
