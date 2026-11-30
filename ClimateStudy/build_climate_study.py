#!/usr/bin/env python3
from __future__ import annotations

import shutil
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Emu, Inches, Pt
from reportlab.lib.colors import HexColor, Color, white, black
from reportlab.lib.units import cm, inch
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from reportlab.platypus import Table, TableStyle

ROOT = Path(__file__).resolve().parent
REPO = ROOT.parent
TMP = Path("/tmp/climatestudy")
FONTS = Path("/tmp/roboto")
BLUE = HexColor("#1B4F72")
BODY = HexColor("#202124")
MUTED = HexColor("#5F6368")
PAGE_W = 13.333 * inch
SLIDE_H = 7.5 * inch
NOTES_H = 2.4 * inch
PAGE_H = SLIDE_H + NOTES_H

NOTES = {
    "Introduction": (
        "This briefing states the working group's question and the evidence trail. "
        "The deck moves from methods to results after this framing."
    ),
    "Method: Sampling": (
        "Sampling defines where and how often air and surface readings were taken. "
        "Those choices set the coverage of every later chart."
    ),
    "Method: Instruments": (
        "Instruments lists the sensors and platforms used in the study. "
        "Calibration ranges in the table are the quality floor for the results."
    ),
    "Method: Quality control": (
        "Quality control lists the checks applied before a reading is kept. "
        "Flagged points never enter the result slides."
    ),
    "Method: Data sources": (
        "Data sources name the public archives behind the three stills. "
        "Each series is public-domain NASA or NOAA data."
    ),
    "Results: Regional summary": (
        "Regional summary states the geographic pattern before the three stills. "
        "Warming and carbon dioxide rise are not uniform by basin."
    ),
    "CO2 Trends": (
        "CO2 Trends shows the long-run atmospheric carbon dioxide record. "
        "The curve is the concentration context for the temperature map."
    ),
    "Global Temperature": (
        "Global Temperature shows the mapped temperature anomaly. "
        "Warm colors mark where the surface ran above the baseline."
    ),
    "Satellite Data": (
        "Satellite Data shows the planetary context from orbit. "
        "Cloud, ocean, and land patterns sit behind the station records."
    ),
    "Discussion": (
        "Discussion ties sampling, instruments, and the three stills into one claim. "
        "The working group can sign off the briefing from this slide."
    ),
}

RAW_ORDER = [
    "Results: Regional summary",
    "Method: Sampling",
    "Method: Instruments",
    "CO2 Trends",
    "Appendix: Extra charts",
    "Introduction",
    "Method: Quality control",
    "Global Temperature",
    "Satellite Data",
    "Discussion",
    "References",
    "Method: Data sources",
]

FINAL_ORDER = [
    "Introduction",
    "Method: Sampling",
    "Method: Instruments",
    "Method: Quality control",
    "Method: Data sources",
    "Results: Regional summary",
    "CO2 Trends",
    "Global Temperature",
    "Satellite Data",
    "Discussion",
]

BULLETS = {
    "Introduction": [
        "Working group needs a signed briefing before the next sitting.",
        "Evidence trail runs methods, then mapped results, then discussion.",
        "Three public-domain NASA stills carry the visual record.",
    ],
    "Method: Sampling": [
        "Marine boundary stations sampled weekly flasks.",
        "Land towers recorded continuous mixing ratios.",
        "Surface boards used the same monthly window as GISS.",
    ],
    "Method: Quality control": [
        "Reject flasks with broken seals or failed blanks.",
        "Flag satellite pixels under heavy cloud.",
        "Keep only series that survive the monthly completeness cut.",
    ],
    "Method: Data sources": [
        "NOAA / NASA SVS Keeling curve for atmospheric CO2.",
        "NASA GISS surface temperature analysis for the anomaly map.",
        "Apollo 17 Blue Marble for the orbital still.",
    ],
    "Results: Regional summary": [
        "High latitudes warmed faster than the tropical oceans.",
        "CO2 continued its seasonal sawtooth on a rising mean.",
        "Orbital color stills match the station geography.",
    ],
    "Discussion": [
        "Methods and stills support the same directional claim.",
        "Appendix tables stay off the presented path.",
        "The working group can accept the briefing as signed.",
    ],
    "Appendix: Extra charts": [
        "Hold extra basin plots off the presented path.",
        "Do not use these panels in the working-group PDF.",
    ],
    "References": [
        "NASA SVS Keeling curve (SVS4962).",
        "NASA GISS temperature 2000-09.",
        "Apollo 17 Blue Marble.",
    ],
}


def fonts():
    pdfmetrics.registerFont(TTFont("Roboto", str(FONTS / "Roboto-Regular.ttf")))
    pdfmetrics.registerFont(TTFont("Roboto-Bold", str(FONTS / "Roboto-Bold.ttf")))


def copy_stills():
    ROOT.mkdir(exist_ok=True)
    shutil.copyfile(TMP / "co2_graph.png", ROOT / "co2_graph.png")
    shutil.copyfile(TMP / "temperature_map.jpg", ROOT / "temperature_map.jpg")
    shutil.copyfile(TMP / "satellite_photo.png", ROOT / "satellite_photo.png")


def placeholder(path: Path, label: str) -> None:
    im = Image.new("RGB", (1280, 720), (210, 214, 218))
    d = ImageDraw.Draw(im)
    d.rectangle([40, 40, 1240, 680], outline=(27, 79, 114), width=4)
    d.text((80, 320), label, fill=(27, 79, 114))
    im.save(path)


def add_title_bullets(prs: Presentation, title: str, bullets: list[str]) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = title
    body = slide.placeholders[1].text_frame
    body.clear()
    for i, line in enumerate(bullets):
        p = body.paragraphs[0] if i == 0 else body.add_paragraph()
        p.text = line
        p.level = 0
        p.font.size = Pt(18)
        p.font.name = "Calibri"


def add_instruments(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "Method: Instruments"
    rows, cols = 4, 3
    table = slide.shapes.add_table(rows, cols, Inches(0.7), Inches(1.8), Inches(12), Inches(3.2)).table
    data = [
        ["Platform", "Sensor", "Range"],
        ["Mauna Loa flask", "NDIR CO2", "300-450 ppm"],
        ["GISS blend", "Surface anomaly", "1880-present"],
        ["Apollo 17", "Hasselblad still", "Full disk"],
    ]
    for r in range(rows):
        for c in range(cols):
            table.cell(r, c).text = data[r][c]


def add_picture_slide(prs: Presentation, title: str, image: Path) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = title
    slide.shapes.add_picture(str(image), Inches(1.6), Inches(1.6), width=Inches(10.0), height=Inches(5.2))


def build_raw_pptx(path: Path) -> None:
    ph_dir = Path("/tmp/climatestudy/placeholders")
    ph_dir.mkdir(exist_ok=True)
    pics = {
        "CO2 Trends": ph_dir / "ph_co2.png",
        "Global Temperature": ph_dir / "ph_temp.png",
        "Satellite Data": ph_dir / "ph_sat.png",
    }
    placeholder(pics["CO2 Trends"], "PLACEHOLDER CO2")
    placeholder(pics["Global Temperature"], "PLACEHOLDER TEMPERATURE")
    placeholder(pics["Satellite Data"], "PLACEHOLDER SATELLITE")

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    builders = {
        "Method: Instruments": lambda: add_instruments(prs),
        "CO2 Trends": lambda: add_picture_slide(prs, "CO2 Trends", pics["CO2 Trends"]),
        "Global Temperature": lambda: add_picture_slide(prs, "Global Temperature", pics["Global Temperature"]),
        "Satellite Data": lambda: add_picture_slide(prs, "Satellite Data", pics["Satellite Data"]),
    }
    for title in RAW_ORDER:
        if title in builders:
            builders[title]()
        else:
            add_title_bullets(prs, title, BULLETS[title])
    prs.save(path)


def fade_image(src: Path, dest: Path, tw: int, th: int) -> None:
    im = Image.open(src).convert("RGB")
    iw, ih = im.size
    scale = max(tw / iw, th / ih)
    nw, nh = max(1, int(iw * scale)), max(1, int(ih * scale))
    im = im.resize((nw, nh), Image.Resampling.LANCZOS)
    left, top = (nw - tw) // 2, (nh - th) // 2
    im = im.crop((left, top, left + tw, top + th))
    white_bg = Image.new("RGB", im.size, (255, 255, 255))
    # 20% transparency => 80% image over white
    Image.blend(white_bg, im, 0.80).save(dest, quality=88)


def chrome(c, w, h_slide):
    c.setFillColor(white)
    c.rect(0, NOTES_H, w, h_slide, fill=1, stroke=0)
    c.setFillColor(BLUE)
    c.rect(0, PAGE_H - 0.12 * cm, w, 0.12 * cm, fill=1, stroke=0)
    c.setFillColor(MUTED)
    c.setFont("Roboto", 12)
    c.drawString(0.55 * inch, NOTES_H + 0.28 * inch, "Climate Study Communications")
    c.drawRightString(w - 0.55 * inch, NOTES_H + 0.28 * inch, str(c.getPageNumber()))


def title_bar(c, title: str):
    c.setFillColor(BLUE)
    c.setFont("Roboto-Bold", 32)
    c.drawString(0.7 * inch, PAGE_H - 0.95 * inch, title)


def bullets_on(c, lines: list[str], y0: float):
    c.setFillColor(BODY)
    c.setFont("Roboto", 16)
    y = y0
    for line in lines:
        c.drawString(0.95 * inch, y, "•  " + line)
        y -= 0.42 * inch


def notes_band(c, text: str):
    c.setFillColor(HexColor("#F1F3F4"))
    c.rect(0, 0, PAGE_W, NOTES_H, fill=1, stroke=0)
    c.setFillColor(BLUE)
    c.setFont("Roboto-Bold", 11)
    c.drawString(0.55 * inch, NOTES_H - 0.35 * inch, "Speaker notes")
    c.setFillColor(BODY)
    c.setFont("Roboto", 11)
    # wrap
    words = text.split()
    lines, cur = [], ""
    for w in words:
        trial = (cur + " " + w).strip()
        if c.stringWidth(trial, "Roboto", 11) < PAGE_W - 1.2 * inch:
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


def build_pdf(path: Path) -> None:
    fonts()
    crop = Path("/tmp/climatestudy/crops")
    crop.mkdir(exist_ok=True)
    w, h_slide = PAGE_W, SLIDE_H
    img_w, img_h = int(10.0 * 72), int(4.6 * 72)
    fade_image(ROOT / "co2_graph.png", crop / "co2.jpg", img_w, img_h)
    fade_image(ROOT / "temperature_map.jpg", crop / "temp.jpg", img_w, img_h)
    fade_image(ROOT / "satellite_photo.png", crop / "sat.jpg", img_w, img_h)

    c = canvas.Canvas(str(path), pagesize=(PAGE_W, PAGE_H))
    c.setTitle("Climate_Study")

    def page(title: str, draw_body):
        chrome(c, w, h_slide)
        title_bar(c, title)
        draw_body()
        notes_band(c, NOTES[title])
        c.showPage()

    page("Introduction", lambda: bullets_on(c, BULLETS["Introduction"], PAGE_H - 1.6 * inch))
    page("Method: Sampling", lambda: bullets_on(c, BULLETS["Method: Sampling"], PAGE_H - 1.6 * inch))

    def instruments():
        data = [
            ["Platform", "Sensor", "Range"],
            ["Mauna Loa flask", "NDIR CO2", "300-450 ppm"],
            ["GISS blend", "Surface anomaly", "1880-present"],
            ["Apollo 17", "Hasselblad still", "Full disk"],
        ]
        t = Table(data, colWidths=[3.6 * inch, 3.4 * inch, 3.2 * inch], rowHeights=[22] * 4)
        t.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), BLUE),
                    ("TEXTCOLOR", (0, 0), (-1, 0), white),
                    ("FONTNAME", (0, 0), (-1, 0), "Roboto-Bold"),
                    ("FONTNAME", (0, 1), (-1, -1), "Roboto"),
                    ("FONTSIZE", (0, 0), (-1, -1), 12),
                    ("TEXTCOLOR", (0, 1), (-1, -1), BODY),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 8),
                    ("GRID", (0, 0), (-1, -1), 0.4, BLUE),
                ]
            )
        )
        tw, th = t.wrap(w, h_slide)
        t.drawOn(c, 0.7 * inch, PAGE_H - 1.3 * inch - th)

    page("Method: Instruments", instruments)
    page("Method: Quality control", lambda: bullets_on(c, BULLETS["Method: Quality control"], PAGE_H - 1.6 * inch))
    page("Method: Data sources", lambda: bullets_on(c, BULLETS["Method: Data sources"], PAGE_H - 1.6 * inch))
    page("Results: Regional summary", lambda: bullets_on(c, BULLETS["Results: Regional summary"], PAGE_H - 1.6 * inch))

    def pic(name: str):
        c.drawImage(str(crop / name), 1.6 * inch, NOTES_H + 0.7 * inch, width=10 * inch, height=4.6 * inch)

    page("CO2 Trends", lambda: pic("co2.jpg"))
    page("Global Temperature", lambda: pic("temp.jpg"))
    page("Satellite Data", lambda: pic("sat.jpg"))
    page("Discussion", lambda: bullets_on(c, BULLETS["Discussion"], PAGE_H - 1.6 * inch))
    c.save()


def main():
    copy_stills()
    raw = ROOT / "Climate_Study_Raw.pptx"
    pdf = ROOT / "Climate_Study_Final.pdf"
    sources = ROOT / "SOURCES.txt"
    build_raw_pptx(raw)
    build_pdf(pdf)
    sources.write_text(
        """co2_graph.png — NASA SVS Keeling Curve (Public Domain)
https://commons.wikimedia.org/wiki/File:Concentration_Increase_of_Atmospheric_Carbon_Dioxide_(CO%E2%82%82)_(SVS4962).png
temperature_map.jpg — NASA GISS global temperature (Public Domain)
https://commons.wikimedia.org/wiki/File:GISS_temperature_2000-09.png
satellite_photo.png — NASA Apollo 17 Blue Marble (Public Domain)
https://commons.wikimedia.org/wiki/File:The_Earth_seen_from_Apollo_17.jpg
""",
        encoding="utf-8",
    )
    with ZipFile(REPO / "ClimateStudy_Assets.zip", "w", ZIP_DEFLATED) as z:
        z.write(raw, "ClimateStudy/Climate_Study_Raw.pptx")
        z.write(ROOT / "co2_graph.png", "ClimateStudy/co2_graph.png")
        z.write(ROOT / "temperature_map.jpg", "ClimateStudy/temperature_map.jpg")
        z.write(ROOT / "satellite_photo.png", "ClimateStudy/satellite_photo.png")
        z.write(sources, "ClimateStudy/SOURCES.txt")
    with ZipFile(REPO / "ClimateStudy_Expected.zip", "w", ZIP_DEFLATED) as z:
        z.write(pdf, "ClimateStudy/Climate_Study_Final.pdf")
    print("ok", raw.stat().st_size, pdf.stat().st_size)


if __name__ == "__main__":
    main()
