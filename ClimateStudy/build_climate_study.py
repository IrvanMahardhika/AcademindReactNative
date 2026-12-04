#!/usr/bin/env python3
from __future__ import annotations

from collections import defaultdict
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from PIL import Image, ImageDraw
from pptx import Presentation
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
BLUE = HexColor("#1B4F72")
BODY = HexColor("#202124")
MUTED = HexColor("#5F6368")
PAGE_W = 13.333 * inch
PAGE_H = 7.5 * inch

# Year, Station, CO2_ppm, TempAnomaly
ROWS = [
    (2014, "Mauna Loa", 398.65, 0.74),
    (2014, "Alert", 401.18, 0.91),
    (2014, "American Samoa", 397.12, 0.58),
    (2015, "Mauna Loa", 400.83, 0.90),
    (2015, "Alert", 403.41, 1.12),
    (2015, "American Samoa", 399.20, 0.71),
    (2016, "Mauna Loa", 404.21, 1.02),
    (2016, "Alert", 406.55, 1.25),
    (2016, "American Samoa", 402.48, 0.80),
    (2017, "Mauna Loa", 406.55, 0.92),
    (2017, "Alert", 408.90, 1.18),
    (2017, "American Samoa", 404.72, 0.73),
    (2018, "Mauna Loa", 408.52, 0.85),
    (2018, "Alert", 410.88, 1.10),
    (2018, "American Samoa", 406.91, 0.67),
    (2019, "Mauna Loa", 411.44, 0.98),
    (2019, "Alert", 413.70, 1.22),
    (2019, "American Samoa", 409.63, 0.77),
    (2020, "Mauna Loa", 414.24, 1.02),
    (2020, "Alert", 416.51, 1.28),
    (2020, "American Samoa", 412.18, 0.81),
    (2021, "Mauna Loa", 416.45, 0.85),
    (2021, "Alert", 418.62, 1.15),
    (2021, "American Samoa", 414.37, 0.68),
    (2022, "Mauna Loa", 418.53, 0.89),
    (2022, "Alert", 420.81, 1.20),
    (2022, "American Samoa", 416.40, 0.73),
    (2023, "Mauna Loa", 421.08, 1.17),
    (2023, "Alert", 423.44, 1.45),
    (2023, "American Samoa", 418.96, 0.94),
]

RAW_ORDER = [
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
    "Appendix: Extra charts",
    "References",
]

FINAL_ORDER = [
    "Introduction",
    "Results: Regional summary",
    "Method: Sampling",
    "Method: Instruments",
    "Method: Quality control",
    "Method: Data sources",
    "CO2 Trends",
    "Global Temperature",
    "Satellite Data",
    "Discussion",
]

BULLETS = {
    "Introduction": [
        "Working group needs a signed briefing before the next sitting.",
        "Station flasks feed the yearly temperature-anomaly chart.",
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
        "High-latitude stations ran warmer than the tropical flasks.",
        "Yearly mean anomaly is the average of the three stations.",
        "The clustered column chart is the working-group headline.",
    ],
    "Discussion": [
        "The PivotTable average and the three stills point the same way.",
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

INSTRUMENTS = [
    ["Platform", "Sensor", "Range"],
    ["Mauna Loa flask", "NDIR CO2", "300-450 ppm"],
    ["GISS blend", "Surface anomaly", "1880-present"],
    ["Apollo 17", "Hasselblad still", "Full disk"],
]


def yearly_averages() -> list[tuple[int, float]]:
    buckets: dict[int, list[float]] = defaultdict(list)
    for year, _st, _co2, temp in ROWS:
        buckets[year].append(temp)
    return [(year, sum(vals) / len(vals)) for year, vals in sorted(buckets.items())]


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
    table = slide.shapes.add_table(4, 3, Inches(0.7), Inches(1.8), Inches(12), Inches(3.2)).table
    for r, row in enumerate(INSTRUMENTS):
        for c, val in enumerate(row):
            table.cell(r, c).text = val


def add_picture_slide(prs: Presentation, title: str, image: Path) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = title
    slide.shapes.add_picture(str(image), Inches(1.6), Inches(1.6), width=Inches(10.0), height=Inches(5.2))


def build_raw_pptx(path: Path) -> None:
    ph_dir = Path("/tmp/climatestudy-placeholders")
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


def write_data_sheet(ws, with_table: bool) -> None:
    headers = ["Year", "Station", "CO2_ppm", "TempAnomaly"]
    ws.append(headers)
    for row in ROWS:
        ws.append(list(row))
    fill = PatternFill("solid", fgColor="1B4F72")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center")
    for r in range(2, 2 + len(ROWS)):
        ws.cell(r, 3).number_format = "0.00"
        ws.cell(r, 4).number_format = "0.00"
    widths = [12, 22, 14, 16]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    if with_table:
        tab = Table(displayName="Readings", ref=f"A1:D{1 + len(ROWS)}")
        tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
        ws.add_table(tab)


def build_start_xlsx(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    write_data_sheet(ws, with_table=False)
    wb.save(path)


def build_expected_xlsx(path: Path) -> None:
    wb = Workbook()
    data = wb.active
    data.title = "Data"
    write_data_sheet(data, with_table=True)

    pivot = wb.create_sheet("Pivot")
    pivot["A1"] = "Year"
    pivot["B1"] = "Average of TempAnomaly"
    pivot["A1"].font = Font(bold=True, color="FFFFFF")
    pivot["B1"].font = Font(bold=True, color="FFFFFF")
    fill = PatternFill("solid", fgColor="1B4F72")
    pivot["A1"].fill = fill
    pivot["B1"].fill = fill
    avgs = yearly_averages()
    for i, (year, avg) in enumerate(avgs, start=2):
        pivot.cell(i, 1, year)
        cell = pivot.cell(i, 2, round(avg, 3))
        cell.number_format = "0.000"
    pivot.column_dimensions["A"].width = 12
    pivot.column_dimensions["B"].width = 26

    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = "Temperature anomaly by year"
    chart.y_axis.title = "Anomaly C"
    chart.x_axis.title = "Year"
    chart.legend = None
    chart.y_axis.scaling.min = 0
    values = Reference(pivot, min_col=2, min_row=1, max_row=1 + len(avgs))
    cats = Reference(pivot, min_col=1, min_row=2, max_row=1 + len(avgs))
    chart.add_data(values, titles_from_data=True)
    chart.set_categories(cats)
    series = chart.series[0]
    series.graphicalProperties.solidFill = "1B4F72"
    series.dLbls = DataLabelList()
    series.dLbls.showVal = True
    series.dLbls.showCatName = False
    series.dLbls.showSerName = False
    chart.width = 18
    chart.height = 10
    pivot.add_chart(chart, "D2")
    wb.save(path)


def build_chart_png(path: Path) -> None:
    avgs = yearly_averages()
    years = [str(y) for y, _ in avgs]
    vals = [v for _, v in avgs]
    fig, ax = plt.subplots(figsize=(10.5, 5.4), dpi=140)
    bars = ax.bar(years, vals, color="#1B4F72", width=0.72)
    ax.set_title("Temperature anomaly by year", color="#1B4F72", fontsize=16, fontweight="bold", pad=12)
    ax.set_xlabel("Year", color="#202124", fontsize=12)
    ax.set_ylabel("Anomaly C", color="#202124", fontsize=12)
    ax.tick_params(colors="#202124")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_ylim(0, max(vals) * 1.25)
    for bar, val in zip(bars, vals):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.03, f"{val:.3f}", ha="center", va="bottom", fontsize=9, color="#202124")
    fig.tight_layout()
    fig.savefig(path, dpi=140, facecolor="white")
    plt.close(fig)


def fonts() -> None:
    pdfmetrics.registerFont(TTFont("Roboto", str(FONTS / "Roboto-Regular.ttf")))
    pdfmetrics.registerFont(TTFont("Roboto-Bold", str(FONTS / "Roboto-Bold.ttf")))


def crop_fill(src: Path, dest: Path, tw: int, th: int) -> None:
    im = Image.open(src).convert("RGB")
    iw, ih = im.size
    scale = max(tw / iw, th / ih)
    nw, nh = max(1, int(iw * scale)), max(1, int(ih * scale))
    im = im.resize((nw, nh), Image.Resampling.LANCZOS)
    left, top = (nw - tw) // 2, (nh - th) // 2
    im.crop((left, top, left + tw, top + th)).save(dest, quality=90)


def chrome(c) -> None:
    c.setFillColor(white)
    c.rect(0, 0, PAGE_W, PAGE_H, fill=1, stroke=0)
    c.setFillColor(BLUE)
    c.rect(0, PAGE_H - 0.12 * cm, PAGE_W, 0.12 * cm, fill=1, stroke=0)
    c.setFillColor(MUTED)
    c.setFont("Roboto", 12)
    c.drawString(0.70 * inch, 0.28 * inch, "Climate Study Communications")
    c.drawRightString(PAGE_W - 0.55 * inch, 0.28 * inch, str(c.getPageNumber()))


def title_bar(c, title: str) -> None:
    c.setFillColor(BLUE)
    c.setFont("Roboto-Bold", 32)
    c.drawString(0.70 * inch, PAGE_H - 0.95 * inch, title)


def bullets_on(c, lines: list[str], y0: float) -> None:
    c.setFillColor(BODY)
    c.setFont("Roboto", 16)
    y = y0
    for line in lines:
        c.drawString(0.95 * inch, y, "•  " + line)
        y -= 0.42 * inch


def build_pdf(path: Path, chart_png: Path) -> None:
    fonts()
    crop = Path("/tmp/climatestudy-crops")
    crop.mkdir(exist_ok=True)
    img_w, img_h = int(10.0 * 72), int(4.6 * 72)
    crop_fill(ROOT / "co2_graph.png", crop / "co2.jpg", img_w, img_h)
    crop_fill(ROOT / "temperature_map.jpg", crop / "temp.jpg", img_w, img_h)
    crop_fill(ROOT / "satellite_photo.png", crop / "sat.jpg", img_w, img_h)

    c = canvas.Canvas(str(path), pagesize=(PAGE_W, PAGE_H))
    c.setTitle("Climate_Study")

    def page(title: str, draw_body) -> None:
        chrome(c)
        title_bar(c, title)
        draw_body()
        c.showPage()

    page("Introduction", lambda: bullets_on(c, BULLETS["Introduction"], PAGE_H - 1.6 * inch))

    def regional() -> None:
        bullets_on(c, BULLETS["Results: Regional summary"], PAGE_H - 1.55 * inch)
        x, y, w, h = 1.9 * inch, 0.72 * inch, 9.5 * inch, 3.55 * inch
        c.drawImage(str(chart_png), x, y, width=w, height=h, preserveAspectRatio=True, mask="auto")
        c.setStrokeColor(BLUE)
        c.setLineWidth(0.75)  # 1 px at 96 dpi
        c.rect(x, y, w, h, fill=0, stroke=1)

    page("Results: Regional summary", regional)
    page("Method: Sampling", lambda: bullets_on(c, BULLETS["Method: Sampling"], PAGE_H - 1.6 * inch))

    def instruments() -> None:
        t = RLTable(INSTRUMENTS, colWidths=[3.6 * inch, 3.4 * inch, 3.2 * inch], rowHeights=[22] * 4)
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
        tw, th = t.wrap(PAGE_W, PAGE_H)
        t.drawOn(c, 0.7 * inch, PAGE_H - 1.3 * inch - th)

    page("Method: Instruments", instruments)
    page("Method: Quality control", lambda: bullets_on(c, BULLETS["Method: Quality control"], PAGE_H - 1.6 * inch))
    page("Method: Data sources", lambda: bullets_on(c, BULLETS["Method: Data sources"], PAGE_H - 1.6 * inch))

    def pic(name: str) -> None:
        c.drawImage(str(crop / name), 1.6 * inch, 0.85 * inch, width=10 * inch, height=4.6 * inch)

    page("CO2 Trends", lambda: pic("co2.jpg"))
    page("Global Temperature", lambda: pic("temp.jpg"))
    page("Satellite Data", lambda: pic("sat.jpg"))
    page("Discussion", lambda: bullets_on(c, BULLETS["Discussion"], PAGE_H - 1.6 * inch))
    c.save()


def zip_assets(raw: Path, start_xlsx: Path, sources: Path) -> None:
    with ZipFile(REPO / "ClimateStudy_Assets.zip", "w", ZIP_DEFLATED) as z:
        z.write(raw, "ClimateStudy/Climate_Study_Raw.pptx")
        z.write(start_xlsx, "ClimateStudy/station_readings.xlsx")
        z.write(ROOT / "co2_graph.png", "ClimateStudy/co2_graph.png")
        z.write(ROOT / "temperature_map.jpg", "ClimateStudy/temperature_map.jpg")
        z.write(ROOT / "satellite_photo.png", "ClimateStudy/satellite_photo.png")
        z.write(sources, "ClimateStudy/SOURCES.txt")


def zip_expected(xlsx: Path, png: Path, pdf: Path) -> None:
    with ZipFile(REPO / "ClimateStudy_Expected.zip", "w", ZIP_DEFLATED) as z:
        z.write(xlsx, "ClimateStudy/station_readings.xlsx")
        z.write(png, "ClimateStudy/temp_anomaly.png")
        z.write(pdf, "ClimateStudy/Climate_Study_Final.pdf")


def main() -> None:
    raw = ROOT / "Climate_Study_Raw.pptx"
    start_xlsx = ROOT / "station_readings.xlsx"
    expected_xlsx = ROOT / "station_readings_expected.xlsx"
    chart = ROOT / "temp_anomaly.png"
    pdf = ROOT / "Climate_Study_Final.pdf"
    sources = ROOT / "SOURCES.txt"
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
    build_raw_pptx(raw)
    build_start_xlsx(start_xlsx)
    build_expected_xlsx(expected_xlsx)
    build_chart_png(chart)
    build_pdf(pdf, chart)
    zip_assets(raw, start_xlsx, sources)
    zip_expected(expected_xlsx, chart, pdf)
    print("ok", raw.stat().st_size, start_xlsx.stat().st_size, chart.stat().st_size, pdf.stat().st_size)


if __name__ == "__main__":
    main()
