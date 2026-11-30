#!/usr/bin/env python3
from __future__ import annotations

import shutil
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from PIL import Image
from reportlab.lib.colors import HexColor, Color, white, black
from reportlab.lib.pagesizes import landscape
from reportlab.lib.units import cm, inch
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from reportlab.platypus import Table as RLTable
from reportlab.platypus import TableStyle

ROOT = Path(__file__).resolve().parent
REPO = ROOT.parent
TMP = Path("/tmp/parkseasons")
FONTS = Path("/tmp/roboto")
GREEN = HexColor("#1B5E20")
CARD = HexColor("#E8F5E9")
BODY = HexColor("#202124")
MUTED = HexColor("#5F6368")
PAGE = landscape((13.333 * inch, 7.5 * inch))

FILES = [
    ("spring_cherry_blossoms.jpg", "Spring", "https://commons.wikimedia.org/wiki/File:White_cherry_blossoms_(20190325).jpg"),
    ("summer_sunny_meadow.jpg", "Summer", "https://commons.wikimedia.org/wiki/File:Mount_Two_Top_meadow_02.jpg"),
    ("autumn_maple_leaves.jpg", "Autumn", "https://commons.wikimedia.org/wiki/File:Maple_leaves_in_autumn_1.JPG"),
    ("winter_snowy_bench.jpg", "Winter", "https://commons.wikimedia.org/wiki/File:Winter_Bench_(11408492705).jpg"),
]


def fonts():
    pdfmetrics.registerFont(TTFont("Roboto", str(FONTS / "Roboto-Regular.ttf")))
    pdfmetrics.registerFont(TTFont("Roboto-Bold", str(FONTS / "Roboto-Bold.ttf")))


def cover_crop(src: Path, dest: Path, tw: int, th: int) -> None:
    im = Image.open(src).convert("RGB")
    iw, ih = im.size
    scale = max(tw / iw, th / ih)
    nw, nh = int(iw * scale), int(ih * scale)
    im = im.resize((nw, nh), Image.Resampling.LANCZOS)
    left = (nw - tw) // 2
    top = (nh - th) // 2
    im.crop((left, top, left + tw, top + th)).save(dest, quality=88)


def copy_sources():
    ROOT.mkdir(exist_ok=True)
    for name, season, _u in FILES:
        shutil.copyfile(TMP / name, ROOT / name)
        d = ROOT / season
        d.mkdir(exist_ok=True)
        shutil.copyfile(TMP / name, d / name)


def build_xlsx(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Register"
    ws.append(["File", "DerivedSeason", "Folder", "Match"])
    fill = PatternFill("solid", fgColor="1B5E20")
    hf = Font(name="Calibri", bold=True, color="FFFFFF")
    for c in range(1, 5):
        ws.cell(1, c).fill = fill
        ws.cell(1, c).font = hf
    formula = (
        '=IF(ISNUMBER(SEARCH("spring",A{r})),"Spring",'
        'IF(ISNUMBER(SEARCH("summer",A{r})),"Summer",'
        'IF(ISNUMBER(SEARCH("autumn",A{r})),"Autumn",'
        'IF(ISNUMBER(SEARCH("winter",A{r})),"Winter","Unknown"))))'
    )
    for i, (name, season, _u) in enumerate(FILES, start=2):
        ws.cell(i, 1).value = name
        ws.cell(i, 2).value = formula.format(r=i)
        ws.cell(i, 3).value = season
        ws.cell(i, 4).value = f'=IF(B{i}=C{i},"OK","Mismatch")'
    ws["A7"] = "MatchCount"
    ws["B7"] = '=COUNTIF(D2:D5,"OK")'
    ws["A8"] = "AllFourMatched"
    ws["B8"] = "=B7=4"
    for col, w in zip("ABCD", [32, 16, 12, 12]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    wb.save(path)


def chrome(c, w, h):
    c.setFillColor(white)
    c.rect(0, 0, w, h, fill=1, stroke=0)
    c.setFillColor(GREEN)
    c.rect(0, h - 0.12 * cm, w, 0.12 * cm, fill=1, stroke=0)
    c.setFillColor(MUTED)
    c.setFont("Roboto", 12)
    c.drawString(0.55 * inch, 0.28 * inch, "Park Seasons Communications")
    c.drawRightString(w - 0.55 * inch, 0.28 * inch, str(c.getPageNumber()))


def card(c, x, y, cw, ch):
    c.setFillColor(CARD)
    c.setStrokeColor(GREEN)
    c.setLineWidth(1)
    c.roundRect(x, y, cw, ch, 8, fill=1, stroke=1)


def tbl(data, widths):
    table = RLTable(data, colWidths=widths, rowHeights=[20] * len(data))
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), GREEN),
                ("TEXTCOLOR", (0, 0), (-1, 0), white),
                ("FONTNAME", (0, 0), (-1, 0), "Roboto-Bold"),
                ("FONTNAME", (0, 1), (-1, -1), "Roboto"),
                ("FONTSIZE", (0, 0), (-1, -1), 9),
                ("TEXTCOLOR", (0, 1), (-1, -1), BODY),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("GRID", (0, 0), (-1, -1), 0.4, GREEN),
            ]
        )
    )
    return table


def build_pdf(path: Path) -> None:
    fonts()
    w, h = PAGE
    c = canvas.Canvas(str(path), pagesize=PAGE)
    c.setTitle("Park Seasons")
    chrome(c, w, h)
    c.setFillColor(GREEN)
    c.setFont("Roboto-Bold", 32)
    c.drawString(0.7 * inch, h / 2 + 0.15 * inch, "Park Seasons")
    c.setFillColor(MUTED)
    c.setFont("Roboto", 18)
    c.drawString(0.7 * inch, h / 2 - 0.3 * inch, "Four stills in calendar order")
    c.showPage()

    chrome(c, w, h)
    c.setFillColor(GREEN)
    c.setFont("Roboto-Bold", 28)
    c.drawString(0.7 * inch, h - 0.95 * inch, "Filing check")
    rows = [["File", "DerivedSeason", "Folder", "Match"]]
    for name, season, _u in FILES:
        rows.append([name, season, season, "OK"])
    t = tbl(rows, [4.4 * inch, 1.7 * inch, 1.4 * inch, 1.2 * inch])
    tw, th = t.wrap(w, h)
    t.drawOn(c, 0.7 * inch, h - 1.2 * inch - th)
    card(c, 9.5 * inch, 4.6 * inch, 3.1 * inch, 1.1 * inch)
    card(c, 9.5 * inch, 3.2 * inch, 3.1 * inch, 1.1 * inch)
    c.setFillColor(MUTED)
    c.setFont("Roboto", 12)
    c.drawString(9.7 * inch, 5.4 * inch, "MatchCount")
    c.drawString(9.7 * inch, 4.0 * inch, "AllFourMatched")
    c.setFillColor(GREEN)
    c.setFont("Roboto-Bold", 28)
    c.drawString(9.7 * inch, 4.85 * inch, "4")
    c.drawString(9.7 * inch, 3.45 * inch, "TRUE")
    c.showPage()

    chrome(c, w, h)
    c.setFillColor(GREEN)
    c.setFont("Roboto-Bold", 28)
    c.drawString(0.7 * inch, h - 0.85 * inch, "Season board")
    # 2x2 below title, above overlay
    overlay_h = 0.2 * 7.5 * inch
    grid_top = h - 1.05 * inch
    grid_bot = overlay_h
    grid_h = grid_top - grid_bot
    cell_w = w / 2
    cell_h = grid_h / 2
    positions = [
        (0, grid_bot + cell_h, ROOT / "Spring" / FILES[0][0]),
        (cell_w, grid_bot + cell_h, ROOT / "Summer" / FILES[1][0]),
        (0, grid_bot, ROOT / "Autumn" / FILES[2][0]),
        (cell_w, grid_bot, ROOT / "Winter" / FILES[3][0]),
    ]
    crop_dir = Path("/tmp/parkseasons/crops")
    crop_dir.mkdir(exist_ok=True)
    for x, y, img in positions:
        cropped = crop_dir / img.name
        cover_crop(img, cropped, int(cell_w), int(cell_h))
        c.drawImage(str(cropped), x, y, width=cell_w, height=cell_h, mask="auto")
    c.setFillColor(Color(0, 0, 0, alpha=0.6))
    c.rect(0, 0, w, overlay_h, fill=1, stroke=0)
    c.setFillColor(white)
    c.setFont("Roboto", 24)
    c.drawCentredString(w / 2, overlay_h / 2 - 8, "Four seasons")
    c.showPage()

    chrome(c, w, h)
    c.setFillColor(GREEN)
    c.setFont("Roboto-Bold", 28)
    c.drawString(0.7 * inch, h - 0.95 * inch, "Credits")
    rows = [["File", "Folder", "Source"]]
    for name, season, url in FILES:
        rows.append([name, season, url])
    t = tbl(rows, [3.0 * inch, 1.1 * inch, 8.3 * inch])
    tw, th = t.wrap(w, h)
    t.drawOn(c, 0.7 * inch, h - 1.25 * inch - th)
    c.showPage()
    c.save()


def main():
    copy_sources()
    xlsx = ROOT / "Park_Seasons_Register.xlsx"
    pdf = ROOT / "park_seasons_slideshow.pdf"
    sources = ROOT / "SOURCES.txt"
    build_xlsx(xlsx)
    build_pdf(pdf)
    sources.write_text(
        """spring_cherry_blossoms.jpg — File:White cherry blossoms (20190325).jpg — CC0 — Fumikas Sagisavas
https://commons.wikimedia.org/wiki/File:White_cherry_blossoms_(20190325).jpg
summer_sunny_meadow.jpg — File:Mount Two Top meadow 02.jpg — CC0 — Z3lvs
https://commons.wikimedia.org/wiki/File:Mount_Two_Top_meadow_02.jpg
autumn_maple_leaves.jpg — File:Maple leaves in autumn 1.JPG — CC0 — Poliphilo
https://commons.wikimedia.org/wiki/File:Maple_leaves_in_autumn_1.JPG
winter_snowy_bench.jpg — File:Winter Bench (11408492705).jpg — CC0 — Joe deSousa
https://commons.wikimedia.org/wiki/File:Winter_Bench_(11408492705).jpg
""",
        encoding="utf-8",
    )
    with ZipFile(REPO / "ParkSeasons_Assets.zip", "w", ZIP_DEFLATED) as z:
        for name, _s, _u in FILES:
            z.write(ROOT / name, f"ParkSeasons/{name}")
        for season in ("Spring", "Summer", "Autumn", "Winter"):
            z.writestr(f"ParkSeasons/{season}/", "")
        z.write(sources, "ParkSeasons/SOURCES.txt")
    with ZipFile(REPO / "ParkSeasons_Expected.zip", "w", ZIP_DEFLATED) as z:
        for name, season, _u in FILES:
            z.write(ROOT / season / name, f"ParkSeasons/{season}/{name}")
        z.write(xlsx, "ParkSeasons/Park_Seasons_Register.xlsx")
        z.write(pdf, "ParkSeasons/park_seasons_slideshow.pdf")
    print("ok")


if __name__ == "__main__":
    main()
