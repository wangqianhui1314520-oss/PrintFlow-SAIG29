"""Create the fictional Spectrum Design Festival print kit offline.

Usage: python generate_case.py NEW_DIRECTORY
Requires the same packages as PrintFlow and Windows' Microsoft YaHei fonts.
Only geometry, type and locally generated pixels are used. No input files,
network calls, preflight marks or hidden PrintFlow settings are required.
"""
from __future__ import annotations

import argparse
from io import BytesIO
from math import cos, pi, sin
import os
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import pypdfium2 as pdfium
from reportlab.lib.colors import CMYKColor
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas


# Label, finished width / height (mm), bleed per edge (mm), stock, quantity, format
ITEMS = (
    ("主海报",    210,  297,  3, "200g哑粉纸",    60, "pdf"),
    ("活动日程",  148,  210,  3, "157g铜版纸",   300, "pdf"),
    ("入场券",    180,   72,  2, "250g铜版纸",   500, "pdf"),
    ("工作证",     88,  125,  3, "0.76mm PVC",    40, "pdf"),
    ("纪念明信片",148,  100,  3, "300g哑粉纸",   200, "png"),
    ("咖啡兑换券", 90,   54,  2, "250g白卡纸",   200, "jpg"),
    ("论坛桌牌",  210,  100,  3, "300g白卡纸",     6, "pdf"),
    ("入口导视",  600,  300,  5, "5mm PVC板",      4, "pdf"),
    ("签到背板", 2400, 1500, 10, "哑光黑底喷绘布", 1, "pdf"),
    ("竖版道旗",  600, 1800, 10, "经编旗帜布",     8, "pdf"),
)
PROJECT = "光谱设计节"
PERIOD = "2027.09.17 — 09.19"
PLACE = "武汉 · 江岸艺术中心"
INK = (0.84, 0.71, 0.43, 0.86)
MILK = (0.025, 0.025, 0.065, 0)
LIME = (0.11, 0, 0.94, 0)
ORANGE = (0, 0.73, 0.99, 0)
BLUE = (0.99, 0.78, 0, 0)
PINK = (0, 0.93, 0.16, 0)
CYAN = (0.54, 0, 0.06, 0)
INDIGO = (0.81, 0.91, 0, 0)
TINT = (0.18, 0.1, 0.04, 0)
RAINBOW = (CYAN, BLUE, INDIGO, PINK, ORANGE, LIME)


def blend(a, b, p):
    return tuple(v + p * (w - v) for v, w in zip(a, b))


def spectrum(n, colors=RAINBOW):
    pos = (len(colors) - 1) * max(0, min(1, n))
    i = min(len(colors) - 2, int(pos))
    return blend(colors[i], colors[i + 1], pos - i)


class Art:
    """Top-down drawing coordinates; one unit is normally 1 mm."""

    def __init__(self, c, h):
        self.c, self.h = c, h

    def box(self, x, y, w, h, ink):
        self.c.setFillColor(CMYKColor(*ink))
        self.c.rect(x, self.h-y-h, w, h, stroke=0, fill=1)

    def disc(self, x, y, r, ink, edge=None, thickness=0):
        self.c.setFillColor(CMYKColor(*ink))
        if edge:
            self.c.setStrokeColor(CMYKColor(*edge))
            self.c.setLineWidth(thickness)
        self.c.circle(x, self.h-y, r, stroke=int(bool(edge)), fill=1)

    def poly(self, points, ink):
        path = self.c.beginPath()
        for n, (x, y) in enumerate(points):
            (path.lineTo if n else path.moveTo)(x, self.h-y)
        path.close()
        self.c.setFillColor(CMYKColor(*ink))
        self.c.drawPath(path, stroke=0, fill=1)

    def label(self, x, baseline, text, size, color, width, anchor=0, font="Heavy"):
        if not all(ord(ch) in pdfmetrics.getFont(font).face.charToGlyph for ch in text):
            raise ValueError("Font lacks characters: " + text)
        size = min(size, width / pdfmetrics.stringWidth(text, font, 1))
        self.c.setFont(font, size)
        self.c.setFillColor(CMYKColor(*color))
        self.c.drawString(x - anchor * pdfmetrics.stringWidth(text, font, size),
                          self.h - baseline, text)

    def mark(self, x, y, w, ink=None):
        for n in range(6):
            h = w * (0.42 + 0.56 * sin(pi * (n + 0.5) / 6))
            self.box(x + n * w / 6, y + (w - h)/2, w * 0.123, h, ink or RAINBOW[n])

    def orbit(self, x, y, radius, phase=0, colors=RAINBOW):
        # A tapered coil of overlapping discs, drawn back-to-front.
        for n in range(157):
            p = n/156
            t = 2*pi*(p * 1.003 + phase)
            r = radius * (0.63 + 0.03*sin(3*t))
            w = radius * (0.10 + 0.265*sin(p*pi*0.77) + 0.025*cos(t * 4))
            face = spectrum(p, colors)
            line = blend(face, INK, 0.72)
            px, py = x + r*cos(t), y + r*sin(t)
            self.disc(px, py, w, face, line, radius*0.003)
        for depth in range(1, 14):
            self.disc(px, py, w*(1-depth/14), blend(colors[-1], INK, depth/13))

    def wave(self, x, y, w, h, colors=RAINBOW):
        for n in range(160):
            p = n/159
            a = (p-0.17)*2*pi
            face = spectrum(p, colors)
            self.disc(x + w*p, y + h*0.28*sin(a), h*(0.17+0.075*cos(a*2)),
                      face, blend(face, INK, 0.62), h*0.002)


def poster(a):
    a.box(0, 0, 210, 297, INK)
    a.mark(14, 12, 14)
    a.label(34, 22, "SPECTRUM    /    DESIGN FESTIVAL", 5.4, MILK, 128)
    a.label(196, 22, "2027", 6.5, LIME, 30, 1)
    a.label(12, 62, PROJECT, 36, MILK, 187)
    a.orbit(110, 154, 80, -0.095)
    a.label(13, 247, "09.17 — 19", 14.3, LIME, 98)
    a.label(196, 247, "WUHAN   /   CN", 6.5, MILK, 73, 1)
    a.box(14, 255, 182, 0.55, MILK)
    a.label(14, 270, PLACE, 7, MILK, 114)
    a.label(196, 270, "10:00 — 18:00", 6.5, MILK, 66, 1)
    a.label(14, 282, "视觉实验展    /    设计论坛    /    双色套印工坊", 4.5, TINT, 180, 0, "Text")


def program(a):
    a.box(0, 0, 148, 210, MILK)
    a.mark(11, 10, 10)
    a.label(25, 17, PROJECT + "    /    SPECTRUM", 4, INK, 89)
    a.label(137, 17, "09.17", 5, BLUE, 26, 1)
    a.label(10, 46, "首日活动日程", 17, INK, 128)
    a.wave(-5, 78, 158, 51)
    events = (("10:00", "开幕导览", "一层 · 主展厅"),
              ("11:30", "字体与城市", "二层 · 论坛厅"),
              ("14:00", "双色套印工坊", "一层 · 体验区"),
              ("16:30", "设计师对谈", "二层 · 论坛厅"))
    for i, (time, name, venue) in enumerate(events):
        y = 106 + i*18
        a.box(11, y, 126, 0.33, INK)
        a.label(11, y+11.7, time, 6, BLUE, 25)
        a.label(44, y+11.7, name, 5.9, INK, 48)
        a.label(137, y+11.7, venue, 4.2, INK, 40, 1, "Text")
    a.box(0, 184, 148, 26, BLUE)
    a.label(11, 197, PLACE, 4.45, MILK, 85)
    a.label(137, 197, "17:30  停止入场", 4, MILK, 49, 1)


def ticket(a):
    a.box(0, 0, 180, 72, INK)
    a.box(138, 0, 42, 72, LIME)
    a.mark(9, 7, 8)
    a.label(20, 13, "SPECTRUM   /   2027", 3.5, MILK, 55)
    a.label(8, 31, "单日入场券", 12, MILK, 64)
    a.label(9, 42, PROJECT, 4.8, LIME, 55)
    a.label(9, 56, PLACE, 3.7, MILK, 60)
    a.label(9, 63, "9 月 17 至 19 日任选一天入场", 3.1, TINT, 65, 0, "Text")
    a.orbit(102, 36, 31, 0.6)
    a.label(159, 14, "入场副券", 5.2, INK, 31, 0.5)
    a.label(159, 38, "01", 20, INK, 28, 0.5)
    a.label(159, 46, "ADMIT ONE", 3.5, INK, 29, 0.5)
    a.label(159, 62, "检票处留存", 3.4, INK, 29, 0.5, "Text")


def badge(a):
    a.box(0, 0, 88, 125, BLUE)
    a.label(44, 19, PROJECT, 5.25, MILK, 60, 0.5)
    a.orbit(44, 51, 26.9, -0.08, (TINT, CYAN, PINK, ORANGE, LIME))
    a.box(0, 82, 88, 43, LIME)
    a.label(44, 101, "工作证", 14, INK, 65, 0.5)
    a.label(44, 113, "S T A F F    /    2 0 2 7", 3.7, INK, 60, 0.5)


def postcard(a):
    a.box(0, 0, 148, 100, INK)
    a.mark(10, 8, 9)
    a.label(22, 15, "SPECTRUM", 4.8, MILK, 75)
    a.label(138, 15, "WUHAN   /   2027", 3.6, LIME, 60, 1)
    a.wave(-4, 50, 156, 74)
    a.label(10, 91, "光谱设计节    /    武汉", 4.4, MILK, 90)
    a.label(138, 91, "09.17 — 19", 4, MILK, 46, 1)


def voucher(a):
    a.box(0, 0, 90, 54, ORANGE)
    a.mark(7, 6, 7, INK)
    a.label(17, 11, PROJECT, 3.2, INK, 35)
    a.label(7, 25, "咖啡兑换券", 7.4, INK, 41)
    a.label(7, 34, "一层吧台  /  美式一杯", 3.3, INK, 40)
    a.label(7, 45, "09.17 — 19   ·   10:00 — 17:00", 2.6, INK, 46)
    # Espresso cup, from above
    a.box(75, 24, 8, 6, MILK)
    a.disc(65, 27, 14, MILK)
    a.disc(65, 27, 11, INK)
    for i in range(8):
        a.disc(65+0.25*i, 27+0.28*i, 9-i*1.12, (ORANGE, INK)[i%2])


def desk(a):
    a.box(0, 0, 210, 100, MILK)
    a.mark(12, 10, 12)
    a.label(29, 19, PROJECT + "    /    2027", 5.4, INK, 86)
    a.label(11, 52, "设计论坛", 25, INK, 109)
    a.box(12, 65, 94, 0.6, INK)
    a.label(12, 82, "二层论坛厅   /   FORUM", 6, BLUE, 102)
    a.orbit(159, 50, 42, 0.38)


def direction(a):
    a.box(0, 0, 200, 100, LIME)
    a.mark(12, 10, 11, INK)
    a.label(27, 18, PROJECT, 5.4, INK, 70)
    a.label(10, 62, "入口", 37, INK, 88)
    a.label(13, 84, "ENTRANCE", 9, INK, 87)
    a.poly([(103, 42), (158, 42), (136, 20), (147, 9), (188, 50), (147, 91),
            (136, 80), (158, 58), (103, 58)], INK)


def wall(a):
    a.box(0, 0, 240, 150, INK)
    a.mark(14, 12, 14)
    a.label(32, 22, "SPECTRUM   /   2027", 5, MILK, 103)
    a.label(13, 59, PROJECT, 21, MILK, 113)
    a.label(14, 78, "签到处    /    CHECK-IN", 8.5, LIME, 109)
    a.label(14, 120, PLACE, 5.4, MILK, 112)
    a.label(14, 131, PERIOD, 4.8, TINT, 108)
    a.orbit(191, 75, 68, 0.68)


def flag(a):
    a.box(0, 0, 100, 300, BLUE)
    a.mark(42, 12, 16, LIME)
    for i, label in enumerate(PROJECT):
        a.label(50, 68+33*i, label, 30, MILK, 37, 0.5)
    a.label(50, 223, "09.17 — 19", 8, LIME, 80, 0.5)
    a.wave(-5, 263, 110, 67, (CYAN, MILK, PINK, ORANGE, LIME))


ART = (poster, program, ticket, badge, postcard, voucher, desk, direction, wall, flag)
SCALE = (1, 1, 1, 1, 1, 1, 1, 3, 10, 6)


def create_art(path, i):
    title, width, height, bleed, stock, quantity, fmt = ITEMS[i]
    buf = BytesIO()
    # SP-007 is intentionally supplied with complete TrimBox and BleedBox
    # geometry. The other nine pieces are supplied at their finished size.
    b = bleed if i == 6 else 0
    page_size = ((width+2*b)*mm, (height+2*b)*mm)
    trim = (b*mm, b*mm, (width+b)*mm, (height+b)*mm) if b else None
    whole = (0, 0, *page_size) if b else None
    c = Canvas(buf, pagesize=page_size, invariant=1, trimBox=trim, bleedBox=whole,
               initialFontName="Heavy", pageCompression=1)
    if b:
        c.setFillColor(CMYKColor(*MILK))
        c.rect(0, 0, *page_size, stroke=0, fill=1)
        c.translate(b*mm, b*mm)
    c.setTitle(f"{PROJECT} / {title}")
    c.setAuthor("PrintFlow • Public sample")
    scale = SCALE[i]
    c.scale(mm*scale, mm*scale)
    ART[i](Art(c, height/scale))
    c.showPage()
    c.save()
    if fmt == "pdf":
        path.write_bytes(buf.getvalue())
    else:
        # The raster inputs have the same composition as the vector assets.
        # Rendered at ~406 ppi before the program fits the bleed.
        with pdfium.PdfDocument(buf.getvalue()) as doc:
            page = doc[0]
            bitmap = page.render(scale=16/mm)
            image = bitmap.to_pil().convert("RGB")
            bitmap.close()
            page.close()
        if fmt == "png":
            image.save(path, optimize=True, dpi=(406, 406))
        else:
            image.save(path, quality=98, subsampling=0, dpi=(406, 406))
        image.close()


def write_size_table(path, files):
    book = Workbook()
    book.properties.creator = "PrintFlow"
    book.properties.title = PROJECT + " · 印刷物料尺寸表"
    ws = book.active
    ws.title = "物料尺寸"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.sheet_properties.tabColor = "344CC5"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_area = "B2:L15"
    ws.freeze_panes = "E6"
    ws.auto_filter.ref = "B5:L15"
    for i, width in enumerate((3, 15, 17, 28, 15, 15, 19, 22, 13, 13, 17, 11), 1):
        ws.column_dimensions[get_column_letter(i)].width = width

    def cell(r, col, text, bg, ink, size=11, bold=False, left=False):
        c = ws.cell(r, col, text)
        c.font = Font(name="Microsoft YaHei", size=size, bold=bold, color="FF"+ink)
        c.fill = PatternFill("solid", fgColor="FF"+bg)
        c.alignment = Alignment(vertical="center", horizontal="left" if left else "center",
                                indent=1 if left else 0)
        if isinstance(text, str):
            c.number_format = "@"

    def band(r, start, end, text, bg, ink, size, bold=False):
        ws.merge_cells(start_row=r, end_row=r, start_column=start, end_column=end)
        cell(r, start, text, bg, ink, size, bold, True)

    dark, paper, blue, lime = "151729", "FFFFFF", "273EB5", "E7F657"
    ws.row_dimensions[2].height = 43
    band(2, 2, 5, PROJECT + "   /   印刷尺寸表", dark, paper, 18, True)
    band(2, 6, 10, "SPECTRUM    DESIGN    FESTIVAL      2027", dark, paper, 12, True)
    band(2, 11, 12, "公开演示   /   10 件", lime, dark, 11, True)
    ws.row_dimensions[3].height = 26
    band(3, 2, 12, "尺寸单位为毫米。成品宽高指裁切后的净尺寸，不含出血。预检时请选择本表所在目录作为设计稿文件夹。", "E9EDFF", dark, 10)
    ws.row_dimensions[4].height = 22
    band(4, 2, 12, "本案例的活动、图样、用量和工艺参数均为虚构，仅供演示。论坛桌牌自带四边出血，其他九项按成品尺寸提供。", "F2F5FF", dark, 10)
    ws.row_dimensions[5].height = 30
    labels = ("物料编号", "物料名称", "源文件", "成品宽(mm)", "成品高(mm)", "单边出血(mm)",
              "材质", "最低 PPI", "印刷数量", "项目名称", "版本号")
    for col, label in enumerate(labels, 2):
        cell(5, col, label, blue, paper, 10, True)
    for i, file in enumerate(files):
        name, w, h, bleed, stock, qty, fmt = ITEMS[i]
        row = 6 + i
        ws.row_dimensions[row].height = 29
        data = (f"SP-{i+1:03d}", name, file, w, h, bleed, stock, 300, qty, PROJECT, "V1")
        for col, value in enumerate(data, 2):
            cell(row, col, value, "F1F4FC" if i%2 == 0 else paper,
                 blue if col == 2 else dark, 10, col == 2, col in (3, 4, 8))
    book.save(path)


def create_case(directory: Path):
    if directory.exists():
        raise FileExistsError("Choose a new directory. Existing files are never replaced.")
    for alias, file in (("Text", "msyh.ttc"), ("Heavy", "msyhbd.ttc")):
        file_path = Path(os.environ["WINDIR"]) / "Fonts" / file
        pdfmetrics.registerFont(TTFont(alias, str(file_path), subfontIndex=0))
    directory.mkdir(parents=True, exist_ok=False)
    files = []
    for i, (label, *spec) in enumerate(ITEMS):
        name = f"{i+1:02d}_{label}.{spec[-1]}"
        create_art(directory / name, i)
        files.append(name)
    write_size_table(directory / (PROJECT + "_尺寸表.xlsx"), files)
    print("Created 10 designs + 1 size table:", directory)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("new_directory", type=Path)
    create_case(parser.parse_args().new_directory)
