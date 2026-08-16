#!/usr/bin/env python3
"""Generate a custom-designed AIWriteX product briefing deck."""

from __future__ import annotations

import math
from pathlib import Path

import numpy as np
from PIL import Image, ImageDraw, ImageFilter
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt
from lxml import etree

ROOT = Path(__file__).resolve().parent
ASSETS = ROOT / "assets"
OUTPUT = ROOT / "output"
PPTX_PATH = ROOT / "AIWriteX-Nen-Tang-Sang-Tao.pptx"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

FONT = "Inter"

# Editorial dusk palette — warm paper + ink, not startup-blue.
INK = RGBColor(0x12, 0x15, 0x1C)
INK_2 = RGBColor(0x1C, 0x21, 0x2B)
PAPER = RGBColor(0xF3, 0xED, 0xE3)
IVORY = RGBColor(0xFA, 0xF6, 0xF0)
EMBER = RGBColor(0xD9, 0x4B, 0x3D)
BRASS = RGBColor(0xC9, 0xA2, 0x27)
FOREST = RGBColor(0x2F, 0x6B, 0x5A)
INK_TEXT = RGBColor(0x1B, 0x1E, 0x24)
WARM = RGBColor(0x6E, 0x67, 0x5C)
MUTED = RGBColor(0x8A, 0x82, 0x76)
LINE = RGBColor(0xE4, 0xD9, 0xC8)
WHITE = RGBColor(0xFF, 0xFC, 0xF7)
def glow(size: int, color: tuple[int, int, int], power: float = 2.4) -> Image.Image:
    yy, xx = np.mgrid[0:size, 0:size]
    cx = cy = (size - 1) / 2
    d = np.sqrt((xx - cx) ** 2 + (yy - cy) ** 2) / (size / 2)
    alpha = np.clip(1.0 - d, 0, 1) ** power
    img = np.zeros((size, size, 4), dtype=np.uint8)
    img[..., 0] = color[0]
    img[..., 1] = color[1]
    img[..., 2] = color[2]
    img[..., 3] = (alpha * 255).astype(np.uint8)
    return Image.fromarray(img, "RGBA")


def grain(w: int, h: int, amount: int = 18) -> Image.Image:
    noise = np.random.default_rng(7).integers(0, amount, (h, w), dtype=np.uint8)
    layer = np.zeros((h, w, 4), dtype=np.uint8)
    layer[..., 0:3] = 255
    layer[..., 3] = noise
    return Image.fromarray(layer, "RGBA")


def paper_bg() -> Image.Image:
    w, h = 1920, 1080
    img = Image.new("RGB", (w, h), (243, 237, 227))
    overlay = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    ov = ImageDraw.Draw(overlay)
    # Warm wash, top-left
    g = glow(1100, (201, 162, 39), 2.8)
    overlay.alpha_composite(g, (-420, -520))
    g2 = glow(900, (47, 107, 90), 3.0)
    g2.putalpha(Image.fromarray((np.array(g2.split()[-1]) * 0.35).astype(np.uint8)))
    overlay.alpha_composite(g2, (1300, 620))
    # Soft corner arc
    arc = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    ad = ImageDraw.Draw(arc)
    ad.arc((-380, -280, 720, 820), 10, 200, fill=(217, 75, 61, 28), width=18)
    ad.arc((1280, 620, 2280, 1620), 200, 40, fill=(201, 162, 39, 36), width=14)
    overlay = Image.alpha_composite(overlay, arc)
    overlay = Image.alpha_composite(overlay, grain(w, h, 14))
    return Image.alpha_composite(img.convert("RGBA"), overlay).convert("RGB")


def ink_bg(kind: str = "cover") -> Image.Image:
    w, h = 1920, 1080
    img = Image.new("RGB", (w, h), (18, 21, 28))
    overlay = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    if kind == "cover":
        overlay.alpha_composite(glow(1400, (217, 75, 61), 2.6), (980, -520))
        overlay.alpha_composite(glow(1000, (201, 162, 39), 2.8), (-380, 520))
        overlay.alpha_composite(glow(700, (47, 107, 90), 2.5), (200, -180))
    elif kind == "section":
        overlay.alpha_composite(glow(1200, (47, 107, 90), 2.7), (-200, -200))
        overlay.alpha_composite(glow(900, (217, 75, 61), 2.9), (1200, 400))
    else:
        overlay.alpha_composite(glow(1000, (201, 162, 39), 3.0), (1100, -400))
        overlay.alpha_composite(glow(800, (217, 75, 61), 2.8), (-250, 500))
    # Fine orbital rings
    rings = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    rd = ImageDraw.Draw(rings)
    cx, cy = (1480, 220) if kind == "cover" else (1600, 180)
    for i, r in enumerate((220, 340, 470, 620)):
        alpha = 38 - i * 6
        rd.ellipse((cx - r, cy - r, cx + r, cy + r), outline=(250, 246, 240, alpha), width=2)
    overlay = Image.alpha_composite(overlay, rings)
    overlay = Image.alpha_composite(overlay, grain(w, h, 22))
    return Image.alpha_composite(img.convert("RGBA"), overlay).convert("RGB")


def draw_icon(name: str, fg: tuple[int, int, int], bg: tuple[int, int, int]) -> Image.Image:
    size = 256
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((8, 8, 248, 248), radius=56, fill=bg)
    c = fg
    w = 10
    if name == "radar":
        d.ellipse((70, 70, 186, 186), outline=c, width=w)
        d.ellipse((98, 98, 158, 158), outline=c, width=w)
        d.ellipse((120, 120, 136, 136), fill=c)
        d.line((128, 128, 196, 64), fill=c, width=w)
        d.ellipse((188, 56, 212, 80), fill=c)
    elif name == "pen":
        d.polygon([(86, 176), (168, 62), (196, 86), (114, 200), (80, 208)], fill=c)
        d.line((168, 62, 196, 86), fill=(bg[0], bg[1], bg[2], 255), width=4)
        d.polygon([(80, 208), (86, 176), (108, 192)], fill=c)
    elif name == "layout":
        d.rounded_rectangle((64, 70, 192, 186), radius=16, outline=c, width=w)
        d.line((64, 108, 192, 108), fill=c, width=w)
        d.rectangle((80, 126, 124, 168), fill=c)
        d.rectangle((140, 126, 176, 146), fill=c)
        d.rectangle((140, 156, 176, 168), fill=c)
    elif name == "image":
        d.rounded_rectangle((64, 72, 192, 184), radius=18, outline=c, width=w)
        d.ellipse((86, 94, 118, 126), outline=c, width=w)
        d.polygon([(72, 172), (118, 128), (146, 152), (168, 130), (184, 172)], fill=c)
    elif name == "book":
        d.arc((70, 68, 128, 196), 270, 90, fill=c, width=w)
        d.arc((128, 68, 186, 196), 90, 270, fill=c, width=w)
        d.line((128, 74, 128, 190), fill=c, width=8)
        d.line((86, 88, 118, 88), fill=c, width=8)
        d.line((138, 88, 170, 88), fill=c, width=8)
    elif name == "phone":
        d.rounded_rectangle((92, 56, 164, 200), radius=22, outline=c, width=w)
        d.line((112, 72, 144, 72), fill=c, width=8)
        d.ellipse((118, 172, 138, 192), outline=c, width=7)
    elif name == "shield":
        d.polygon([(128, 58), (196, 88), (188, 150), (128, 198), (68, 150), (60, 88)], outline=c, width=w)
        d.line((104, 128, 122, 148), fill=c, width=w)
        d.line((122, 148, 160, 104), fill=c, width=w)
    elif name == "library":
        d.rectangle((70, 80, 96, 186), fill=c)
        d.rectangle((110, 68, 146, 186), fill=c)
        d.rectangle((160, 88, 186, 186), fill=c)
        d.rectangle((60, 186, 196, 202), fill=c)
    elif name == "nodes":
        pts = [(80, 86), (176, 78), (128, 140), (86, 186), (178, 180)]
        for a, b in ((0, 2), (1, 2), (2, 3), (2, 4), (0, 3), (1, 4)):
            d.line((pts[a][0], pts[a][1], pts[b][0], pts[b][1]), fill=c, width=8)
        for x, y in pts:
            d.ellipse((x - 14, y - 14, x + 14, y + 14), fill=c)
    elif name == "clock":
        d.ellipse((64, 64, 192, 192), outline=c, width=w)
        d.line((128, 128, 128, 88), fill=c, width=w)
        d.line((128, 128, 164, 140), fill=c, width=w)
    elif name == "spark":
        d.polygon([(128, 52), (142, 110), (200, 128), (142, 146), (128, 204), (114, 146), (56, 128), (114, 110)], fill=c)
    else:
        d.ellipse((88, 88, 168, 168), outline=c, width=w)
    return img


def constellation() -> Image.Image:
    w, h = 980, 980
    img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    rng = np.random.default_rng(21)
    pts = []
    for _ in range(18):
        ang = float(rng.uniform(0, math.tau))
        rad = float(rng.uniform(80, 420))
        pts.append((490 + math.cos(ang) * rad, 490 + math.sin(ang) * rad))
    # Prefer a readable graph: connect nearest neighbors
    for i, p in enumerate(pts):
        dists = sorted(((math.hypot(p[0] - q[0], p[1] - q[1]), j) for j, q in enumerate(pts) if j != i))
        for _, j in dists[:2]:
            q = pts[j]
            d.line((p[0], p[1], q[0], q[1]), fill=(250, 246, 240, 48), width=2)
    for i, (x, y) in enumerate(pts):
        r = 5 if i % 4 else 8
        col = (217, 75, 61, 220) if i % 5 == 0 else (201, 162, 39, 200) if i % 3 == 0 else (250, 246, 240, 180)
        d.ellipse((x - r, y - r, x + r, y + r), fill=col)
    # Central mark
    d.ellipse((466, 466, 514, 514), outline=(250, 246, 240, 160), width=3)
    d.ellipse((480, 480, 500, 500), fill=(217, 75, 61, 255))
    return img


def radar_art() -> Image.Image:
    w, h = 900, 900
    img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    cx = cy = 450
    for i, r in enumerate((90, 170, 260, 350, 420)):
        d.ellipse((cx - r, cy - r, cx + r, cy + r), outline=(27, 30, 36, 28 + i * 6), width=2)
    d.line((450, 40, 450, 860), fill=(27, 30, 36, 28), width=2)
    d.line((40, 450, 860, 450), fill=(27, 30, 36, 28), width=2)
    # Sweep wedge
    wedge = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    wd = ImageDraw.Draw(wedge)
    wd.pieslice((80, 80, 820, 820), 312, 348, fill=(217, 75, 61, 38))
    img = Image.alpha_composite(img, wedge)
    d = ImageDraw.Draw(img)
    blips = [(610, 280, 10, (217, 75, 61)), (520, 200, 7, (201, 162, 39)), (700, 430, 8, (47, 107, 90)), (400, 300, 6, (217, 75, 61))]
    for x, y, r, c in blips:
        d.ellipse((x - r, y - r, x + r, y + r), fill=c + (230,))
        d.ellipse((x - r * 3, y - r * 3, x + r * 3, y + r * 3), outline=c + (70,), width=2)
    return img


def build_assets() -> dict[str, Path]:
    ASSETS.mkdir(parents=True, exist_ok=True)
    paths: dict[str, Path] = {}

    paper_bg().save(ASSETS / "bg_paper.jpg", quality=94)
    paths["bg_paper"] = ASSETS / "bg_paper.jpg"
    ink_bg("cover").save(ASSETS / "bg_ink_cover.jpg", quality=94)
    paths["bg_ink_cover"] = ASSETS / "bg_ink_cover.jpg"
    ink_bg("section").save(ASSETS / "bg_ink_section.jpg", quality=94)
    paths["bg_ink_section"] = ASSETS / "bg_ink_section.jpg"
    ink_bg("plain").save(ASSETS / "bg_ink.jpg", quality=94)
    paths["bg_ink"] = ASSETS / "bg_ink.jpg"

    constellation().save(ASSETS / "constellation.png")
    paths["constellation"] = ASSETS / "constellation.png"
    radar_art().save(ASSETS / "radar_art.png")
    paths["radar_art"] = ASSETS / "radar_art.png"

    icon_specs = {
        "radar": ((217, 75, 61), (255, 236, 232)),
        "pen": ((47, 107, 90), (226, 238, 233)),
        "layout": ((201, 162, 39), (247, 238, 210)),
        "image": ((217, 75, 61), (255, 236, 232)),
        "book": ((47, 107, 90), (226, 238, 233)),
        "phone": ((28, 33, 43), (232, 230, 224)),
        "shield": ((201, 162, 39), (247, 238, 210)),
        "library": ((47, 107, 90), (226, 238, 233)),
        "nodes": ((217, 75, 61), (255, 236, 232)),
        "clock": ((28, 33, 43), (232, 230, 224)),
        "spark": ((201, 162, 39), (247, 238, 210)),
    }
    for name, (fg, bg) in icon_specs.items():
        p = ASSETS / f"icon_{name}.png"
        draw_icon(name, fg, bg).save(p)
        paths[f"icon_{name}"] = p

    # Soft card shadow tile
    sh = Image.new("RGBA", (800, 500), (0, 0, 0, 0))
    sd = ImageDraw.Draw(sh)
    sd.rounded_rectangle((20, 24, 780, 476), radius=36, fill=(40, 34, 28, 38))
    sh = sh.filter(ImageFilter.GaussianBlur(10))
    sh.save(ASSETS / "card_shadow.png")
    paths["card_shadow"] = ASSETS / "card_shadow.png"
    return paths


def set_run_font(run, name: str, size: float, color: RGBColor, bold: bool = False) -> None:
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.italic = False
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", name)


def add_text(
    slide,
    x,
    y,
    w,
    h,
    text: str,
    size: float,
    color: RGBColor,
    bold: bool = False,
    align=PP_ALIGN.LEFT,
    anchor=MSO_ANCHOR.TOP,
    font: str = FONT,
) -> None:
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    p.space_before = Pt(0)
    p.space_after = Pt(0)
    run = p.add_run()
    run.text = text
    set_run_font(run, font, size, color, bold)


def add_runs(slide, x, y, w, h, paragraphs: list[dict], anchor=MSO_ANCHOR.TOP) -> None:
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.anchor = anchor
    for i, spec in enumerate(paragraphs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = spec.get("align", PP_ALIGN.LEFT)
        p.space_before = Pt(spec.get("before", 0))
        p.space_after = Pt(spec.get("after", 0))
        p.line_spacing = spec.get("line", 1.15)
        run = p.add_run()
        run.text = spec["text"]
        set_run_font(run, spec.get("font", FONT), spec["size"], spec["color"], spec.get("bold", False))


def add_mixed(slide, x, y, w, h, runs: list[dict], align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP) -> None:
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    p.space_before = Pt(0)
    p.space_after = Pt(0)
    for spec in runs:
        run = p.add_run()
        run.text = spec["text"]
        set_run_font(run, spec.get("font", FONT), spec["size"], spec["color"], spec.get("bold", False))


def rect(slide, x, y, w, h, fill: RGBColor, line: RGBColor | None = None) -> None:
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
    s.shadow.inherit = False


def oval(slide, x, y, w, h, fill: RGBColor) -> None:
    s = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    s.line.fill.background()
    s.shadow.inherit = False


def rrect(slide, x, y, w, h, fill: RGBColor, adj: float = 0.12) -> None:
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    s.adjustments[0] = adj
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    s.line.fill.background()
    s.shadow.inherit = False


def picture(slide, key: str, x, y, w, h, paths: dict[str, Path]) -> None:
    slide.shapes.add_picture(str(paths[key]), Inches(x), Inches(y), Inches(w), Inches(h))


def bg(slide, key: str, paths: dict[str, Path]) -> None:
    slide.shapes.add_picture(str(paths[key]), Emu(0), Emu(0), SLIDE_W, SLIDE_H)


def footer(slide, page: int, total: int, label: str, dark: bool = False) -> None:
    ink = IVORY if dark else INK_TEXT
    mute = RGBColor(0xB8, 0xB0, 0xA4) if dark else WARM
    y = 7.12
    rect(slide, 0.70, y - 0.08, 11.93, 0.01, RGBColor(0x3A, 0x36, 0x30) if dark else LINE)
    add_text(slide, 0.70, y, 3.2, 0.28, "AIWriteX", 11, mute, True)
    add_text(slide, 4.2, y, 4.8, 0.28, label, 11, mute, False, PP_ALIGN.CENTER)
    add_text(slide, 10.4, y, 2.2, 0.28, f"{page:02d}  /  {total:02d}", 11, ink, True, PP_ALIGN.RIGHT)


def kicker(slide, x, y, text: str, color: RGBColor = EMBER) -> None:
    oval(slide, x, y + 0.07, 0.11, 0.11, color)
    add_text(slide, x + 0.20, y, 6.5, 0.28, text.upper(), 12, color, True)


def blank(prs: Presentation):
    return prs.slides.add_slide(prs.slide_layouts[6])


def slide_cover(prs, paths, total):
    s = blank(prs)
    bg(s, "bg_ink_cover", paths)
    picture(s, "constellation", 7.25, 0.35, 5.95, 5.95, paths)
    kicker(s, 0.85, 1.72, "Product briefing  ·  phiên bản 2.4.8", BRASS)
    add_mixed(
        s,
        0.82,
        2.08,
        7.4,
        1.15,
        [
            {"text": "AIWrite", "size": 60, "color": IVORY, "bold": True},
            {"text": "X", "size": 60, "color": EMBER, "bold": True},
        ],
    )
    rect(s, 0.85, 3.28, 0.72, 0.055, EMBER)
    add_text(s, 0.85, 3.48, 7.0, 0.48, "Nền tảng sáng tạo nội dung thông minh", 22, IVORY, False)
    add_text(
        s,
        0.85,
        4.08,
        6.6,
        0.95,
        "Chọn đề tài nóng, viết, dàn trang, minh họa và đăng — một dây chuyền tự động, không phải một hộp chat.",
        16,
        RGBColor(0xC9, 0xC2, 0xB6),
    )
    rrect(s, 0.85, 5.28, 3.55, 0.42, EMBER, 0.5)
    add_text(s, 0.85, 5.30, 3.55, 0.38, "CrewAI  ·  AIForge  ·  V2.4.8", 12, WHITE, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    add_text(s, 4.58, 5.32, 3.4, 0.36, "Nhà sáng tạo và đội vận hành", 13, MUTED, False, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
    add_text(s, 0.85, 6.85, 4.0, 0.28, "aiwritex.voidai.cc", 12, BRASS, False)
    add_text(s, 8.6, 6.85, 3.9, 0.28, "Giới thiệu sản phẩm  ·  2026", 12, MUTED, False, PP_ALIGN.RIGHT)


def slide_agenda(prs, paths, total):
    s = blank(prs)
    bg(s, "bg_paper", paths)
    kicker(s, 0.70, 0.42, "Hành trình 30 phút")
    add_text(s, 0.70, 0.78, 5.4, 1.35, "Năm chương,\nmột câu chuyện.", 32, INK_TEXT, True)
    add_text(
        s,
        0.70,
        2.30,
        4.6,
        1.3,
        "Từ áp lực vận hành nội dung đến dây chuyền hoàn chỉnh: đề tài, chất lượng, thị giác và phân phối.",
        15,
        WARM,
    )
    items = [
        ("01", "Bối cảnh", "Vì sao tốc độ nội dung đang chậm hơn thuật toán."),
        ("02", "Giải pháp", "AIWriteX là xưởng nội dung, không phải chatbot."),
        ("03", "Năng lực", "Radar, nền tảng, chuyên môn, thị giác, tiểu thuyết."),
        ("04", "Công nghệ", "Đa tác nhân CrewAI, tìm kiếm thời gian thực."),
        ("05", "Bắt đầu", "Bản phần mềm một chạm hoặc mã nguồn tùy biến."),
    ]
    top = 0.55
    for i, (num, title, desc) in enumerate(items):
        y = top + i * 1.18
        rrect(s, 6.55, y, 6.05, 1.05, IVORY, 0.10)
        rect(s, 6.55, y, 6.05, 0.07, EMBER if i % 2 == 0 else BRASS)
        add_text(s, 6.85, y + 0.16, 0.70, 0.36, num, 16, EMBER, True)
        add_text(s, 7.60, y + 0.14, 4.7, 0.36, title, 18, INK_TEXT, True)
        add_text(s, 7.60, y + 0.52, 4.7, 0.40, desc, 13, WARM, False)
    footer(s, 2, total, "Mục lục")


def slide_problem(prs, paths, total):
    s = blank(prs)
    bg(s, "bg_paper", paths)
    kicker(s, 0.70, 0.40, "Bối cảnh")
    add_text(s, 0.70, 0.74, 11.8, 0.70, "Người sáng tạo đang chạy sau thuật toán", 30, INK_TEXT, True)
    add_text(
        s,
        0.70,
        1.48,
        11.2,
        0.55,
        "Ý tưởng tốt không đủ. Thiếu tốc độ, thiếu bản sắc, thiếu một hệ thống phân phối thống nhất.",
        16,
        WARM,
    )
    cards = [
        ("01", "Trễ nhịp nóng", "Đề tài lên sóng rồi mới viết. Bài ra cửa khi đỉnh đã qua — đọc ít, lan tỏa yếu.", EMBER),
        ("02", "Giống nhau đến nhàm", "Văn AI đều, vô cảm, dễ bị đánh dấu là máy viết. Người đọc bỏ cuộc từ đoạn mở.", BRASS),
        ("03", "Vận hành rời rạc", "WeChat, Xiaohongshu, Toutiao — mỗi nơi một quy trình, một định dạng, một đội ngũ đuối sức.", FOREST),
    ]
    for i, (num, title, body, accent) in enumerate(cards):
        x = 0.70 + i * 4.10
        rrect(s, x, 2.28, 3.90, 4.15, IVORY, 0.08)
        rect(s, x, 2.28, 3.90, 0.08, accent)
        add_text(s, x + 0.32, 2.58, 3.26, 0.40, num, 15, accent, True)
        add_text(s, x + 0.32, 3.10, 3.26, 1.05, title, 22, INK_TEXT, True)
        add_text(s, x + 0.32, 4.28, 3.26, 1.70, body, 15, WARM, False)
    footer(s, 3, total, "Bối cảnh")


def slide_solution(prs, paths, total):
    s = blank(prs)
    bg(s, "bg_ink", paths)
    kicker(s, 0.70, 0.42, "Giải pháp", BRASS)
    add_text(s, 0.70, 0.78, 8.6, 1.15, "Một xưởng nội dung,\nkhông phải một hộp chat.", 30, IVORY, True)
    add_text(
        s,
        0.70,
        2.10,
        7.4,
        1.15,
        "AIWriteX ghép radar xu hướng, tìm kiếm thời gian thực, đa tác nhân, dàn trang và đăng bài thành một dây chuyền. Bài ra cửa nhanh hơn đỉnh sóng — và vẫn mang giọng người.",
        15,
        RGBColor(0xC9, 0xC2, 0xB6),
    )
    pillars = [
        ("Đề tài", "Radar nóng toàn mạng. Cảnh báo ngựa ô trước 2–6 giờ."),
        ("Chất lượng", "Đa tác nhân, khử vị AI, chuyên môn theo ngành."),
        ("Thị giác", "23 kiểu dàn trang, 32 mẫu ảnh, sinh ảnh trong luồng."),
        ("Phân phối", "WeChat, Xiaohongshu, Baijiahao, Toutiao, tiểu thuyết, Weibo."),
    ]
    for i, (t, b) in enumerate(pillars):
        x = 0.70 + (i % 2) * 4.05
        y = 3.50 + (i // 2) * 1.55
        rrect(s, x, y, 3.88, 1.40, INK_2, 0.10)
        rect(s, x, y, 3.88, 0.07, EMBER if i % 2 == 0 else BRASS)
        add_text(s, x + 0.28, y + 0.18, 3.40, 0.36, t, 16, IVORY, True)
        add_text(s, x + 0.28, y + 0.58, 3.40, 0.68, b, 13, MUTED, False)
    picture(s, "icon_spark", 10.55, 0.85, 1.55, 1.55, paths)
    add_text(s, 9.95, 2.55, 2.75, 0.70, "Một lần chạy.\nBài sẵn sàng đăng.", 14, BRASS, True, PP_ALIGN.RIGHT)
    footer(s, 4, total, "Giải pháp", dark=True)


def slide_section(prs, paths, total):
    s = blank(prs)
    bg(s, "bg_ink_section", paths)
    add_text(s, 0.85, 2.15, 2.2, 0.40, "03", 18, BRASS, True)
    rect(s, 1.45, 2.30, 0.70, 0.04, EMBER)
    add_text(s, 0.85, 2.60, 11.4, 1.10, "Năng lực cốt lõi", 48, IVORY, True)
    add_text(
        s,
        0.85,
        3.85,
        9.2,
        0.70,
        "Từ tín hiệu nóng đến bài đăng hoàn chỉnh — sáu năng lực đứng trên cùng một dây chuyền.",
        18,
        RGBColor(0xC9, 0xC2, 0xB6),
    )
    footer(s, 5, total, "Chương", dark=True)


def slide_workflow(prs, paths, total):
    s = blank(prs)
    bg(s, "bg_paper", paths)
    kicker(s, 0.70, 0.40, "Dây chuyền")
    add_text(s, 0.70, 0.74, 11.5, 0.62, "Sáu nhịp. Một lần chạy.", 30, INK_TEXT, True)
    add_text(
        s,
        0.70,
        1.40,
        11.2,
        0.45,
        "Nhà nghiên cứu, nhà văn, biên tập và nhà thiết kế làm việc nối tiếp — bạn chỉ bấm bắt đầu.",
        15,
        WARM,
    )
    steps = [
        ("01", "Chọn đề tài", "Radar nóng và biển xanh từ thư viện riêng."),
        ("02", "Tìm & tham chiếu", "AIForge tìm kiếm thời gian thực, lấy bài đối thủ."),
        ("03", "Viết đa tác nhân", "CrewAI chia vai: nghiên cứu, viết, duyệt."),
        ("04", "Dàn trang", "23 kiểu Markdown, HTML theo nền tảng."),
        ("05", "Minh họa", "Sinh ảnh trong luồng, 32 mẫu chuyên nghiệp."),
        ("06", "Đăng / hẹn giờ", "Nháp, đăng, nhiều tài khoản, ảnh dài."),
    ]
    rect(s, 1.28, 2.72, 10.72, 0.025, LINE)
    for i, (num, title, body) in enumerate(steps):
        x = 0.78 + i * 2.05
        oval(s, x + 0.68, 2.52, 0.42, 0.42, EMBER if i % 2 == 0 else FOREST)
        add_text(s, x + 0.68, 2.56, 0.42, 0.34, str(i + 1), 12, WHITE, True, PP_ALIGN.CENTER)
        add_text(s, x, 3.18, 1.90, 0.70, title, 15, INK_TEXT, True, PP_ALIGN.CENTER)
        add_text(s, x, 3.90, 1.90, 1.35, body, 12, WARM, False, PP_ALIGN.CENTER)
    rrect(s, 0.70, 5.50, 11.93, 1.18, IVORY, 0.10)
    add_text(
        s,
        0.98,
        5.68,
        11.4,
        0.82,
        "Hai chế độ cùng một lõi: phần mềm cho người không muốn đụng mã — và chế độ phát triển khi bạn cần tùy biến sâu config.yaml, mẫu và mô hình.",
        15,
        INK_TEXT,
        False,
        PP_ALIGN.LEFT,
        MSO_ANCHOR.MIDDLE,
    )
    footer(s, 6, total, "Dây chuyền")


def slide_radar(prs, paths, total):
    s = blank(prs)
    bg(s, "bg_paper", paths)
    kicker(s, 0.70, 0.40, "Radar nóng")
    add_text(s, 0.70, 0.74, 7.4, 1.15, "Vào sóng trước\nđám đông.", 32, INK_TEXT, True)
    add_text(
        s,
        0.70,
        2.05,
        6.8,
        0.85,
        "Động cơ dự báo lưu lượng riêng: thuật toán vật lý cộng phán đoán mô hình. Gom Weibo, Douyin, Xiaohongshu và bảng nóng — từ chối nội dung đã cũ.",
        15,
        WARM,
    )
    points = [
        ("Trước 2–6 giờ", "Khóa chủ đề tiềm năng trước khi đỉnh xuất hiện trên bảng nóng."),
        ("Đào ngựa ô", "Nhiệt gần 0 nhưng dự báo tăng mạnh trong 12 giờ — cảnh báo sớm."),
        ("Dàn ý điểm nổ", "Phân tích chủ đề thành khung viết và hướng dẫn hoàn chỉnh."),
        ("Một chạm vào luồng", "Đưa đề tài thẳng vào sinh bài, dàn trang và đăng."),
    ]
    for i, (t, b) in enumerate(points):
        y = 3.05 + i * 0.88
        rrect(s, 0.70, y, 7.15, 0.78, IVORY, 0.12)
        oval(s, 0.92, y + 0.26, 0.26, 0.26, EMBER if i % 2 == 0 else BRASS)
        add_text(s, 1.38, y + 0.08, 6.2, 0.30, t, 15, INK_TEXT, True)
        add_text(s, 1.38, y + 0.40, 6.2, 0.30, b, 12, WARM, False)
    picture(s, "radar_art", 8.25, 1.20, 4.45, 4.45, paths)
    add_text(s, 8.30, 5.72, 4.4, 0.70, "Nhiệt 0 hôm nay.\nĐỉnh sóng ngày mai.", 14, FOREST, True, PP_ALIGN.CENTER)
    footer(s, 7, total, "Radar nóng")


def slide_platforms(prs, paths, total):
    s = blank(prs)
    bg(s, "bg_paper", paths)
    kicker(s, 0.70, 0.40, "Ma trận nền tảng")
    add_text(s, 0.70, 0.74, 12.0, 0.58, "Một xưởng. Sáu điểm chạm.", 30, INK_TEXT, True)
    add_text(
        s,
        0.70,
        1.38,
        11.6,
        0.40,
        "Không còn kẹt ở một WeChat. Cùng một bài gốc, tách bản theo thói quen đọc của từng kênh.",
        15,
        WARM,
    )
    plats = [
        ("WeChat", "Ảnh-chữ, dán ảnh, nháp, đăng, ảnh dài, HTML theo mẫu, TXT và Markdown."),
        ("Xiaohongshu", "Ảnh-chữ, nháp, đăng tự động, chế độ ảnh dài cho feed."),
        ("Baijiahao", "Ảnh-chữ, dán ảnh, nháp, đăng, ảnh dài, HTML / MD / TXT."),
        ("Toutiao", "Ảnh-chữ, dán ảnh, nháp, đăng, ảnh dài, HTML theo mẫu."),
        ("Tomato Novel", "Đăng tiểu thuyết, tạo quyển, nháp, tự động xuất bản, TXT."),
        ("Weibo", "Ảnh-chữ, đăng tự động, TXT và Markdown."),
    ]
    accents = [EMBER, BRASS, FOREST, INK, EMBER, BRASS]
    for i, ((name, body), acc) in enumerate(zip(plats, accents)):
        x = 0.70 + (i % 3) * 4.10
        y = 2.00 + (i // 3) * 2.30
        rrect(s, x, y, 3.92, 2.12, IVORY, 0.09)
        rect(s, x, y, 3.92, 0.08, acc)
        add_text(s, x + 0.28, y + 0.28, 3.36, 0.42, name, 18, INK_TEXT, True)
        add_text(s, x + 0.28, y + 0.78, 3.36, 1.10, body, 13, WARM, False)
    footer(s, 8, total, "Nền tảng")


def slide_tracks(prs, paths, total):
    s = blank(prs)
    bg(s, "bg_paper", paths)
    kicker(s, 0.70, 0.40, "Chuyên gia theo ngành")
    add_text(s, 0.70, 0.74, 8.8, 1.10, "Viết như chủ bút\nchuyên ngành.", 32, INK_TEXT, True)
    add_text(
        s,
        0.70,
        2.00,
        7.2,
        1.15,
        "Không phải một nhãn dán. Mỗi tuyến chuyên môn nhúng chân dung độc giả, ranh giới nội dung, nhịp cấu trúc, giọng văn, ngưỡng chất lượng và yêu cầu tuân thủ vào cùng một luồng sinh bài.",
        15,
        WARM,
    )
    tracks = [
        "Sức khỏe & dưỡng sinh",
        "Công nghệ & số",
        "Thời sự",
        "Giải trí",
        "Tâm lý & cảm xúc",
        "Sự nghiệp",
        "Văn hóa & lịch sử",
        "Tài chính",
        "Giáo dục",
        "Ẩm thực & du lịch",
    ]
    for i, name in enumerate(tracks):
        x = 0.70 + (i % 5) * 2.45
        y = 3.32 + (i // 5) * 1.22
        rrect(s, x, y, 2.32, 1.08, IVORY, 0.16)
        add_text(s, x + 0.08, y + 0.12, 2.16, 0.28, f"{i + 1:02d}", 11, EMBER, True, PP_ALIGN.CENTER)
        add_text(s, x + 0.08, y + 0.42, 2.16, 0.52, name, 13, INK_TEXT, True, PP_ALIGN.CENTER)
    add_text(
        s,
        0.70,
        5.85,
        11.9,
        0.70,
        "Một tuyến có nhiều phiên bản mẫu — tách độc giả, độ sâu và chiến lược diễn đạt. Phù hợp khi bạn vận hành lâu dài cùng một chuyên mục.",
        14,
        WARM,
    )
    footer(s, 9, total, "Chuyên môn")


def slide_visual(prs, paths, total):
    s = blank(prs)
    bg(s, "bg_paper", paths)
    kicker(s, 0.70, 0.40, "Xưởng thị giác")
    add_text(s, 0.70, 0.74, 12.0, 0.58, "Không chỉ “có ảnh”. Có hệ thống nhìn.", 28, INK_TEXT, True)
    stats = [
        ("23", "kiểu dàn trang Markdown", "Chín nhóm chủ đề, chỉnh cho WeChat và feed."),
        ("32", "mẫu ảnh chuyên nghiệp", "Chín nhóm. Ảnh và chữ đi cùng một nhịp."),
        ("9", "nhóm chủ đề thị giác", "Ảnh trong luồng tự vào kho. Import hoặc sinh mới."),
    ]
    for i, (n, t, b) in enumerate(stats):
        x = 0.70 + i * 4.10
        rrect(s, x, 1.55, 3.92, 2.55, IVORY, 0.08)
        add_text(s, x + 0.28, 1.72, 3.36, 0.85, n, 40, EMBER if i != 1 else BRASS if i == 1 else FOREST, True)
        add_text(s, x + 0.28, 2.58, 3.36, 0.55, t, 16, INK_TEXT, True)
        add_text(s, x + 0.28, 3.18, 3.36, 0.70, b, 13, WARM, False)
    items = [
        ("icon_layout", "Mẫu Markdown", "Chín nhóm sẵn. Chọn theo loại đề tài hoặc để hệ thống chọn ngẫu nhiên."),
        ("icon_image", "Mẫu ảnh", "Ảnh bìa và minh họa theo phong cách tạp chí, ghi chú, thương mại."),
        ("icon_spark", "Prompt Center", "Kho câu lệnh sinh ảnh. Học cách điều khiển, không chỉ bấm một nút."),
        ("icon_pen", "Phòng thí nghiệm", "Sửa tham số, sinh lại, giữ bản đạt. Ảnh đạt chuẩn thì vào thư viện."),
    ]
    for i, (ic, t, b) in enumerate(items):
        x = 0.70 + i * 3.08
        picture(s, ic, x, 4.35, 0.58, 0.58, paths)
        add_text(s, x + 0.70, 4.38, 2.25, 0.40, t, 14, INK_TEXT, True)
        add_text(s, x, 5.08, 2.92, 1.35, b, 13, WARM, False)
    footer(s, 10, total, "Thị giác")


def slide_novel(prs, paths, total):
    s = blank(prs)
    bg(s, "bg_paper", paths)
    kicker(s, 0.70, 0.40, "Tiểu thuyết nối tiếp")
    add_text(s, 0.70, 0.74, 7.6, 1.10, "Máy viết dài hơi,\nkhông quên nhân vật.", 30, INK_TEXT, True)
    add_text(
        s,
        0.70,
        2.00,
        6.9,
        1.05,
        "Từ tia ý tưởng đến chương nối chương. Hệ thống nhớ ba tầng — ngắn, trung, toàn cục — để nhân vật không sụp, cốt truyện không tự mâu thuẫn.",
        15,
        WARM,
    )
    flow = "Tạo truyện  →  Đại cương  →  Quyển  →  Nhân vật  →  Chương  →  Phục bút"
    rrect(s, 0.70, 3.20, 7.05, 0.70, IVORY, 0.16)
    add_text(s, 0.86, 3.32, 6.75, 0.48, flow, 13, INK_TEXT, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    feats = [
        ("DNA nhân vật", "Không chỉ tên. Khối tính cách nhiều chiều, một chạm mở rộng thư viện người."),
        ("Khởi tạo nhanh", "Thế giới, nhân vật chính, đại cương và cấu trúc quyển dựng trong một bước."),
        ("Giọng người", "Khử vị AI trên chương dài. Chủ đề đọc sẵn, đăng thẳng WeChat."),
    ]
    for i, (t, b) in enumerate(feats):
        y = 4.10 + i * 0.85
        add_text(s, 0.70, y, 7.0, 0.30, t, 15, INK_TEXT, True)
        add_text(s, 0.70, y + 0.30, 7.0, 0.48, b, 13, WARM, False)
    rrect(s, 8.15, 0.95, 4.45, 5.55, INK, 0.08)
    picture(s, "icon_book", 9.48, 1.35, 1.70, 1.70, paths)
    add_text(s, 8.45, 3.25, 3.85, 0.70, "Ba tầng nhớ", 22, IVORY, True, PP_ALIGN.CENTER)
    add_text(
        s,
        8.50,
        4.00,
        3.75,
        2.10,
        "Ngắn hạn giữ cảnh đang viết.\nTrung hạn giữ cung nhân vật.\nToàn cục giữ luật thế giới.\n\nHết “ăn setting”. Hết lệch giọng.",
        14,
        MUTED,
        False,
        PP_ALIGN.CENTER,
    )
    footer(s, 11, total, "Tiểu thuyết")


def slide_mobile_deai(prs, paths, total):
    s = blank(prs)
    bg(s, "bg_paper", paths)
    kicker(s, 0.70, 0.40, "Vận hành từ xa  ·  giọng người")
    add_text(s, 0.70, 0.74, 12.0, 0.58, "Rời bàn phím. Giữ bản sắc.", 30, INK_TEXT, True)
    rrect(s, 0.70, 1.55, 6.00, 5.00, IVORY, 0.07)
    picture(s, "icon_phone", 0.98, 1.82, 0.72, 0.72, paths)
    add_text(s, 1.85, 1.92, 4.5, 0.50, "Tác nhân điện thoại", 20, INK_TEXT, True)
    add_text(
        s,
        0.98,
        2.70,
        5.40,
        0.85,
        "Điều khiển AIWriteX từ QQ, DingTalk, Feishu, Discord hoặc Telegram. Lệnh cố định khi cần nhanh — hội thoại tự nhiên khi cần linh hoạt.",
        14,
        WARM,
    )
    bots = ["QQ", "DingTalk", "Feishu", "Discord", "Telegram"]
    chip_w, gap = 1.58, 0.14
    row1 = bots[:3]
    row2 = bots[3:]
    row1_x = 0.98
    row2_x = 0.98 + (3 * chip_w + 2 * gap - (2 * chip_w + gap)) / 2
    for i, name in enumerate(row1):
        x = row1_x + i * (chip_w + gap)
        rrect(s, x, 3.75, chip_w, 0.62, PAPER, 0.28)
        add_text(s, x, 3.75, chip_w, 0.62, name, 13, INK_TEXT, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    for i, name in enumerate(row2):
        x = row2_x + i * (chip_w + gap)
        rrect(s, x, 4.52, chip_w, 0.62, PAPER, 0.28)
        add_text(s, x, 4.52, chip_w, 0.62, name, 13, INK_TEXT, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    add_text(s, 0.98, 5.70, 5.40, 0.55, "Cấu hình một lần. Làm việc từ túi áo.", 13, FOREST, True)

    rrect(s, 6.95, 1.55, 5.68, 5.00, INK, 0.07)
    picture(s, "icon_shield", 7.22, 1.82, 0.72, 0.72, paths)
    add_text(s, 8.10, 1.92, 4.2, 0.50, "Khử vị AI", 20, IVORY, True)
    add_text(
        s,
        7.22,
        2.70,
        5.15,
        0.80,
        "Không phải thay từ đồng nghĩa. Hệ thống phá chuỗi xác suất của văn máy — từ gốc, không từ bề mặt.",
        14,
        MUTED,
    )
    deai = [
        ("Bắt chước DNA từ ngữ", "Lấy “vân chữ” bài tham chiếu, nhúng vào bản sinh."),
        ("Phá cấu trúc máy", "Làm phẳng list, xen ngắn dài, bớt liên từ máy."),
        ("Nhiễu cảm xúc", "Thêm góc nhìn chủ quan, câu hỏi tu từ, nhiệt độ người."),
    ]
    for i, (t, b) in enumerate(deai):
        y = 3.60 + i * 0.85
        add_text(s, 7.22, y, 5.15, 0.30, t, 14, BRASS, True)
        add_text(s, 7.22, y + 0.30, 5.15, 0.42, b, 13, RGBColor(0xC9, 0xC2, 0xB6), False)
    footer(s, 12, total, "Di động & giọng người")


def slide_library(prs, paths, total):
    s = blank(prs)
    bg(s, "bg_paper", paths)
    kicker(s, 0.70, 0.40, "Thư viện tư liệu")
    add_text(s, 0.70, 0.74, 12.0, 0.58, "Kho tư liệu riêng nằm trên máy bạn.", 28, INK_TEXT, True)
    add_text(
        s,
        0.70,
        1.40,
        11.8,
        0.45,
        "AIWriteX không chỉ viết. Nó quản lý tài sản chữ và ảnh — lưu local, tìm theo nghĩa, trộn thành bản gốc.",
        15,
        WARM,
    )
    blocks = [
        ("icon_library", "Kho WeChat riêng", "Một chạm lấy toàn bộ bài một kênh. Ảnh và chữ lưu local, xuất Markdown hoặc HTML."),
        ("icon_radar", "Đào đề tài biển xanh", "Thuật toán nhiều chiều đọc kho local, gợi ý đề tài còn khoảng trống."),
        ("icon_nodes", "Ba góc vào + điểm", "Mỗi đề tài có ba cách mở bài và điểm tư liệu tham chiếu."),
        ("icon_pen", "Hòa trộn nhiều bài", "Chọn vài bài nóng. Hệ thống loại trùng, chắt ý, dựng lại thành bản gốc sắc."),
    ]
    for i, (ic, t, b) in enumerate(blocks):
        x = 0.70 + (i % 2) * 6.20
        y = 2.10 + (i // 2) * 2.20
        rrect(s, x, y, 5.95, 2.00, IVORY, 0.08)
        picture(s, ic, x + 0.28, y + 0.32, 0.70, 0.70, paths)
        add_text(s, x + 1.15, y + 0.32, 4.50, 0.42, t, 18, INK_TEXT, True)
        add_text(s, x + 1.15, y + 0.82, 4.50, 0.95, b, 14, WARM, False)
    footer(s, 13, total, "Tư liệu")


def slide_tech(prs, paths, total):
    s = blank(prs)
    bg(s, "bg_ink", paths)
    kicker(s, 0.70, 0.42, "Công nghệ", BRASS)
    add_text(s, 0.70, 0.78, 12.0, 0.62, "Bốn lớp đứng sau một nút bấm.", 30, IVORY, True)
    layers = [
        ("CrewAI", "Nhà nghiên cứu → nhà văn → biên tập → nhà thiết kế. Vai rõ, bàn giao rõ."),
        ("AIForge", "Tìm kiếm đa chiến lược, lấy tin mới, tham chiếu bài đang chạy."),
        ("Máy biến đổi", "Đổi thể loại, xuyên không, nhập vai. Một tư liệu, nhiều bản."),
        ("Hai cửa vào", "Phần mềm một chạm cho đội vận hành. Mã nguồn cho đội kỹ thuật."),
    ]
    for i, (t, b) in enumerate(layers):
        x = 0.70 + i * 3.10
        rrect(s, x, 1.70, 2.95, 3.15, INK_2, 0.08)
        add_text(s, x + 0.22, 1.92, 2.50, 0.40, f"0{i + 1}", 14, BRASS, True)
        add_text(s, x + 0.22, 2.40, 2.50, 0.85, t, 18, IVORY, True)
        add_text(s, x + 0.22, 3.35, 2.50, 1.25, b, 13, MUTED, False)
    add_text(
        s,
        0.70,
        5.15,
        11.9,
        1.35,
        "Mô hình linh hoạt: OpenRouter và nhiều nhà cung cấp. Ảnh bìa qua Ali hoặc nguồn ngẫu nhiên khi cần tiết kiệm. Cấu hình nằm ở config.yaml và aiforge.toml — hoặc chỉnh trực tiếp trên giao diện.",
        14,
        RGBColor(0xC9, 0xC2, 0xB6),
    )
    footer(s, 14, total, "Công nghệ", dark=True)


def slide_cta(prs, paths, total):
    s = blank(prs)
    bg(s, "bg_ink_cover", paths)
    kicker(s, 0.85, 0.85, "Bắt đầu", BRASS)
    add_text(s, 0.85, 1.22, 11.4, 0.85, "Ba bước. Bài đầu tiên trong ngày.", 32, IVORY, True)
    steps = [
        ("01", "Mở cửa", "Tải bản chính thức tại aiwritex.voidai.cc — hoặc clone mã nguồn trên GitHub."),
        ("02", "Chìa khóa", "Điền WeChat AppID / AppSecret và API key mô hình. Phần còn lại giữ mặc định cũng chạy."),
        ("03", "Chạy", "Bấm bắt đầu. Chọn đề tài, chờ dây chuyền: viết, dàn trang, minh họa, đưa vào nháp hoặc đăng."),
    ]
    for i, (n, t, b) in enumerate(steps):
        x = 0.85 + i * 4.05
        rrect(s, x, 2.30, 3.88, 2.55, INK_2, 0.08)
        add_text(s, x + 0.28, 2.48, 3.32, 0.36, n, 14, BRASS, True)
        add_text(s, x + 0.28, 2.90, 3.32, 0.42, t, 18, IVORY, True)
        add_text(s, x + 0.28, 3.42, 3.32, 1.20, b, 13, MUTED, False)
    rrect(s, 0.85, 5.15, 5.55, 1.15, EMBER, 0.10)
    add_text(s, 1.05, 5.28, 5.15, 0.40, "Bản thương mại ổn định", 16, WHITE, True)
    add_text(s, 1.05, 5.70, 5.15, 0.40, "aiwritex.voidai.cc", 15, RGBColor(0xFF, 0xE8, 0xE4), False)
    rrect(s, 6.65, 5.15, 5.80, 1.15, INK_2, 0.10)
    add_text(s, 6.85, 5.28, 5.40, 0.40, "Mã nguồn mở", 16, IVORY, True)
    add_text(s, 6.85, 5.70, 5.40, 0.40, "github.com/iniwap/AIWriteX", 15, BRASS, False)
    add_text(s, 0.85, 6.55, 11.6, 0.35, "AIWriteX  ·  Nền tảng sáng tạo nội dung thông minh  ·  V2.4.8", 12, MUTED, False)
    footer(s, 15, total, "Bắt đầu", dark=True)


def disable_placeholders(prs: Presentation) -> None:
    # Widescreen 16:9
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H


def build() -> Path:
    ASSETS.mkdir(parents=True, exist_ok=True)
    OUTPUT.mkdir(parents=True, exist_ok=True)
    paths = build_assets()
    prs = Presentation()
    disable_placeholders(prs)
    total = 15
    slide_cover(prs, paths, total)
    slide_agenda(prs, paths, total)
    slide_problem(prs, paths, total)
    slide_solution(prs, paths, total)
    slide_section(prs, paths, total)
    slide_workflow(prs, paths, total)
    slide_radar(prs, paths, total)
    slide_platforms(prs, paths, total)
    slide_tracks(prs, paths, total)
    slide_visual(prs, paths, total)
    slide_novel(prs, paths, total)
    slide_mobile_deai(prs, paths, total)
    slide_library(prs, paths, total)
    slide_tech(prs, paths, total)
    slide_cta(prs, paths, total)
    prs.save(str(PPTX_PATH))
    return PPTX_PATH


if __name__ == "__main__":
    path = build()
    print(f"Wrote {path}")
