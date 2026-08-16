#!/usr/bin/env python3
"""AIWriteX briefing — white + navy geometric academic template."""

from __future__ import annotations

from pathlib import Path

import numpy as np
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter, ImageOps
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

ROOT = Path(__file__).resolve().parent
ASSETS = ROOT / "assets"
PHOTOS = ASSETS / "photos"
PREP = ASSETS / "prepared"
PPTX_PATH = ROOT / "AIWriteX-Nen-Tang-Sang-Tao.pptx"
ROOT_COPY = ROOT.parent / "AIWriteX-Nen-Tang-Sang-Tao.pptx"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
TOTAL = 15

# One typeface family for a designed template.
FONT = "Montserrat"

# White + navy academic system. No warm dusk, no glow.
NAVY = RGBColor(0x0B, 0x1F, 0x3A)
NAVY_MID = RGBColor(0x14, 0x32, 0x58)
BLUE = RGBColor(0x1E, 0x4E, 0x8C)
ICE = RGBColor(0xE6, 0xED, 0xF5)
MIST = RGBColor(0xF5, 0xF7, 0xFA)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RULE = RGBColor(0xD2, 0xDB, 0xE6)
BODY = RGBColor(0x3A, 0x47, 0x59)
MUTED = RGBColor(0x6A, 0x78, 0x8B)
HAIR = RGBColor(0xB7, 0xC3, 0xD1)

MX = 0.62
FOOT_Y = 7.10


def set_run_font(run, size: float, color: RGBColor, bold: bool = False) -> None:
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = False
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", FONT)


def add_text(slide, x, y, w, h, text, size, color, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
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
    set_run_font(run, size, color, bold)


def add_runs(slide, x, y, w, h, paragraphs, anchor=MSO_ANCHOR.TOP):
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
        p.line_spacing = spec.get("line", 1.12)
        run = p.add_run()
        run.text = spec["text"]
        set_run_font(run, spec["size"], spec["color"], spec.get("bold", False))


def add_mixed(slide, x, y, w, h, runs, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    for spec in runs:
        run = p.add_run()
        run.text = spec["text"]
        set_run_font(run, spec["size"], spec["color"], spec.get("bold", False))


def rect(slide, x, y, w, h, fill):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    s.line.fill.background()
    s.shadow.inherit = False


def rrect(slide, x, y, w, h, fill, adj=0.08):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    s.adjustments[0] = adj
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    s.line.fill.background()
    s.shadow.inherit = False


def oval(slide, x, y, w, h, fill):
    s = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    s.line.fill.background()
    s.shadow.inherit = False


def pic(slide, path: Path, x, y, w, h):
    slide.shapes.add_picture(str(path), Inches(x), Inches(y), Inches(w), Inches(h))


def blank(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def fade(slide):
    sld = slide._element
    for child in list(sld):
        if child.tag == qn("p:transition"):
            sld.remove(child)
    tr = etree.SubElement(sld, qn("p:transition"))
    tr.set("spd", "med")
    etree.SubElement(tr, qn("p:fade"))


def canvas(slide, navy_top=True):
    rect(slide, 0, 0, 13.333, 7.5, MIST)
    if navy_top:
        rect(slide, 0, 0, 13.333, 0.07, NAVY)


def footer(slide, page: int, label: str):
    rect(slide, MX, FOOT_Y - 0.08, 12.09, 0.012, RULE)
    add_text(slide, MX, FOOT_Y, 3.4, 0.26, "AIWriteX", 10, NAVY, True)
    add_text(slide, 4.4, FOOT_Y, 4.5, 0.26, label.upper(), 10, MUTED, False, PP_ALIGN.CENTER)
    add_text(slide, 10.2, FOOT_Y, 2.5, 0.26, f"{page:02d}  /  {TOTAL:02d}", 10, NAVY, True, PP_ALIGN.RIGHT)


def kicker(slide, text: str, x=MX, y=0.28):
    rect(slide, x, y + 0.07, 0.22, 0.07, BLUE)
    add_text(slide, x + 0.32, y, 8.0, 0.24, text.upper(), 11, BLUE, True)


def title(slide, text: str, y=0.52, w=12.0, size=26):
    add_text(slide, MX, y, w, 0.70, text, size, NAVY, True)


# ---------------------------------------------------------------------------
# Photo + icon preparation
# ---------------------------------------------------------------------------

def crop_cover(im: Image.Image, size: tuple[int, int]) -> Image.Image:
    tw, th = size
    im = ImageOps.exif_transpose(im).convert("RGB")
    sw, sh = im.size
    target = tw / th
    if sw / sh > target:
        nw = int(sh * target)
        left = (sw - nw) // 2
        im = im.crop((left, 0, left + nw, sh))
    else:
        nh = int(sw / target)
        top = (sh - nh) // 2
        im = im.crop((0, top, sw, top + nh))
    return im.resize(size, Image.Resampling.LANCZOS)


def grade(im: Image.Image) -> Image.Image:
    """Cool, slightly desaturated grade so photos sit in the navy system."""
    im = ImageEnhance.Color(im).enhance(0.78)
    im = ImageEnhance.Contrast(im).enhance(1.06)
    arr = np.asarray(im).astype(np.float32)
    arr[..., 0] *= 0.92
    arr[..., 2] = np.clip(arr[..., 2] * 1.06, 0, 255)
    return Image.fromarray(arr.astype(np.uint8), "RGB")


def rounded(im: Image.Image, radius: int) -> Image.Image:
    mask = Image.new("L", im.size, 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, im.size[0] - 1, im.size[1] - 1), radius, fill=255)
    out = im.convert("RGBA")
    out.putalpha(mask)
    return out


def save_photo(name: str, src: str, size: tuple[int, int], radius: int = 28) -> Path:
    PREP.mkdir(parents=True, exist_ok=True)
    im = grade(crop_cover(Image.open(PHOTOS / src), size))
    out = PREP / f"{name}.png"
    rounded(im, radius).save(out)
    return out


def save_photo_diag(name: str, src: str, size: tuple[int, int]) -> Path:
    """Photo with a sharp geometric left edge — template, not a glow."""
    PREP.mkdir(parents=True, exist_ok=True)
    im = grade(crop_cover(Image.open(PHOTOS / src), size)).convert("RGBA")
    w, h = size
    mask = Image.new("L", size, 0)
    ImageDraw.Draw(mask).polygon([(int(w * 0.10), 0), (w, 0), (w, h), (0, h)], fill=255)
    im.putalpha(mask)
    # Navy geometric sliver along the cut
    overlay = Image.new("RGBA", size, (0, 0, 0, 0))
    od = ImageDraw.Draw(overlay)
    od.polygon(
        [(int(w * 0.10), 0), (int(w * 0.16), 0), (int(w * 0.06), h), (0, h)],
        fill=(11, 31, 58, 255),
    )
    im = Image.alpha_composite(im, overlay)
    out = PREP / f"{name}.png"
    im.save(out)
    return out


def save_photo_navy_wash(name: str, src: str, size: tuple[int, int], radius: int = 0) -> Path:
    im = grade(crop_cover(Image.open(PHOTOS / src), size)).convert("RGBA")
    wash = Image.new("RGBA", size, (11, 31, 58, 88))
    im = Image.alpha_composite(im, wash)
    if radius:
        im = rounded(im.convert("RGB"), radius)
        # re-apply wash after rounding by using alpha from rounded
    out = PREP / f"{name}.png"
    im.save(out)
    return out


def line_icon(kind: str) -> Path:
    PREP.mkdir(parents=True, exist_ok=True)
    size = 256
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((6, 6, 250, 250), 44, fill=(230, 237, 245, 255))
    c = (11, 31, 58, 255)
    s = 8
    if kind == "radar":
        d.ellipse((70, 70, 186, 186), outline=c, width=s)
        d.ellipse((96, 96, 160, 160), outline=c, width=s)
        d.ellipse((120, 120, 136, 136), fill=c)
        d.line((128, 128, 198, 62), fill=c, width=s)
    elif kind == "pen":
        d.line((88, 176, 168, 78), fill=c, width=s)
        d.polygon([(168, 78), (186, 96), (176, 106), (158, 88)], fill=c)
        d.polygon([(80, 198), (88, 176), (102, 186)], fill=c)
    elif kind == "layout":
        d.rounded_rectangle((72, 70, 184, 186), 14, outline=c, width=s)
        d.line((72, 108, 184, 108), fill=c, width=s)
        d.rectangle((86, 124, 128, 168), outline=c, width=s)
        d.line((146, 128, 170, 128), fill=c, width=s)
        d.line((146, 150, 170, 150), fill=c, width=s)
    elif kind == "image":
        d.rounded_rectangle((70, 74, 186, 182), 16, outline=c, width=s)
        d.ellipse((88, 94, 118, 124), outline=c, width=s)
        d.line((78, 168, 118, 128), fill=c, width=s)
        d.line((118, 128, 148, 154), fill=c, width=s)
        d.line((148, 154, 178, 132), fill=c, width=s)
    elif kind == "book":
        d.line((128, 72, 128, 188), fill=c, width=s)
        d.arc((68, 70, 128, 190), 270, 90, fill=c, width=s)
        d.arc((128, 70, 188, 190), 90, 270, fill=c, width=s)
    elif kind == "phone":
        d.rounded_rectangle((96, 58, 160, 198), 22, outline=c, width=s)
        d.line((114, 74, 142, 74), fill=c, width=6)
        d.ellipse((118, 170, 138, 190), outline=c, width=6)
    elif kind == "shield":
        d.polygon([(128, 58), (194, 86), (186, 148), (128, 198), (70, 148), (62, 86)], outline=c, width=s)
        d.line((104, 130, 122, 150), fill=c, width=s)
        d.line((122, 150, 158, 108), fill=c, width=s)
    elif kind == "library":
        d.rectangle((72, 86, 96, 186), outline=c, width=s)
        d.rectangle((110, 70, 146, 186), outline=c, width=s)
        d.rectangle((160, 94, 184, 186), outline=c, width=s)
        d.line((64, 186, 192, 186), fill=c, width=s)
    elif kind == "nodes":
        pts = [(86, 88), (170, 80), (128, 136), (90, 184), (176, 178)]
        for a, b in ((0, 2), (1, 2), (2, 3), (2, 4)):
            d.line((pts[a][0], pts[a][1], pts[b][0], pts[b][1]), fill=c, width=7)
        for x, y in pts:
            d.ellipse((x - 12, y - 12, x + 12, y + 12), outline=c, width=7)
            d.ellipse((x - 5, y - 5, x + 5, y + 5), fill=c)
    elif kind == "layers":
        d.polygon([(128, 64), (196, 96), (128, 128), (60, 96)], outline=c, width=s)
        d.line((60, 128, 128, 160), fill=c, width=s)
        d.line((128, 160, 196, 128), fill=c, width=s)
        d.line((60, 156, 128, 188), fill=c, width=s)
        d.line((128, 188, 196, 156), fill=c, width=s)
    elif kind == "send":
        d.polygon([(68, 80), (196, 128), (68, 176), (92, 128)], outline=c, width=s)
        d.line((92, 128, 196, 128), fill=c, width=s)
    elif kind == "search":
        d.ellipse((74, 70, 166, 162), outline=c, width=s)
        d.line((150, 148, 196, 194), fill=c, width=s)
    else:
        d.ellipse((88, 88, 168, 168), outline=c, width=s)
    path = PREP / f"icon_{kind}.png"
    img.save(path)
    return path


def geo_marks() -> dict[str, Path]:
    PREP.mkdir(parents=True, exist_ok=True)
    paths = {}
    # Light geometric grid for section / cover accents
    grid = Image.new("RGBA", (1200, 800), (0, 0, 0, 0))
    gd = ImageDraw.Draw(grid)
    for x in range(0, 1200, 48):
        gd.line((x, 0, x, 800), fill=(11, 31, 58, 18), width=1)
    for y in range(0, 800, 48):
        gd.line((0, y, 1200, y), fill=(11, 31, 58, 18), width=1)
    p = PREP / "geo_grid.png"
    grid.save(p)
    paths["grid"] = p

    tri = Image.new("RGBA", (700, 700), (0, 0, 0, 0))
    ImageDraw.Draw(tri).polygon([(700, 0), (700, 700), (0, 700)], fill=(11, 31, 58, 255))
    p = PREP / "geo_tri.png"
    tri.save(p)
    paths["tri"] = p

    # Thin frame corners
    fr = Image.new("RGBA", (220, 220), (0, 0, 0, 0))
    fd = ImageDraw.Draw(fr)
    fd.line((8, 8, 140, 8), fill=(11, 31, 58, 255), width=6)
    fd.line((8, 8, 8, 140), fill=(11, 31, 58, 255), width=6)
    p = PREP / "geo_corner.png"
    fr.save(p)
    paths["corner"] = p
    return paths


def prepare() -> dict[str, Path]:
    paths = geo_marks()
    paths["cover_diag"] = save_photo_diag("cover_diag", "cover.jpg", (1180, 1500))
    paths["cover_rect"] = save_photo("cover_rect", "cover.jpg", (980, 1240), 8)
    paths["writing"] = save_photo("writing", "writing.jpg", (1100, 1480), 8)
    paths["team"] = save_photo("team", "problem.jpg", (1400, 900), 8)
    paths["studio"] = save_photo("studio", "studio.jpg", (1100, 1480), 8)
    paths["city"] = save_photo("city", "city.jpg", (1200, 1200), 8)
    paths["desk"] = save_photo("desk", "desk.jpg", (1600, 720), 8)
    paths["books"] = save_photo("books", "books.jpg", (1100, 1480), 8)
    paths["archive"] = save_photo("archive", "archive.jpg", (1600, 620), 8)
    paths["office"] = save_photo("office", "office.jpg", (1600, 720), 8)
    paths["phone"] = save_photo("phone", "phone.jpg", (1100, 1480), 8)
    paths["phone_wide"] = save_photo("phone_wide", "phone.jpg", (1400, 520), 8)
    for kind in (
        "radar",
        "pen",
        "layout",
        "image",
        "book",
        "phone",
        "shield",
        "library",
        "nodes",
        "layers",
        "send",
        "search",
    ):
        paths[f"icon_{kind}"] = line_icon(kind)
    return paths


# ---------------------------------------------------------------------------
# Slides
# ---------------------------------------------------------------------------

def slide_cover(prs, a):
    s = blank(prs)
    rect(s, 0, 0, 13.333, 7.5, WHITE)
    rect(s, 0, 0, 13.333, 0.08, NAVY)
    pic(s, a["cover_diag"], 6.55, 0, 6.85, 7.5)
    rect(s, 0, 7.22, 13.333, 0.28, NAVY)

    add_text(s, MX, 0.42, 5.8, 0.28, "PRODUCT BRIEFING  ·  V2.4.8", 11, BLUE, True)
    add_mixed(
        s,
        MX,
        1.55,
        6.1,
        1.05,
        [
            {"text": "AIWrite", "size": 44, "color": NAVY, "bold": True},
            {"text": "X", "size": 44, "color": BLUE, "bold": True},
        ],
    )
    rect(s, MX, 2.68, 0.70, 0.055, NAVY)
    add_text(s, MX, 2.92, 5.9, 0.85, "Nền tảng sáng tạo\nnội dung thông minh", 22, NAVY, True)
    add_text(
        s,
        MX,
        3.95,
        5.7,
        1.05,
        "Chọn đề tài nóng, viết, dàn trang, minh họa và đăng — một dây chuyền tự động, không phải một hộp chat.",
        14,
        BODY,
    )
    # Three academic meta chips
    chips = [("15", "slide"), ("6", "nền tảng"), ("V2.4.8", "phiên bản")]
    for i, (n, l) in enumerate(chips):
        x = MX + i * 1.85
        rrect(s, x, 5.25, 1.72, 1.05, ICE, 0.10)
        add_text(s, x, 5.36, 1.72, 0.42, n, 16, NAVY, True, PP_ALIGN.CENTER)
        add_text(s, x, 5.80, 1.72, 0.32, l.upper(), 10, MUTED, True, PP_ALIGN.CENTER)
    add_text(s, MX, 7.26, 6.0, 0.20, "Dành cho nhà sáng tạo và đội vận hành", 10, WHITE, False)
    add_text(s, 8.4, 7.26, 4.4, 0.20, "aiwritex.voidai.cc", 10, WHITE, False, PP_ALIGN.RIGHT)
    fade(s)


def slide_agenda(prs, a):
    s = blank(prs)
    canvas(s)
    rect(s, 0, 0, 4.15, 7.5, NAVY)
    rect(s, 0, 0, 4.15, 0.08, BLUE)
    add_text(s, 0.45, 0.55, 3.3, 0.28, "HÀNH TRÌNH", 11, HAIR, True)
    add_text(s, 0.45, 1.00, 3.3, 1.50, "Năm chương,\nmột hệ thống.", 26, WHITE, True)
    add_text(
        s,
        0.45,
        2.75,
        3.25,
        1.40,
        "Từ áp lực vận hành đến dây chuyền hoàn chỉnh: đề tài, chất lượng, thị giác, phân phối.",
        13,
        HAIR,
    )
    add_text(s, 0.45, 6.95, 3.25, 0.28, "AIWriteX  ·  02 / 15", 10, HAIR, False)

    items = [
        ("01", "Bối cảnh", "Vì sao tốc độ nội dung chậm hơn thuật toán."),
        ("02", "Giải pháp", "Một xưởng nội dung, không phải chatbot."),
        ("03", "Năng lực", "Radar, nền tảng, chuyên môn, thị giác."),
        ("04", "Công nghệ", "Đa tác nhân CrewAI, tìm kiếm thời gian thực."),
        ("05", "Bắt đầu", "Bản phần mềm một chạm hoặc mã nguồn."),
    ]
    for i, (num, t, d) in enumerate(items):
        y = 0.42 + i * 1.22
        add_text(s, 4.55, y + 0.18, 0.70, 0.40, num, 16, BLUE, True)
        add_text(s, 5.40, y + 0.14, 7.2, 0.40, t, 20, NAVY, True)
        add_text(s, 5.40, y + 0.56, 7.2, 0.36, d, 13, BODY, False)
        if i < 4:
            rect(s, 5.40, y + 1.08, 7.15, 0.012, RULE)
    fade(s)


def slide_problem(prs, a):
    s = blank(prs)
    canvas(s)
    kicker(s, "Bối cảnh")
    title(s, "Người sáng tạo đang chạy sau thuật toán", w=7.4, size=24)
    add_text(
        s,
        MX,
        1.28,
        7.3,
        0.55,
        "Ý tưởng tốt không đủ. Thiếu tốc độ, thiếu bản sắc, thiếu một hệ thống phân phối thống nhất.",
        14,
        BODY,
    )
    pic(s, a["writing"], 8.55, 0.42, 4.15, 6.45)
    cards = [
        ("01", "Trễ nhịp nóng", "Đề tài lên sóng rồi mới viết. Bài ra cửa khi đỉnh đã qua — đọc ít, lan tỏa yếu."),
        ("02", "Giống nhau đến nhàm", "Văn AI đều, vô cảm, dễ bị đánh dấu là máy viết. Người đọc bỏ cuộc từ đoạn mở."),
        ("03", "Vận hành rời rạc", "WeChat, Xiaohongshu, Toutiao — mỗi nơi một quy trình, một định dạng."),
    ]
    for i, (n, t, b) in enumerate(cards):
        y = 1.98 + i * 1.58
        rrect(s, MX, y, 7.55, 1.45, WHITE, 0.07)
        rect(s, MX, y, 7.55, 0.07, NAVY)
        add_text(s, 0.88, y + 0.22, 1.0, 0.32, n, 13, BLUE, True)
        add_text(s, 1.85, y + 0.20, 6.05, 0.36, t, 16, NAVY, True)
        add_text(s, 1.85, y + 0.62, 6.05, 0.66, b, 13, BODY, False)
    footer(s, 3, "Bối cảnh")
    fade(s)


def slide_solution(prs, a):
    s = blank(prs)
    canvas(s)
    kicker(s, "Giải pháp")
    title(s, "Một xưởng nội dung, không phải một hộp chat", w=8.2, size=24)
    add_text(
        s,
        MX,
        1.28,
        7.6,
        0.70,
        "AIWriteX ghép radar xu hướng, tìm kiếm thời gian thực, đa tác nhân, dàn trang và đăng bài thành một dây chuyền.",
        14,
        BODY,
    )
    pic(s, a["studio"], 9.05, 0.42, 3.65, 6.45)
    pillars = [
        ("icon_radar", "Đề tài", "Radar nóng toàn mạng. Cảnh báo ngựa ô trước 2–6 giờ."),
        ("icon_pen", "Chất lượng", "Đa tác nhân, khử vị AI, chuyên môn theo ngành."),
        ("icon_layout", "Thị giác", "23 kiểu dàn trang, 32 mẫu ảnh, sinh ảnh trong luồng."),
        ("icon_send", "Phân phối", "WeChat, Xiaohongshu, Baijiahao, Toutiao, tiểu thuyết, Weibo."),
    ]
    for i, (ic, t, b) in enumerate(pillars):
        x = MX + (i % 2) * 4.05
        y = 2.15 + (i // 2) * 2.20
        rrect(s, x, y, 3.88, 2.05, WHITE, 0.07)
        pic(s, a[ic], x + 0.22, y + 0.22, 0.52, 0.52)
        add_text(s, x + 0.86, y + 0.30, 2.80, 0.38, t, 16, NAVY, True)
        add_text(s, x + 0.22, y + 0.92, 3.44, 0.92, b, 13, BODY, False)
    footer(s, 4, "Giải pháp")
    fade(s)


def slide_section(prs, a):
    s = blank(prs)
    rect(s, 0, 0, 13.333, 7.5, MIST)
    rect(s, 0, 0, 6.55, 7.5, NAVY)
    rect(s, 0, 0, 13.333, 0.08, BLUE)
    add_text(s, 0.55, 1.55, 5.4, 0.28, "CHƯƠNG  03", 12, HAIR, True)
    rect(s, 0.55, 1.98, 0.70, 0.05, WHITE)
    add_text(s, 0.55, 2.25, 5.5, 1.35, "Năng lực\ncốt lõi", 36, WHITE, True)
    add_text(
        s,
        0.55,
        3.85,
        5.4,
        1.15,
        "Từ tín hiệu nóng đến bài đăng hoàn chỉnh — sáu năng lực trên cùng một dây chuyền.",
        15,
        HAIR,
    )
    add_text(s, 0.55, 6.95, 5.4, 0.26, "AIWriteX  ·  05 / 15", 10, HAIR, False)
    pic(s, a["city"], 6.90, 0.42, 5.80, 3.55)
    caps = [
        "01  Radar nóng",
        "02  Sáu nền tảng",
        "03  Chuyên môn",
        "04  Xưởng thị giác",
        "05  Tiểu thuyết",
        "06  Tư liệu riêng",
    ]
    for i, label in enumerate(caps):
        x = 6.90 + (i % 2) * 2.95
        y = 4.15 + (i // 2) * 0.88
        rrect(s, x, y, 2.80, 0.75, WHITE, 0.12)
        add_text(s, x + 0.12, y, 2.56, 0.75, label, 13, NAVY, True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
    fade(s)


def slide_workflow(prs, a):
    s = blank(prs)
    canvas(s)
    kicker(s, "Dây chuyền")
    title(s, "Sáu nhịp. Một lần chạy.", size=26)
    add_text(
        s,
        MX,
        1.22,
        12.0,
        0.40,
        "Nhà nghiên cứu, nhà văn, biên tập và nhà thiết kế làm việc nối tiếp — bạn chỉ bấm bắt đầu.",
        14,
        BODY,
    )
    steps = [
        ("01", "icon_radar", "Chọn đề tài", "Radar nóng và biển xanh từ thư viện riêng."),
        ("02", "icon_search", "Tìm & tham chiếu", "AIForge tìm kiếm thời gian thực, lấy bài đối thủ."),
        ("03", "icon_pen", "Viết đa tác nhân", "CrewAI chia vai: nghiên cứu, viết, duyệt."),
        ("04", "icon_layout", "Dàn trang", "23 kiểu Markdown, HTML theo nền tảng."),
        ("05", "icon_image", "Minh họa", "Sinh ảnh trong luồng, 32 mẫu chuyên nghiệp."),
        ("06", "icon_send", "Đăng / hẹn giờ", "Nháp, đăng, nhiều tài khoản, ảnh dài."),
    ]
    for i, (n, ic, t, b) in enumerate(steps):
        x = 0.50 + i * 2.12
        rrect(s, x, 1.82, 2.02, 3.55, WHITE, 0.07)
        add_text(s, x + 0.12, 1.96, 1.78, 0.30, n, 12, BLUE, True)
        pic(s, a[ic], x + 0.68, 2.38, 0.62, 0.62)
        add_text(s, x + 0.10, 3.18, 1.82, 0.70, t, 13, NAVY, True, PP_ALIGN.CENTER)
        add_text(s, x + 0.10, 3.92, 1.82, 1.20, b, 11, BODY, False, PP_ALIGN.CENTER)
        if i < 5:
            rect(s, x + 2.02, 3.50, 0.10, 0.018, HAIR)
    rrect(s, MX, 5.55, 12.09, 1.20, WHITE, 0.07)
    rect(s, MX, 5.55, 12.09, 0.07, NAVY)
    add_text(
        s,
        0.92,
        5.72,
        11.5,
        0.88,
        "Hai chế độ cùng một lõi: phần mềm cho người không muốn đụng mã — và chế độ phát triển khi bạn cần tùy biến sâu config.yaml, mẫu và mô hình.",
        14,
        BODY,
        False,
        PP_ALIGN.LEFT,
        MSO_ANCHOR.MIDDLE,
    )
    footer(s, 6, "Dây chuyền")
    fade(s)


def slide_radar(prs, a):
    s = blank(prs)
    canvas(s)
    kicker(s, "Radar nóng")
    title(s, "Vào sóng trước đám đông.", w=7.2, size=26)
    add_text(
        s,
        MX,
        1.28,
        7.1,
        0.85,
        "Động cơ dự báo lưu lượng riêng: thuật toán vật lý cộng phán đoán mô hình. Gom Weibo, Douyin, Xiaohongshu và bảng nóng.",
        14,
        BODY,
    )
    pic(s, a["city"], 8.55, 0.42, 4.15, 6.45)
    points = [
        ("Trước 2–6 giờ", "Khóa chủ đề tiềm năng trước khi đỉnh xuất hiện trên bảng nóng."),
        ("Đào ngựa ô", "Nhiệt gần 0 nhưng dự báo tăng mạnh trong 12 giờ — cảnh báo sớm."),
        ("Dàn ý điểm nổ", "Phân tích chủ đề thành khung viết và hướng dẫn hoàn chỉnh."),
        ("Một chạm vào luồng", "Đưa đề tài thẳng vào sinh bài, dàn trang và đăng."),
    ]
    for i, (t, b) in enumerate(points):
        y = 2.20 + i * 1.12
        rrect(s, MX, y, 7.55, 1.02, WHITE, 0.10)
        rect(s, MX, y, 7.55, 0.06, NAVY)
        add_text(s, 0.86, y + 0.14, 7.10, 0.30, t, 14, NAVY, True)
        add_text(s, 0.86, y + 0.48, 7.10, 0.44, b, 12, BODY, False)
    footer(s, 7, "Radar nóng")
    fade(s)


def slide_platforms(prs, a):
    s = blank(prs)
    canvas(s)
    kicker(s, "Ma trận nền tảng")
    title(s, "Một xưởng. Sáu điểm chạm.", size=26)
    add_text(
        s,
        MX,
        1.22,
        12.0,
        0.40,
        "Không còn kẹt ở một WeChat. Cùng một bài gốc, tách bản theo thói quen đọc của từng kênh.",
        14,
        BODY,
    )
    plats = [
        ("icon_layout", "WeChat", "Ảnh-chữ, dán ảnh, nháp, đăng, ảnh dài, HTML theo mẫu, TXT và Markdown."),
        ("icon_image", "Xiaohongshu", "Ảnh-chữ, nháp, đăng tự động, chế độ ảnh dài cho feed."),
        ("icon_send", "Baijiahao", "Ảnh-chữ, dán ảnh, nháp, đăng, ảnh dài, HTML / MD / TXT."),
        ("icon_layers", "Toutiao", "Ảnh-chữ, dán ảnh, nháp, đăng, ảnh dài, HTML theo mẫu."),
        ("icon_book", "Tomato Novel", "Đăng tiểu thuyết, tạo quyển, nháp, tự động xuất bản, TXT."),
        ("icon_pen", "Weibo", "Ảnh-chữ, đăng tự động, TXT và Markdown."),
    ]
    for i, (ic, name, body) in enumerate(plats):
        x = MX + (i % 3) * 4.10
        y = 1.82 + (i // 3) * 2.40
        rrect(s, x, y, 3.92, 2.22, WHITE, 0.07)
        rect(s, x, y, 3.92, 0.07, NAVY)
        pic(s, a[ic], x + 0.22, y + 0.28, 0.40, 0.40)
        add_text(s, x + 0.74, y + 0.32, 2.95, 0.36, name, 15, NAVY, True)
        add_text(s, x + 0.24, y + 0.86, 3.44, 1.15, body, 13, BODY, False)
    footer(s, 8, "Nền tảng")
    fade(s)


def slide_tracks(prs, a):
    s = blank(prs)
    canvas(s)
    kicker(s, "Chuyên gia theo ngành")
    title(s, "Viết như chủ bút chuyên ngành.", w=12.0, size=26)
    add_text(
        s,
        MX,
        1.22,
        12.0,
        0.70,
        "Không phải một nhãn dán. Mỗi tuyến nhúng chân dung độc giả, ranh giới nội dung, nhịp cấu trúc, giọng văn, ngưỡng chất lượng và yêu cầu tuân thủ vào cùng một luồng sinh bài.",
        14,
        BODY,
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
        x = MX + (i % 5) * 2.45
        y = 2.15 + (i // 5) * 1.85
        rrect(s, x, y, 2.32, 1.68, WHITE, 0.08)
        rect(s, x, y, 2.32, 0.07, NAVY)
        add_text(s, x + 0.10, y + 0.28, 2.12, 0.36, f"{i + 1:02d}", 14, BLUE, True, PP_ALIGN.CENTER)
        add_text(s, x + 0.12, y + 0.72, 2.08, 0.72, name, 13, NAVY, True, PP_ALIGN.CENTER)
    add_text(
        s,
        MX,
        6.00,
        12.09,
        0.70,
        "Một tuyến có nhiều phiên bản mẫu — tách độc giả, độ sâu và chiến lược diễn đạt. Phù hợp khi vận hành lâu dài cùng một chuyên mục.",
        13,
        BODY,
    )
    footer(s, 9, "Chuyên môn")
    fade(s)


def slide_visual(prs, a):
    s = blank(prs)
    canvas(s)
    kicker(s, "Xưởng thị giác")
    title(s, "Không chỉ có ảnh. Có hệ thống nhìn.", size=24)
    pic(s, a["desk"], MX, 1.28, 12.09, 1.72)
    stats = [
        ("23", "kiểu dàn trang Markdown", "Chín nhóm chủ đề, chỉnh cho WeChat và feed."),
        ("32", "mẫu ảnh chuyên nghiệp", "Chín nhóm. Ảnh và chữ đi cùng một nhịp."),
        ("09", "nhóm chủ đề thị giác", "Ảnh trong luồng tự vào kho. Import hoặc sinh mới."),
    ]
    for i, (n, t, b) in enumerate(stats):
        x = MX + i * 4.10
        rrect(s, x, 3.18, 3.92, 1.55, WHITE, 0.07)
        add_text(s, x + 0.22, 3.30, 1.20, 0.55, n, 26, NAVY, True)
        add_text(s, x + 1.40, 3.36, 2.30, 0.50, t, 13, NAVY, True)
        add_text(s, x + 1.40, 3.88, 2.30, 0.70, b, 12, BODY, False)
    items = [
        ("icon_layout", "Mẫu Markdown", "Chín nhóm sẵn. Chọn theo loại đề tài."),
        ("icon_image", "Mẫu ảnh", "Bìa và minh họa theo nhịp tạp chí."),
        ("icon_layers", "Prompt Center", "Kho câu lệnh. Học cách điều khiển."),
        ("icon_pen", "Phòng thí nghiệm", "Sửa tham số, giữ bản đạt, vào thư viện."),
    ]
    for i, (ic, t, b) in enumerate(items):
        x = MX + i * 3.08
        pic(s, a[ic], x, 4.92, 0.42, 0.42)
        add_text(s, x + 0.52, 4.96, 2.40, 0.34, t, 13, NAVY, True)
        add_text(s, x, 5.48, 2.90, 0.95, b, 12, BODY, False)
    footer(s, 10, "Thị giác")
    fade(s)


def slide_novel(prs, a):
    s = blank(prs)
    canvas(s)
    kicker(s, "Tiểu thuyết nối tiếp")
    title(s, "Máy viết dài hơi, không quên nhân vật.", w=7.6, size=24)
    add_text(
        s,
        MX,
        1.28,
        7.4,
        0.85,
        "Từ tia ý tưởng đến chương nối chương. Hệ thống nhớ ba tầng — ngắn, trung, toàn cục — để nhân vật không sụp, cốt truyện không tự mâu thuẫn.",
        14,
        BODY,
    )
    pic(s, a["books"], 8.70, 0.42, 4.00, 6.45)
    rrect(s, MX, 2.25, 7.70, 0.62, ICE, 0.16)
    add_text(
        s,
        0.78,
        2.32,
        7.35,
        0.48,
        "Tạo truyện  →  Đại cương  →  Quyển  →  Nhân vật  →  Chương  →  Phục bút",
        12,
        NAVY,
        True,
        PP_ALIGN.CENTER,
        MSO_ANCHOR.MIDDLE,
    )
    feats = [
        ("DNA nhân vật", "Không chỉ tên. Khối tính cách nhiều chiều, một chạm mở rộng thư viện người."),
        ("Khởi tạo nhanh", "Thế giới, nhân vật chính, đại cương và cấu trúc quyển dựng trong một bước."),
        ("Giọng người", "Khử vị AI trên chương dài. Chủ đề đọc sẵn, đăng thẳng WeChat."),
    ]
    for i, (t, b) in enumerate(feats):
        y = 3.08 + i * 1.18
        rrect(s, MX, y, 7.70, 1.08, WHITE, 0.08)
        add_text(s, 0.88, y + 0.14, 7.20, 0.32, t, 14, NAVY, True)
        add_text(s, 0.88, y + 0.50, 7.20, 0.46, b, 13, BODY, False)
    footer(s, 11, "Tiểu thuyết")
    fade(s)


def slide_mobile(prs, a):
    s = blank(prs)
    canvas(s)
    kicker(s, "Vận hành từ xa  ·  giọng người")
    title(s, "Rời bàn phím. Giữ bản sắc.", size=26)
    rrect(s, MX, 1.40, 6.05, 5.28, WHITE, 0.06)
    pic(s, a["phone_wide"], 0.78, 1.55, 5.72, 1.28)
    pic(s, a["icon_phone"], 0.88, 3.00, 0.46, 0.46)
    add_text(s, 1.48, 3.06, 4.9, 0.38, "Tác nhân điện thoại", 16, NAVY, True)
    add_text(
        s,
        0.88,
        3.52,
        5.50,
        0.85,
        "Điều khiển từ QQ, DingTalk, Feishu, Discord hoặc Telegram. Lệnh cố định khi cần nhanh — hội thoại khi cần linh hoạt.",
        13,
        BODY,
    )
    bots = ["QQ", "DingTalk", "Feishu", "Discord", "Telegram"]
    for i, name in enumerate(bots):
        x = 0.88 + (i % 3) * 1.85
        y = 4.48 + (i // 3) * 0.70
        if i >= 3:
            x = 0.88 + 0.92 + (i - 3) * 1.85
        rrect(s, x, y, 1.72, 0.58, ICE, 0.28)
        add_text(s, x, y, 1.72, 0.58, name, 12, NAVY, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    add_text(s, 0.88, 6.00, 5.50, 0.40, "Cấu hình một lần. Làm việc từ túi áo.", 13, BLUE, True)

    rrect(s, 6.92, 1.40, 5.78, 5.28, NAVY, 0.06)
    pic(s, a["icon_shield"], 7.18, 1.62, 0.50, 0.50)
    add_text(s, 7.82, 1.70, 4.6, 0.40, "Khử vị AI", 18, WHITE, True)
    add_text(
        s,
        7.18,
        2.28,
        5.28,
        0.85,
        "Không phải thay từ đồng nghĩa. Hệ thống phá chuỗi xác suất của văn máy — từ gốc, không từ bề mặt.",
        13,
        HAIR,
    )
    deai = [
        ("Bắt chước DNA từ ngữ", "Lấy vân chữ bài tham chiếu, nhúng vào bản sinh."),
        ("Phá cấu trúc máy", "Làm phẳng list, xen ngắn dài, bớt liên từ máy."),
        ("Nhiễu cảm xúc", "Thêm góc nhìn chủ quan, câu hỏi tu từ, nhiệt độ người."),
    ]
    for i, (t, b) in enumerate(deai):
        y = 3.28 + i * 0.95
        add_text(s, 7.18, y, 5.28, 0.32, t, 14, WHITE, True)
        add_text(s, 7.18, y + 0.34, 5.28, 0.46, b, 12, HAIR, False)
    footer(s, 12, "Di động & giọng người")
    fade(s)


def slide_library(prs, a):
    s = blank(prs)
    canvas(s)
    kicker(s, "Thư viện tư liệu")
    title(s, "Kho tư liệu riêng nằm trên máy bạn.", size=24)
    pic(s, a["archive"], MX, 1.28, 12.09, 1.55)
    blocks = [
        ("icon_library", "Kho WeChat riêng", "Một chạm lấy toàn bộ bài một kênh. Ảnh và chữ lưu local, xuất Markdown hoặc HTML."),
        ("icon_radar", "Đào đề tài biển xanh", "Thuật toán nhiều chiều đọc kho local, gợi ý đề tài còn khoảng trống."),
        ("icon_nodes", "Ba góc vào + điểm", "Mỗi đề tài có ba cách mở bài và điểm tư liệu tham chiếu."),
        ("icon_pen", "Hòa trộn nhiều bài", "Chọn vài bài nóng. Hệ thống loại trùng, chắt ý, dựng lại thành bản gốc sắc."),
    ]
    for i, (ic, t, b) in enumerate(blocks):
        x = MX + (i % 2) * 6.20
        y = 3.05 + (i // 2) * 1.85
        rrect(s, x, y, 5.98, 1.72, WHITE, 0.07)
        pic(s, a[ic], x + 0.22, y + 0.28, 0.50, 0.50)
        add_text(s, x + 0.88, y + 0.28, 4.85, 0.40, t, 16, NAVY, True)
        add_text(s, x + 0.88, y + 0.74, 4.85, 0.80, b, 13, BODY, False)
    footer(s, 13, "Tư liệu")
    fade(s)


def slide_tech(prs, a):
    s = blank(prs)
    canvas(s)
    kicker(s, "Công nghệ")
    title(s, "Bốn lớp đứng sau một nút bấm.", size=26)
    layers = [
        ("01", "icon_nodes", "CrewAI", "Nhà nghiên cứu → nhà văn → biên tập → nhà thiết kế. Vai rõ, bàn giao rõ."),
        ("02", "icon_search", "AIForge", "Tìm kiếm đa chiến lược, lấy tin mới, tham chiếu bài đang chạy."),
        ("03", "icon_layers", "Máy biến đổi", "Đổi thể loại, xuyên không, nhập vai. Một tư liệu, nhiều bản."),
        ("04", "icon_pen", "Hai cửa vào", "Phần mềm một chạm cho đội vận hành. Mã nguồn cho đội kỹ thuật."),
    ]
    for i, (n, ic, t, b) in enumerate(layers):
        x = MX + i * 3.10
        rrect(s, x, 1.45, 2.95, 3.85, WHITE, 0.06)
        add_text(s, x + 0.20, 1.62, 2.55, 0.32, n, 13, BLUE, True)
        pic(s, a[ic], x + 0.20, 2.08, 0.56, 0.56)
        add_text(s, x + 0.20, 2.82, 2.55, 0.70, t, 16, NAVY, True)
        add_text(s, x + 0.20, 3.55, 2.55, 1.50, b, 13, BODY, False)
    add_text(
        s,
        MX,
        5.50,
        12.09,
        1.20,
        "Mô hình linh hoạt: OpenRouter và nhiều nhà cung cấp. Ảnh bìa qua Ali hoặc nguồn ngẫu nhiên khi cần tiết kiệm. Cấu hình nằm ở config.yaml và aiforge.toml — hoặc chỉnh trực tiếp trên giao diện.",
        14,
        BODY,
    )
    footer(s, 14, "Công nghệ")
    fade(s)


def slide_cta(prs, a):
    s = blank(prs)
    canvas(s)
    kicker(s, "Bắt đầu")
    title(s, "Ba bước. Bài đầu tiên trong ngày.", size=26)
    pic(s, a["office"], MX, 1.28, 12.09, 1.48)
    steps = [
        ("01", "Mở cửa", "Tải bản chính thức tại aiwritex.voidai.cc — hoặc clone mã nguồn trên GitHub."),
        ("02", "Chìa khóa", "Điền WeChat AppID / AppSecret và API key mô hình. Phần còn lại giữ mặc định cũng chạy."),
        ("03", "Chạy", "Bấm bắt đầu. Chọn đề tài, chờ dây chuyền: viết, dàn trang, minh họa, đưa vào nháp hoặc đăng."),
    ]
    for i, (n, t, b) in enumerate(steps):
        x = MX + i * 4.10
        rrect(s, x, 2.96, 3.92, 2.15, WHITE, 0.07)
        add_text(s, x + 0.24, 3.12, 3.44, 0.30, n, 13, BLUE, True)
        add_text(s, x + 0.24, 3.46, 3.44, 0.38, t, 16, NAVY, True)
        add_text(s, x + 0.24, 3.92, 3.44, 1.00, b, 13, BODY, False)
    rrect(s, MX, 5.32, 5.85, 1.38, NAVY, 0.08)
    add_text(s, 0.86, 5.50, 5.35, 0.38, "Bản thương mại ổn định", 15, WHITE, True)
    add_text(s, 0.86, 5.96, 5.35, 0.38, "aiwritex.voidai.cc", 14, HAIR, False)
    rrect(s, 6.85, 5.32, 5.86, 1.38, WHITE, 0.08)
    rect(s, 6.85, 5.32, 5.86, 0.07, NAVY)
    add_text(s, 7.10, 5.50, 5.40, 0.38, "Mã nguồn mở", 15, NAVY, True)
    add_text(s, 7.10, 5.96, 5.40, 0.38, "github.com/iniwap/AIWriteX", 14, BLUE, False)
    footer(s, 15, "Bắt đầu")
    fade(s)


def build() -> Path:
    PREP.mkdir(parents=True, exist_ok=True)
    assets = prepare()
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    slide_cover(prs, assets)
    slide_agenda(prs, assets)
    slide_problem(prs, assets)
    slide_solution(prs, assets)
    slide_section(prs, assets)
    slide_workflow(prs, assets)
    slide_radar(prs, assets)
    slide_platforms(prs, assets)
    slide_tracks(prs, assets)
    slide_visual(prs, assets)
    slide_novel(prs, assets)
    slide_mobile(prs, assets)
    slide_library(prs, assets)
    slide_tech(prs, assets)
    slide_cta(prs, assets)
    prs.save(str(PPTX_PATH))
    ROOT_COPY.write_bytes(PPTX_PATH.read_bytes())
    return PPTX_PATH


if __name__ == "__main__":
    path = build()
    print(f"Wrote {path}")
    print(f"Copy {ROOT_COPY}")
