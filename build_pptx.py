"""Generate a sleek, teen-friendly PowerPoint deck for De Gecodeerde Data-Keychain."""

import math
import os
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
import qrcode
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

OUT_DIR = Path("/home/fabiancras/.gemini/antigravity/scratch/gecodeerde-data-keychain")
ASSETS_DIR = OUT_DIR / "assets"
ASSETS_DIR.mkdir(parents=True, exist_ok=True)

# Palette
BG = RGBColor(7, 11, 22)
CARD = RGBColor(17, 27, 51)
CARD_DARK = RGBColor(11, 18, 34)
BORDER = RGBColor(51, 65, 85)
TEXT = RGBColor(241, 245, 249)
MUTED = RGBColor(148, 163, 184)
CYAN = RGBColor(0, 229, 255)
LIME = RGBColor(163, 255, 18)
CORAL = RGBColor(255, 107, 53)
CORAL_LIGHT = RGBColor(255, 160, 122)
RED = RGBColor(255, 71, 87)
RED_LIGHT = RGBColor(255, 155, 165)
GREEN = RGBColor(46, 213, 115)
VIOLET = RGBColor(167, 139, 250)

FONT_HEAD = "Montserrat"
FONT_BODY = "Noto Sans"
FONT_MONO = "Noto Sans Mono"


def _pil_font(size: int, mono: bool = False) -> ImageFont.FreeTypeFont:
    candidates = (
        [
            "/usr/share/fonts/google-noto-vf/NotoSansMono[wght].ttf",
            "/usr/share/fonts/liberation-mono/LiberationMono-Bold.ttf",
        ]
        if mono
        else [
            "/usr/share/fonts/julietaula-montserrat-fonts/Montserrat-Bold.otf",
            "/usr/share/fonts/google-noto-vf/NotoSans[wght].ttf",
        ]
    )
    for path in candidates:
        if os.path.exists(path):
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


def make_keychain_comparison_png() -> Path:
    """Create a crisp 2x supersampled PNG comparing Anti-Privacy vs Data-Avatar."""
    w, h = 1040, 620
    img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    f_tag = _pil_font(22)
    f_name = _pil_font(34)
    f_mono = _pil_font(24, mono=True)

    # Top card: Anti-privacy
    d.rounded_rectangle([20, 16, 1020, 270], radius=32, fill=(42, 18, 27, 255), outline=(255, 71, 87, 255), width=5)
    d.text((54, 38), "ANTI-PRIVACY  |  STANDAARD SLEUTELHANGER", fill=(255, 139, 149, 255), font=f_tag)
    d.rounded_rectangle([54, 86, 986, 236], radius=24, fill=(65, 22, 34, 255), outline=(255, 71, 87, 255), width=4)
    d.ellipse([86, 136, 136, 186], fill=(7, 11, 22, 255), outline=(255, 71, 87, 255), width=5)
    d.text((170, 116), "NOAH DE VRIES", fill=(255, 218, 222, 255), font=f_name)
    d.text((170, 166), "14-05-2011  |  06-12345678", fill=(255, 145, 156, 255), font=f_mono)
    # Red slash
    d.line([(68, 230), (972, 92)], fill=(255, 71, 87, 225), width=10)

    # Bottom card: Data-Avatar
    d.rounded_rectangle([20, 316, 1020, 604], radius=32, fill=(13, 35, 58, 255), outline=(0, 229, 255, 255), width=5)
    d.text((54, 338), "GECODEERDE DATA-AVATAR  |  50 x 25 x 4 mm", fill=(0, 229, 255, 255), font=f_tag)
    # 3D bottom extrusion
    d.rounded_rectangle([54, 404, 986, 566], radius=26, fill=(10, 28, 48, 255), outline=(0, 175, 210, 255), width=4)
    # Top face
    d.rounded_rectangle([54, 388, 986, 550], radius=26, fill=(22, 54, 89, 255), outline=(0, 229, 255, 255), width=5)
    # 5mm hole
    d.ellipse([90, 444, 142, 496], fill=(7, 11, 22, 255), outline=(255, 107, 53, 255), width=5)

    # Hexagon (Gamer)
    cx, cy, r = 270, 469, 46
    hex_pts = [(cx + r * math.cos(math.radians(60 * k - 30)), cy + r * math.sin(math.radians(60 * k - 30))) for k in range(6)]
    d.polygon(hex_pts, fill=(163, 255, 18, 255), outline=(225, 255, 160, 255))

    # 4 bars (4 uur)
    for i in range(4):
        bx = 400 + i * 48
        d.rounded_rectangle([bx, 428, bx + 32, 510], radius=6, fill=(0, 229, 255, 255))

    # Lightning / Symbol + Code
    bolt = [(720, 418), (684, 474), (714, 474), (698, 522), (754, 460), (722, 460)]
    d.polygon(bolt, fill=(255, 107, 53, 255))
    d.text((788, 449), "N-7", fill=(241, 245, 249, 255), font=f_name)

    out = ASSETS_DIR / "comparison.png"
    img.save(out)
    return out


def make_shapes_legend_png() -> Path:
    """Create crisp icon sheet for the 4 online roles (Gamer, Creator, Sport, Muziek)."""
    w, h = 1120, 220
    img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    f_title = _pil_font(24)
    f_sub = _pil_font(20, mono=True)

    items = [
        ("GAMER", "Zeshoek", (0, 229, 255, 255), "hex"),
        ("CREATOR / TIKTOK", "Ster", (163, 255, 18, 255), "star"),
        ("SPORT", "Cirkel", (255, 107, 53, 255), "circle"),
        ("MUZIEK", "Driehoek", (167, 139, 250, 255), "tri"),
    ]

    col_w = w // 4
    for idx, (label, shape_name, color, kind) in enumerate(items):
        x0 = idx * col_w + 14
        x1 = (idx + 1) * col_w - 14
        d.rounded_rectangle([x0, 10, x1, h - 10], radius=22, fill=(17, 27, 51, 255), outline=color, width=3)
        cx = (x0 + x1) // 2
        cy = 78
        if kind == "hex":
            pts = [(cx + 38 * math.cos(math.radians(60 * k - 30)), cy + 38 * math.sin(math.radians(60 * k - 30))) for k in range(6)]
            d.polygon(pts, fill=color)
        elif kind == "star":
            pts = []
            for k in range(10):
                rad = 40 if k % 2 == 0 else 17
                ang = math.radians(k * 36 - 90)
                pts.append((cx + rad * math.cos(ang), cy + rad * math.sin(ang)))
            d.polygon(pts, fill=color)
        elif kind == "circle":
            d.ellipse([cx - 36, cy - 36, cx + 36, cy + 36], fill=color)
        else:
            pts = [(cx, cy - 36), (cx + 40, cy + 34), (cx - 40, cy + 34)]
            d.polygon(pts, fill=color)

        d.text((cx, 138), label, fill=(241, 245, 249, 255), font=f_title, anchor="mm")
        d.text((cx, 174), f"= {shape_name}", fill=color, font=f_sub, anchor="mm")

    out = ASSETS_DIR / "roles.png"
    img.save(out)
    return out


def make_example_keychain_png() -> Path:
    """Create annotated 3D example keychain PNG for Slide 8."""
    w, h = 920, 440
    img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    f_lbl = _pil_font(22)
    f_mono = _pil_font(20, mono=True)

    # Extrusion + top plate
    d.rounded_rectangle([60, 145, 860, 355], radius=44, fill=(10, 30, 52, 255), outline=(0, 180, 215, 255), width=4)
    d.rounded_rectangle([60, 120, 860, 330], radius=44, fill=(22, 54, 89, 255), outline=(0, 229, 255, 255), width=5)

    # Hole
    d.ellipse([110, 195, 170, 255], fill=(7, 11, 22, 255), outline=(255, 107, 53, 255), width=5)
    d.text((140, 72), "Gat 5 mm", fill=(255, 160, 122, 255), font=f_mono, anchor="mm")
    d.line([(140, 92), (140, 190)], fill=(255, 107, 53, 200), width=3)

    # Hexagon
    cx, cy, r = 300, 225, 58
    pts = [(cx + r * math.cos(math.radians(60 * k - 30)), cy + r * math.sin(math.radians(60 * k - 30))) for k in range(6)]
    d.polygon(pts, fill=(163, 255, 18, 255))
    d.text((300, 72), "2. Rol: Gamer", fill=(163, 255, 18, 255), font=f_lbl, anchor="mm")

    # 4 blocks
    for i in range(4):
        bx = 425 + i * 44
        d.rounded_rectangle([bx, 174, bx + 30, 276], radius=6, fill=(0, 229, 255, 255))
    d.text((505, 72), "1. Getal: 4 uur", fill=(0, 229, 255, 255), font=f_lbl, anchor="mm")

    # Bolt + code
    bolt = [(706, 166), (668, 232), (702, 232), (686, 286), (746, 214), (710, 214)]
    d.polygon(bolt, fill=(255, 107, 53, 255))
    d.text((775, 225), "S-7", fill=(241, 245, 249, 255), font=_pil_font(34), anchor="lm")
    d.text((735, 72), "3. Code: S-7", fill=(255, 160, 122, 255), font=f_lbl, anchor="mm")

    # Dimension bottom
    d.line([(60, 392), (860, 392)], fill=(148, 163, 184, 255), width=3)
    d.text((460, 418), "50 mm breed  ×  25 mm hoog  ×  4 mm dik", fill=(148, 163, 184, 255), font=f_mono, anchor="mm")

    out = ASSETS_DIR / "example_keychain.png"
    img.save(out)
    return out


def make_tinkercad_steps_png() -> list[Path]:
    """Create 3 crisp Tinkercad step diagrams."""
    paths = []
    f_mono = _pil_font(24, mono=True)

    # Step 1: Box 50x25x4
    im1 = Image.new("RGBA", (540, 220), (0, 0, 0, 0))
    d1 = ImageDraw.Draw(im1)
    d1.rounded_rectangle([55, 58, 485, 174], radius=18, fill=(180, 62, 25, 255))
    d1.rounded_rectangle([55, 42, 485, 158], radius=18, fill=(255, 107, 53, 255), outline=(255, 215, 198, 255), width=4)
    d1.text((270, 100), "50 × 25 × 4 mm", fill=(255, 255, 255, 255), font=_pil_font(30, mono=True), anchor="mm")
    p1 = ASSETS_DIR / "tc_step1.png"
    im1.save(p1)
    paths.append(p1)

    # Step 2: 3 shapes on base
    im2 = Image.new("RGBA", (540, 220), (0, 0, 0, 0))
    d2 = ImageDraw.Draw(im2)
    d2.rounded_rectangle([40, 92, 500, 186], radius=18, fill=(22, 54, 89, 255), outline=(0, 229, 255, 255), width=4)
    # Hex
    cx, cy, r = 135, 92, 40
    pts = [(cx + r * math.cos(math.radians(60 * k - 30)), cy + r * math.sin(math.radians(60 * k - 30))) for k in range(6)]
    d2.polygon(pts, fill=(163, 255, 18, 255))
    # Varying height bars
    for idx, bh in enumerate([52, 74, 42, 64]):
        bx = 220 + idx * 32
        d2.rounded_rectangle([bx, 118 - bh, bx + 22, 118], radius=4, fill=(0, 229, 255, 255))
    # Bolt
    d2.polygon([(415, 46), (388, 92), (412, 92), (400, 130), (442, 82), (418, 82)], fill=(255, 107, 53, 255))
    p2 = ASSETS_DIR / "tc_step2.png"
    im2.save(p2)
    paths.append(p2)

    # Step 3: Hole 5mm + Ctrl+G
    im3 = Image.new("RGBA", (540, 220), (0, 0, 0, 0))
    d3 = ImageDraw.Draw(im3)
    d3.rounded_rectangle([55, 58, 485, 174], radius=18, fill=(22, 54, 89, 255), outline=(163, 255, 18, 255), width=4)
    d3.ellipse([96, 86, 156, 146], fill=(7, 11, 22, 255), outline=(148, 163, 184, 255), width=5)
    d3.text((318, 116), "Ø 5 mm + Ctrl+G", fill=(163, 255, 18, 255), font=f_mono, anchor="mm")
    p3 = ASSETS_DIR / "tc_step3.png"
    im3.save(p3)
    paths.append(p3)

    return paths


def make_qr_png(url: str = "https://fabjan4u.github.io/data-keychain/scan.html") -> Path:
    """Create a crisp white-framed QR code PNG for Slide 2."""
    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_L,
        box_size=18,
        border=2,
    )
    qr.add_data(url)
    qr.make(fit=True)
    img = qr.make_image(fill_color="#070b16", back_color="#ffffff").convert("RGBA")
    out = ASSETS_DIR / "qr_start.png"
    img.save(out)
    return out


def set_bg(slide, color=BG):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_header(slide, kicker_text: str, time_text: str, accent=CYAN):
    # Subtle top accent bar
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.06))
    bar.fill.solid()
    bar.fill.fore_color.rgb = accent
    bar.line.fill.background()

    # Kicker pill
    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.65), Inches(0.35), Inches(4.5), Inches(0.42))
    pill.fill.solid()
    pill.fill.fore_color.rgb = RGBColor(15, 32, 56)
    pill.line.color.rgb = accent
    pill.line.width = Pt(1.25)
    tf = pill.text_frame
    tf.word_wrap = False
    tf.margin_left = Inches(0.14)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = kicker_text.upper()
    r.font.name = FONT_MONO
    r.font.size = Pt(11)
    r.font.bold = True
    r.font.color.rgb = accent

    # Time badge right
    tbox = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.7), Inches(0.35), Inches(4.98), Inches(0.42))
    tbox.fill.solid()
    tbox.fill.fore_color.rgb = CARD_DARK
    tbox.line.color.rgb = BORDER
    tbox.line.width = Pt(1)
    tf2 = tbox.text_frame
    tf2.vertical_anchor = MSO_ANCHOR.MIDDLE
    p2 = tf2.paragraphs[0]
    p2.alignment = PP_ALIGN.RIGHT
    r2 = p2.add_run()
    r2.text = time_text
    r2.font.name = FONT_MONO
    r2.font.size = Pt(11)
    r2.font.color.rgb = MUTED


def add_title(slide, text: str, top=Inches(0.95), size=34, color=TEXT, left=Inches(0.65), width=Inches(12.0)):
    tb = slide.shapes.add_textbox(left, top, width, Inches(0.85))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = text
    r.font.name = FONT_HEAD
    r.font.size = Pt(size)
    r.font.bold = True
    r.font.color.rgb = color
    return tb


def add_card(slide, left, top, width, height, fill=CARD, border=BORDER, border_w=1.5):
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    card.adjustments[0] = 0.05
    card.fill.solid()
    card.fill.fore_color.rgb = fill
    card.line.color.rgb = border
    card.line.width = Pt(border_w)
    return card


def add_badge(slide, left, top, width, text, bg_rgb, fg_rgb):
    b = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, Inches(0.36))
    b.adjustments[0] = 0.25
    b.fill.solid()
    b.fill.fore_color.rgb = bg_rgb
    b.line.color.rgb = fg_rgb
    b.line.width = Pt(1)
    tf = b.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text.upper()
    r.font.name = FONT_HEAD
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = fg_rgb
    return b


def add_bullets(slide, left, top, width, height, items, font_size=17, text_color=TEXT, space_after=10):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, (lead, body) in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = 1.25
        if lead:
            r1 = p.add_run()
            r1.text = lead + " "
            r1.font.name = FONT_HEAD
            r1.font.size = Pt(font_size)
            r1.font.bold = True
            r1.font.color.rgb = CYAN
        r2 = p.add_run()
        r2.text = body
        r2.font.name = FONT_BODY
        r2.font.size = Pt(font_size)
        r2.font.color.rgb = text_color
    return tb


def add_callout(slide, text_bold: str, text_rest: str, border=BORDER, bg=CARD_DARK, accent=CYAN):
    box = add_card(slide, Inches(0.65), Inches(6.28), Inches(12.03), Inches(0.75), fill=bg, border=border, border_w=1.25)
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.25)
    tf.margin_right = Inches(0.25)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    r1 = p.add_run()
    r1.text = text_bold + " "
    r1.font.name = FONT_HEAD
    r1.font.size = Pt(15)
    r1.font.bold = True
    r1.font.color.rgb = accent
    r2 = p.add_run()
    r2.text = text_rest
    r2.font.name = FONT_BODY
    r2.font.size = Pt(15)
    r2.font.color.rgb = TEXT


def set_notes(slide, text: str):
    slide.notes_slide.notes_text_frame.text = text


def build_deck():
    cmp_png = make_keychain_comparison_png()
    roles_png = make_shapes_legend_png()
    ex_png = make_example_keychain_png()
    tc_pngs = make_tinkercad_steps_png()
    qr_png = make_qr_png()

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # ── SLIDE 1: TITLE ──────────────────────────────────────────────────────────
    s1 = prs.slides.add_slide(blank)
    set_bg(s1)
    add_header(s1, "Workshop Privacy & 3D-Design", "Totale duur: 38 min  |  Tinkercad -> ONC 3D-Printer", CYAN)

    tb = s1.shapes.add_textbox(Inches(0.65), Inches(1.25), Inches(6.2), Inches(2.5))
    tf = tb.text_frame
    tf.word_wrap = True
    p1 = tf.paragraphs[0]
    r1 = p1.add_run()
    r1.text = "DE GECODEERDE\n"
    r1.font.name = FONT_HEAD
    r1.font.size = Pt(46)
    r1.font.bold = True
    r1.font.color.rgb = TEXT
    r2 = p1.add_run()
    r2.text = "DATA-KEYCHAIN"
    r2.font.name = FONT_HEAD
    r2.font.size = Pt(48)
    r2.font.bold = True
    r2.font.color.rgb = CYAN

    sub = s1.shapes.add_textbox(Inches(0.65), Inches(3.25), Inches(5.9), Inches(1.3))
    stf = sub.text_frame
    stf.word_wrap = True
    sp = stf.paragraphs[0]
    sp.line_spacing = 1.35
    sr = sp.add_run()
    sr.text = "Ontwerp jouw fysieke Data-Avatar: 3 persoonlijke datapunten verpakt in vormen en hoogtes die alleen jij kunt ontsleutelen."
    sr.font.name = FONT_BODY
    sr.font.size = Pt(19)
    sr.font.color.rgb = RGBColor(203, 213, 225)

    add_badge(s1, Inches(0.65), Inches(4.85), Inches(2.7), "00-10m  Privacy & Cookies", RGBColor(12, 42, 62), CYAN)
    add_badge(s1, Inches(3.50), Inches(4.85), Inches(2.8), "10-18m  Coderen (Papier)", RGBColor(24, 48, 22), LIME)
    add_badge(s1, Inches(0.65), Inches(5.35), Inches(3.2), "18-38m  Bouwen in Tinkercad (.STL)", RGBColor(54, 28, 18), CORAL_LIGHT)

    s1.shapes.add_picture(str(cmp_png), Inches(6.85), Inches(1.25), width=Inches(5.85))
    add_callout(s1, "Doel vandaag:", "Geen rondlopend datalek met je naam, maar een slimme 3D-code voor de 3D-printer op het ONC.", BORDER, CARD_DARK, LIME)
    set_notes(s1, "Welkom bij de workshop! Laat dit scherm aanstaan bij binnenkomst. Leg uit dat we een gecodeerde sleutelhanger maken en op het ONC gaan 3D-printen.")

    # ── SLIDE 2 (NIEUW): QR-CODE LES OPENER ────────────────────────────────────
    s_qr = prs.slides.add_slide(blank)
    set_bg(s_qr)
    add_header(s_qr, "Les-opener: Check-in", "00:00 - 02:00  |  Pak je telefoon erbij!", CYAN)
    add_title(s_qr, "Scan de QR-code om de les te starten!")

    # Left: white frame with QR
    add_card(s_qr, Inches(0.65), Inches(1.85), Inches(4.5), Inches(4.15), CARD, CYAN, 1.8)
    white_pad = add_card(s_qr, Inches(1.18), Inches(2.12), Inches(3.44), Inches(3.44), RGBColor(255, 255, 255), CYAN, 1.0)
    s_qr.shapes.add_picture(str(qr_png), Inches(1.32), Inches(2.26), width=Inches(3.16))

    # Right: Instructions
    add_card(s_qr, Inches(5.45), Inches(1.85), Inches(7.23), Inches(4.15), CARD, BORDER, 1.5)
    add_badge(s_qr, Inches(5.78), Inches(2.15), Inches(2.5), "Opdracht 0: Nu doen", RGBColor(12, 42, 62), CYAN)
    add_title(s_qr, "Open je camera & scan", top=Inches(2.68), size=26, color=TEXT, left=Inches(5.78), width=Inches(6.6))
    add_bullets(s_qr, Inches(5.78), Inches(3.32), Inches(6.6), Inches(2.4), [
        ("Stap 1:", "Richt je telefooncamera op de QR-code links."),
        ("Stap 2:", "Open de link en tik op 'Start de les'."),
        ("Stap 3:", "Kijk weer naar het bord zodra je binnen bent!"),
    ], font_size=18, space_after=14)

    add_callout(s_qr, "Check-in:", "Scan de QR-code en tik op 'Start de les' — zodra iedereen binnen is gaan we van start!", BORDER, CARD_DARK, CYAN)
    set_notes(s_qr, "DOCENT-TIP (niet zichtbaar voor leerlingen): Zeg nog NIETS over privacy! Laat iedereen scannen — op de volgende slide klapt de val dicht. De QR linkt naar https://fabjan4u.github.io/data-keychain/scan.html (gebruik eventueel https://fabjan4u.github.io/data-keychain/ voor de live teller).")

    # ── SLIDE 3 (NIEUW): QR-VALSTRIK & DATA-TELLER ─────────────────────────────
    s_rev = prs.slides.add_slide(blank)
    set_bg(s_rev)
    add_header(s_rev, "De QR-Valstrik: Live Teller", "Zó makkelijk scan je — zóveel data geef je weg", RED)
    add_title(s_rev, "Boem! Zóveel data gaven jullie net gratis weg")

    # Left: Big Counter Card
    add_card(s_rev, Inches(0.65), Inches(1.85), Inches(5.75), Inches(4.15), RGBColor(38, 16, 26), RED, 1.8)
    add_badge(s_rev, Inches(0.95), Inches(2.12), Inches(3.2), "Rekenvoorbeeld 1 klas", RGBColor(75, 22, 34), RED_LIGHT)

    # 2 mini metric boxes
    m1 = add_card(s_rev, Inches(0.95), Inches(2.62), Inches(2.45), Inches(1.2), BG, BORDER, 1.0)
    tf_m1 = m1.text_frame
    tf_m1.vertical_anchor = MSO_ANCHOR.MIDDLE
    p_m1 = tf_m1.paragraphs[0]
    p_m1.alignment = PP_ALIGN.CENTER
    r_m1a = p_m1.add_run()
    r_m1a.text = "25\n"
    r_m1a.font.name = FONT_MONO
    r_m1a.font.size = Pt(32)
    r_m1a.font.bold = True
    r_m1a.font.color.rgb = CYAN
    r_m1b = p_m1.add_run()
    r_m1b.text = "leerlingen gescand"
    r_m1b.font.name = FONT_BODY
    r_m1b.font.size = Pt(12)
    r_m1b.font.color.rgb = MUTED

    m2 = add_card(s_rev, Inches(3.62), Inches(2.62), Inches(2.45), Inches(1.2), BG, BORDER, 1.0)
    tf_m2 = m2.text_frame
    tf_m2.vertical_anchor = MSO_ANCHOR.MIDDLE
    p_m2 = tf_m2.paragraphs[0]
    p_m2.alignment = PP_ALIGN.CENTER
    r_m2a = p_m2.add_run()
    r_m2a.text = "14\n"
    r_m2a.font.name = FONT_MONO
    r_m2a.font.size = Pt(32)
    r_m2a.font.bold = True
    r_m2a.font.color.rgb = LIME
    r_m2b = p_m2.add_run()
    r_m2b.text = "datapunten / scan"
    r_m2b.font.name = FONT_BODY
    r_m2b.font.size = Pt(12)
    r_m2b.font.color.rgb = MUTED

    # Big total counter box
    tot_box = add_card(s_rev, Inches(0.95), Inches(3.98), Inches(5.12), Inches(1.75), BG, RED, 1.8)
    tf_tot = tot_box.text_frame
    tf_tot.vertical_anchor = MSO_ANCHOR.MIDDLE
    p_tot = tf_tot.paragraphs[0]
    p_tot.alignment = PP_ALIGN.CENTER
    rt1 = p_tot.add_run()
    rt1.text = "350 DATAPUNTEN\n"
    rt1.font.name = FONT_MONO
    rt1.font.size = Pt(34)
    rt1.font.bold = True
    rt1.font.color.rgb = RED
    rt2 = p_tot.add_run()
    rt2.text = "buitgemaakt in minder dan 10 seconden!"
    rt2.font.name = FONT_BODY
    rt2.font.size = Pt(14)
    rt2.font.color.rgb = RED_LIGHT

    # Right: 4 leaked categories
    add_card(s_rev, Inches(6.7), Inches(1.85), Inches(5.98), Inches(4.15), CARD, CYAN, 1.5)
    add_title(s_rev, "Wat 1 QR-scan direct verraadt:", top=Inches(2.1), size=22, color=TEXT, left=Inches(7.0), width=Inches(5.4))
    add_bullets(s_rev, Inches(7.0), Inches(2.68), Inches(5.4), Inches(3.1), [
        ("1. Apparaat & OS:", "iPhone / Android, browser, CPU & werkgeheugen."),
        ("2. Scherm & Taal:", "Exacte resolutie, pixelratio & taalinstelling."),
        ("3. Regio & Netwerk:", "IP-locatie, tijdzone & wifi / 4G-verbinding."),
        ("4. Bron & Tracking:", "Welke QR, hoe laat & cookie-toestemming."),
    ], font_size=15.5, space_after=8)

    add_callout(s_rev, "De les:", "Niemand vroeg eerst 'Wie heeft deze QR-code gemaakt?' — zo makkelijk ligt jouw data op straat.", RED, CARD_DARK, RED_LIGHT)
    set_notes(s_rev, "Vraag wie er heeft gecheckt van wie de QR-code was voordat ze scanden. Laat zien dat 1 klas van 25 leerlingen binnen 10 seconden al 350 datapunten lekt.")

    # ── SLIDE 4: KERNCONCEPT ────────────────────────────────────────────────────
    s2 = prs.slides.add_slide(blank)
    set_bg(s2)
    add_header(s2, "Het Kernconcept", "Waarom geen naam op je sleutelhanger?", CYAN)
    add_title(s2, "Van Anti-Privacy Datalek naar Data-Avatar")

    # Left card: Bad
    add_card(s2, Inches(0.65), Inches(1.85), Inches(5.8), Inches(4.15), RGBColor(38, 16, 26), RED, 1.8)
    add_badge(s2, Inches(0.95), Inches(2.12), Inches(2.4), "Oud idee: Anti-Privacy", RGBColor(75, 22, 34), RED_LIGHT)
    add_title(s2, "Naam + Geboortedatum", top=Inches(2.62), size=24, color=TEXT, left=Inches(0.95), width=Inches(5.2))
    add_bullets(s2, Inches(0.95), Inches(3.22), Inches(5.2), Inches(2.5), [
        ("X", "Iedereen die je sleutels vindt, ziet direct wie je bent."),
        ("X", "Makkelijk te misbruiken voor wachtwoorden of socials."),
        ("X", "Sleutels kwijt = privégegevens liggen op straat."),
    ], font_size=17)

    # Right card: Good
    add_card(s2, Inches(6.88), Inches(1.85), Inches(5.8), Inches(4.15), RGBColor(12, 32, 54), CYAN, 1.8)
    add_badge(s2, Inches(7.18), Inches(2.12), Inches(2.6), "Nieuw idee: Gecodeerd", RGBColor(10, 56, 82), CYAN)
    add_title(s2, "Gecodeerde Data-Keychain", top=Inches(2.62), size=24, color=TEXT, left=Inches(7.18), width=Inches(5.2))
    add_bullets(s2, Inches(7.18), Inches(3.22), Inches(5.2), Inches(2.5), [
        ("1.", "Je verwerkt 3 persoonlijke datapunten over jezelf."),
        ("2.", "Als symbolen, vormen of hoogtes in 3D."),
        ("3.", "Alleen jij kunt jouw Data-Avatar ontsleutelen!"),
    ], font_size=17)

    add_callout(s2, "Programma:", "00-10 min Privacy & Cookies   |   10-18 min Profiel Coderen (papier)   |   18-38 min Tinkercad (.STL)", BORDER, CARD_DARK, CYAN)
    set_notes(s2, "Benoem duidelijk het gevaar van een standaard 3D-sleutelhanger met naam/geboortedatum en introduceer het idee van de fysieke Data-Avatar.")

    # ── SLIDE 3: FASE 1 PRIKKELVRAAG & COOKIES ──────────────────────────────────
    s3 = prs.slides.add_slide(blank)
    set_bg(s3)
    add_header(s3, "Fase 1: De Privacy-Check & Cookies", "00:00 - 10:00 (10 min)  |  Klassikaal & interactief", CYAN)
    add_title(s3, "Prikkelvraag: Even eerlijk...")

    # Giant question card
    qcard = add_card(s3, Inches(0.65), Inches(1.9), Inches(6.1), Inches(4.1), CARD, CYAN, 1.5)
    qtb = s3.shapes.add_textbox(Inches(0.95), Inches(2.18), Inches(5.5), Inches(2.3))
    qtf = qtb.text_frame
    qtf.word_wrap = True
    qp = qtf.paragraphs[0]
    qp.line_spacing = 1.18
    qr = qp.add_run()
    qr.text = "“Wie heeft er vandaag al op ‘Accepteren’ geklikt zonder te lezen?”"
    qr.font.name = FONT_HEAD
    qr.font.size = Pt(26)
    qr.font.bold = True
    qr.font.color.rgb = LIME

    sub3 = s3.shapes.add_textbox(Inches(0.95), Inches(4.65), Inches(5.5), Inches(1.15))
    s3tf = sub3.text_frame
    s3tf.word_wrap = True
    s3p = s3tf.paragraphs[0]
    s3r = s3p.add_run()
    s3r.text = "Steek je hand op! Waarom klikken we bijna allemaal blind op ja? Omdat websites je expres sturen met een grote groene knop."
    s3r.font.name = FONT_BODY
    s3r.font.size = Pt(16)
    s3r.font.color.rgb = RGBColor(203, 213, 225)

    # Cookie Banner Mockup right
    add_card(s3, Inches(7.05), Inches(2.05), Inches(5.63), Inches(3.85), RGBColor(11, 18, 34), BORDER, 2.0)
    add_badge(s3, Inches(7.35), Inches(2.35), Inches(2.2), "Cookie-melding", RGBColor(30, 41, 59), CYAN)
    add_title(s3, "Wij waarderen jouw privacy*", top=Inches(2.85), size=22, color=TEXT, left=Inches(7.35), width=Inches(5.0))
    add_bullets(s3, Inches(7.35), Inches(3.45), Inches(5.0), Inches(1.3), [
        ("", "Door op Accepteren te klikken deel je jouw locatie, apparaat en klikgedrag met 482 advertentiepartners."),
    ], font_size=16)

    # Small link vs huge green button
    tiny = s3.shapes.add_textbox(Inches(7.35), Inches(4.95), Inches(2.2), Inches(0.5))
    tp = tiny.text_frame.paragraphs[0]
    tr = tp.add_run()
    tr.text = "Instellingen (14 schermen)"
    tr.font.name = FONT_BODY
    tr.font.size = Pt(12)
    tr.font.underline = True
    tr.font.color.rgb = MUTED

    big_btn = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(9.65), Inches(4.82), Inches(2.75), Inches(0.72))
    big_btn.adjustments[0] = 0.2
    big_btn.fill.solid()
    big_btn.fill.fore_color.rgb = LIME
    big_btn.line.fill.background()
    btf = big_btn.text_frame
    btf.vertical_anchor = MSO_ANCHOR.MIDDLE
    bp = btf.paragraphs[0]
    bp.alignment = PP_ALIGN.CENTER
    br = bp.add_run()
    br.text = "ALLES ACCEPTEREN"
    br.font.name = FONT_HEAD
    br.font.size = Pt(14)
    br.font.bold = True
    br.font.color.rgb = BG

    add_callout(s3, "Klassikale check:", "Waarom is de 'Weigeren'-knop altijd verstopt of grijs? (Dark patterns!)", BORDER, CARD_DARK, CYAN)
    set_notes(s3, "Start klassikaal met de prikkelvraag. Bespreek dat bijna iedereen blind klikt omdat de knop zo is ontworpen.")

    # ── SLIDE 4: DATA & TRACKING IN 5 SECONDEN ──────────────────────────────────
    s4 = prs.slides.add_slide(blank)
    set_bg(s4)
    add_header(s4, "Fase 1: Wat is Data & Tracking?", "00:00 - 10:00  |  Binnen 5 seconden", CYAN)
    add_title(s4, "Wat een website binnen 5 seconden van je weet")

    cards_s4 = [
        ("1. LOCATIE", "Waar je bent", "Via je IP-adres of GPS weet een app direct in welke stad of wijk je bent — en welke plekken je vaak bezoekt.", "Bijv. Zoetermeer / school-wifi", CYAN),
        ("2. APPARAAT", "Welk toestel je hebt", "Je type telefoon of laptop, schermgrootte, batterijniveau, browser en taalinstelling worden direct uitgelezen.", "Bijv. iPhone / Windows-laptop", LIME),
        ("3. KLIKGEDRAG", "Wat jou boeit", "Hoelang je blijft hangen bij een video, waar je op tikt, hoe snel je scrolt en waar je stopt met kijken.", "Bouwt een compleet profiel", CORAL_LIGHT),
    ]
    for idx, (tag, head, desc, foot, col) in enumerate(cards_s4):
        left = Inches(0.65 + idx * 4.1)
        add_card(s4, left, Inches(1.85), Inches(3.82), Inches(4.1), CARD, col, 1.5)
        add_badge(s4, left + Inches(0.28), Inches(2.15), Inches(1.8), tag, CARD_DARK, col)
        add_title(s4, head, top=Inches(2.68), size=22, color=TEXT, left=left + Inches(0.28), width=Inches(3.26))
        add_bullets(s4, left + Inches(0.28), Inches(3.25), Inches(3.26), Inches(1.9), [("", desc)], font_size=16)
        ft = s4.shapes.add_textbox(left + Inches(0.28), Inches(5.35), Inches(3.26), Inches(0.4))
        fp = ft.text_frame.paragraphs[0]
        fr = fp.add_run()
        fr.text = foot
        fr.font.name = FONT_MONO
        fr.font.size = Pt(12)
        fr.font.bold = True
        fr.font.color.rgb = col

    add_callout(s4, "Waarom zijn 'gratis' apps gratis?", "Jouw profiel is het product. Adverteerders betalen grof geld voor wat jij leuk vindt.", LIME, RGBColor(18, 36, 24), LIME)
    set_notes(s4, "Laat zien hoe snel tracking gaat (binnen 5 seconden) en leg het verdienmodel van gratis apps uit.")

    # ── SLIDE 5: OPENBAAR VS PRIVE & ENCRYPTIE ──────────────────────────────────
    s5 = prs.slides.add_slide(blank)
    set_bg(s5)
    add_header(s5, "Fase 1: Het Bruggetje", "Openbaar vs. Privé & Versleuteling", CYAN)
    add_title(s5, "Wat deel je wél — en wat gaat achter slot?")

    add_card(s5, Inches(0.65), Inches(1.82), Inches(5.8), Inches(3.15), RGBColor(14, 34, 28), GREEN, 1.6)
    add_badge(s5, Inches(0.95), Inches(2.05), Inches(3.1), "OPENBAAR (Veilig in code)", RGBColor(20, 56, 40), GREEN)
    add_bullets(s5, Inches(0.95), Inches(2.6), Inches(5.2), Inches(2.1), [
        ("+", "Je muzieksmaak (bijv. hiphop, pop, techno)"),
        ("+", "Je favoriete game of hobby/sport"),
        ("+", "Een los getal zonder uitleg erbij"),
    ], font_size=17, space_after=8)

    add_card(s5, Inches(6.88), Inches(1.82), Inches(5.8), Inches(3.15), RGBColor(40, 16, 26), RED, 1.6)
    add_badge(s5, Inches(7.18), Inches(2.05), Inches(3.1), "PRIVE (Achter slot & grendel!)", RGBColor(74, 22, 34), RED_LIGHT)
    add_bullets(s5, Inches(7.18), Inches(2.6), Inches(5.2), Inches(2.1), [
        ("!", "Wachtwoorden of pincodes"),
        ("!", "Je huisadres of schoolrooster"),
        ("!", "Telefoonnummer, volledige naam + geboortedatum"),
    ], font_size=17, space_after=8)

    # Encryption Banner
    add_card(s5, Inches(0.65), Inches(5.22), Inches(12.03), Inches(1.75), RGBColor(12, 30, 52), CYAN, 1.8)
    add_badge(s5, Inches(0.95), Inches(5.45), Inches(3.2), "BEGRIP: ENCRYPTIE / VERSLEUTELING", RGBColor(10, 52, 76), CYAN)
    add_bullets(s5, Inches(0.95), Inches(5.95), Inches(7.3), Inches(0.85), [
        ("", "Informatie zó verpakken dat een buitenstaander niet ziet wat er staat, maar jij wel."),
    ], font_size=17)

    enc_pill = add_card(s5, Inches(8.45), Inches(5.48), Inches(3.9), Inches(1.2), BG, BORDER, 1.2)
    etf = enc_pill.text_frame
    etf.vertical_anchor = MSO_ANCHOR.MIDDLE
    ep = etf.paragraphs[0]
    ep.alignment = PP_ALIGN.CENTER
    er = ep.add_run()
    er.text = "\"Gamer · 4u · Sam\"\n  ->  [ Zeshoek | 4x | S-7 ]"
    er.font.name = FONT_MONO
    er.font.size = Pt(14)
    er.font.bold = True
    er.font.color.rgb = LIME
    set_notes(s5, "Bruggetje van privacy naar ontwerp: we verpakken persoonlijke info zó dat niemand het herkent behalve jijzelf (encryptie).")

    # ── SLIDE 8: FASE 2 OP PAPIER ───────────────────────────────────────────────
    s6 = prs.slides.add_slide(blank)
    set_bg(s6)
    add_header(s6, "Fase 2: Jouw Data-Profiel Coderen", "10:00 - 18:00 (8 min)  |  Op papier (Werkblad A4)", LIME)
    add_title(s6, "Eerst op papier: 3 vragen -> 3 codes")

    cols_s6 = [
        ("DATAPUNT 1", "Getal -> Aantal of Hoogte", "Kies bijv. je geboortemaand of uren per dag op je telefoon.", "Bijv. 4 uur = 4 ringen, 4 blokjes of 4 mm hoog.", CYAN),
        ("DATAPUNT 2", "Categorie -> Basisvorm", "Wat is jouw online rol? Kies een vaste basisvorm voor op je hanger.", "Gamer = zeshoek  |  Creator = ster\nSport = cirkel  |  Muziek = driehoek", LIME),
        ("DATAPUNT 3", "Beveiliging -> Symbool / Code", "GEEN volledige voornaam of wachtwoord! (Dat is een datalek bij verlies.)", "Kies een eigen symbool of gecodeerde lettercombinatie.", CORAL),
    ]
    for idx, (tag, head, desc, ex, col) in enumerate(cols_s6):
        left = Inches(0.65 + idx * 4.1)
        add_card(s6, left, Inches(1.85), Inches(3.82), Inches(4.15), CARD, col, 1.6)
        add_badge(s6, left + Inches(0.28), Inches(2.15), Inches(1.8), tag, CARD_DARK, col)
        add_title(s6, head, top=Inches(2.68), size=19, color=TEXT, left=left + Inches(0.28), width=Inches(3.26))
        add_bullets(s6, left + Inches(0.28), Inches(3.45), Inches(3.26), Inches(1.2), [("", desc)], font_size=15.5)

        exb = add_card(s6, left + Inches(0.28), Inches(4.75), Inches(3.26), Inches(1.0), BG, col, 1.0)
        etf = exb.text_frame
        etf.word_wrap = True
        etf.margin_left = Inches(0.14)
        etf.margin_right = Inches(0.14)
        etf.vertical_anchor = MSO_ANCHOR.MIDDLE
        ep = etf.paragraphs[0]
        er = ep.add_run()
        er.text = ex
        er.font.name = FONT_BODY
        er.font.size = Pt(13.5)
        er.font.bold = True
        er.font.color.rgb = col

    add_callout(s6, "Werkblad-regel:", "Laptops blijven tijdens deze 8 minuten dicht! Vul eerst je A4-werkblad in.", LIME, CARD_DARK, LIME)
    set_notes(s6, "Deel de A4-werkbladen uit. Benadruk dat iedereen eerst op papier zijn 3 datapunten vertaalt naar vormen en hoogtes.")

    # ── SLIDE 7: HET CODEBOEK (SHAPES + RULES) ──────────────────────────────────
    s7 = prs.slides.add_slide(blank)
    set_bg(s7)
    add_header(s7, "Fase 2: Het Codeboek", "Spiekkaart tijdens het invullen", LIME)
    add_title(s7, "Datapunt 2: Kies jouw Online Rol -> Basisvorm")

    s7.shapes.add_picture(str(roles_png), Inches(0.65), Inches(1.82), width=Inches(12.03))

    add_card(s7, Inches(0.65), Inches(4.35), Inches(5.8), Inches(1.7), CARD, CYAN, 1.5)
    add_title(s7, "Datapunt 1: Getal (Aantal / Hoogte)", top=Inches(4.52), size=19, color=CYAN, left=Inches(0.95), width=Inches(5.2))
    add_bullets(s7, Inches(0.95), Inches(5.02), Inches(5.2), Inches(0.9), [
        ("", "4 uur telefoon = 4 blokjes, 4 ringen of 4 mm hoog.\nGeboortemaand 9 = 9 kleine puntjes of 9 mm breed."),
    ], font_size=15)

    add_card(s7, Inches(6.88), Inches(4.35), Inches(5.8), Inches(1.7), CARD, CORAL, 1.5)
    add_title(s7, "Datapunt 3: Beveiliging (Geen naam!)", top=Inches(4.52), size=18, color=CORAL_LIGHT, left=Inches(7.18), width=Inches(5.2))
    add_bullets(s7, Inches(7.18), Inches(5.02), Inches(5.2), Inches(0.9), [
        ("", "Zet nooit je volledige voornaam of wachtwoord erop.\nGebruik een eigen symbool of gecodeerde letters (bijv. S-7)."),
    ], font_size=15)

    add_callout(s7, "Check:", "Heb je alle 3 de datapunten op je werkblad geschetst? Dan ben je bijna klaar voor Tinkercad!", BORDER, CARD_DARK, LIME)
    set_notes(s7, "Laat deze overzichtsslide op het bord staan tijdens de 8 minuten invultijd op het werkblad.")

    # ── SLIDE 10: VOORBEELD VAN PAPIER NAAR 3D ──────────────────────────────────
    s8 = prs.slides.add_slide(blank)
    set_bg(s8)
    add_header(s8, "Fase 2: Voorbeeld", "Van werkblad naar Data-Avatar", LIME)
    add_title(s8, "Zo ziet een ingevuld voorbeeld eruit")

    add_card(s8, Inches(0.65), Inches(1.85), Inches(4.5), Inches(4.15), CARD, LIME, 1.5)
    add_badge(s8, Inches(0.92), Inches(2.12), Inches(2.2), "Op het werkblad", RGBColor(24, 48, 22), LIME)
    add_bullets(s8, Inches(0.92), Inches(2.75), Inches(3.95), Inches(3.0), [
        ("1. Getal:", "4 uur schermtijd/dag -> 4 blokjes naast elkaar."),
        ("2. Rol:", "Gamer -> Zeshoek (Polygon)."),
        ("3. Code:", "Geen 'Sam', maar bliksem + S-7."),
    ], font_size=17, space_after=16)

    s8.shapes.add_picture(str(ex_png), Inches(5.45), Inches(2.05), width=Inches(7.25))
    add_callout(s8, "Resultaat:", "Een vinder ziet alleen een cool 3D-design. Jij leest direct: Gamer · 4 uur · S-7.", CYAN, CARD_DARK, CYAN)
    set_notes(s8, "Loop het concrete voorbeeld kort langs zodat niemand vastloopt bij het schetsen.")

    # ── SLIDE 9: FASE 3 TINKERCAD 3-MINUTEN DEMO ────────────────────────────────
    s9 = prs.slides.add_slide(blank)
    set_bg(s9)
    add_header(s9, "Fase 3: Bouwen in Tinkercad", "18:00 - 38:00 (20 min)  |  3-minuten demo", CORAL)
    add_title(s9, "De 3 Basisacties in Tinkercad")

    steps_s9 = [
        ("STAP 1", "Basisvorm slepen", "Sleep een Box naar het werkvlak en zet de maat op 50 x 25 x 4 mm.", CORAL, tc_pngs[0]),
        ("STAP 2", "3 Datavormen & Hoogtes", "Zet jouw 3 gecodeerde vormen bovenop de basis en pas de hoogtes aan.", CYAN, tc_pngs[1]),
        ("STAP 3", "Gat (Hole) & Groeperen", "Zet een Cylinder 'Hole' van 5 mm aan de rand, selecteer alles en druk op Ctrl + G.", LIME, tc_pngs[2]),
    ]
    for idx, (tag, head, desc, col, img_p) in enumerate(steps_s9):
        left = Inches(0.65 + idx * 4.1)
        add_card(s9, left, Inches(1.85), Inches(3.82), Inches(4.15), CARD, col, 1.6)
        add_badge(s9, left + Inches(0.28), Inches(2.12), Inches(1.3), tag, CARD_DARK, col)
        add_title(s9, head, top=Inches(2.58), size=18.5, color=TEXT, left=left + Inches(0.28), width=Inches(3.26))
        s9.shapes.add_picture(str(img_p), left + Inches(0.25), Inches(3.22), width=Inches(3.32))
        add_bullets(s9, left + Inches(0.28), Inches(4.72), Inches(3.26), Inches(1.15), [("", desc)], font_size=15)

    add_callout(s9, "Opslaan voor het ONC:", "Klaar? Klik op Export -> .STL en sla je bestand op om op het ONC te printen!", CORAL, CARD_DARK, CORAL_LIGHT)
    set_notes(s9, "Laptops open! Demonstreer deze exacte 3 acties in maximaal 3 minuten live op het scherm: Box 50x25x4 mm, 3 vormen + hoogtes, Hole 5mm + Ctrl+G.")

    # ── SLIDE 10: 3D-PRINT CHECKLIST & EXPORT ───────────────────────────────────
    s10 = prs.slides.add_slide(blank)
    set_bg(s10)
    add_header(s10, "Fase 3: 3D-Print Check (ONC)", "Voorkom mislukte prints", CORAL)
    add_title(s10, "Check dit voordat je .STL opslaat!")

    add_card(s10, Inches(0.65), Inches(1.85), Inches(6.1), Inches(4.15), CARD, LIME, 1.5)
    add_title(s10, "Technische 3D-Print Check", top=Inches(2.12), size=22, color=LIME, left=Inches(0.95), width=Inches(5.5))
    add_bullets(s10, Inches(0.95), Inches(2.72), Inches(5.5), Inches(3.1), [
        ("1.", "Alles vast aan de basis? (Geen zwevende blokjes!)"),
        ("2.", "Gat 5 mm heeft min. 2-3 mm rand zodat hij niet breekt."),
        ("3.", "Alles gegroepeerd met Ctrl + G (anders geen gat)."),
        ("4.", "Formaat rond 50 x 25 x 4 mm (millimeters, geen cm!)."),
    ], font_size=16, space_after=10)

    add_card(s10, Inches(7.05), Inches(1.85), Inches(5.63), Inches(4.15), RGBColor(12, 32, 54), CYAN, 1.5)
    add_badge(s10, Inches(7.35), Inches(2.12), Inches(2.1), "Export -> .STL", RGBColor(10, 56, 82), CYAN)
    add_title(s10, "Opslaan voor het ONC", top=Inches(2.62), size=22, color=TEXT, left=Inches(7.35), width=Inches(5.05))
    add_bullets(s10, Inches(7.35), Inches(3.22), Inches(5.05), Inches(2.5), [
        ("Stap 1:", "Bestandsnaam: Voornaam_Klas_Keychain.stl (niet op je hanger!)."),
        ("Stap 2:", "Klik rechtsboven op Export -> kies .STL"),
        ("Stap 3:", "Lever in om op het ONC te 3D-printen!"),
    ], font_size=16.5, space_after=12)

    add_callout(s10, "Laatste Privacy-Check:", "Staat er echt geen volledige naam, adres of wachtwoord op je 3D-hanger?", RED, RGBColor(40, 16, 26), RED_LIGHT)
    set_notes(s10, "Laat leerlingen deze 4 punten checken voordat ze exporteren naar .stl voor de 3D-printer op het ONC.")

    # ── SLIDE 11: BOUW-DASHBOARD / SPIEKBRIEFJE ─────────────────────────────────
    s11 = prs.slides.add_slide(blank)
    set_bg(s11)
    add_header(s11, "Fase 3: Hands-on Bouwtijd", "18:00 - 38:00 (20 min)  |  Aan de slag!", CORAL)
    add_title(s11, "Bouw-Dashboard & Sneltoetsen")

    add_card(s11, Inches(0.65), Inches(1.85), Inches(5.8), Inches(4.15), CARD, CYAN, 1.5)
    add_title(s11, "Maten & Online Rollen", top=Inches(2.12), size=22, color=CYAN, left=Inches(0.95), width=Inches(5.2))
    add_bullets(s11, Inches(0.95), Inches(2.72), Inches(5.2), Inches(3.0), [
        ("Basisvorm:", "50 x 25 x 4 mm (Box)"),
        ("Sleutelgat:", "Cylinder 'Hole' 5 x 5 mm"),
        ("Gamer:", "Zeshoek   |   Creator/TikTok: Ster"),
        ("Sport:", "Cirkel   |   Muziek: Driehoek"),
    ], font_size=17, space_after=14)

    add_card(s11, Inches(6.88), Inches(1.85), Inches(5.8), Inches(4.15), CARD, LIME, 1.5)
    add_title(s11, "Handige Tinkercad Sneltoetsen", top=Inches(2.12), size=22, color=LIME, left=Inches(7.18), width=Inches(5.2))
    add_bullets(s11, Inches(7.18), Inches(2.72), Inches(5.2), Inches(3.0), [
        ("Ctrl + G", "Geselecteerde vormen groeperen"),
        ("Ctrl + D", "Vorm snel dupliceren (handig voor rijtjes!)"),
        ("Ctrl + Z", "Laatste stap ongedaan maken"),
        ("W-toets", "Werkvlak bovenop je basisplaat zetten"),
    ], font_size=17, space_after=14)

    add_callout(s11, "Klaar met bouwen?", "Loop Slide 12 (de 3D-print check) na en exporteer je .STL-bestand voor het ONC!", LIME, CARD_DARK, LIME)
    set_notes(s11, "Laat dit spiekbriefje op het bord staan tijdens het 20 minuten bouwen in Tinkercad.")

    # ── SLIDE 12: WRAP-UP & ONTSLEUTEL-TEST ─────────────────────────────────────
    s12 = prs.slides.add_slide(blank)
    set_bg(s12)
    add_header(s12, "Afronding: De Ontsleutel-Test", "38:00  |  Missie volbracht!", VIOLET)
    add_title(s12, "Test je ontwerp met je buurman!")

    cards_s12 = [
        ("1. ONTSLEUTEL-TEST", "Kan de buurman het raden?", "Kijk op elkaars scherm. Ziet de buurman zonder spiekbriefje niet wat jouw 3 datapunten zijn? Geslaagd!", CYAN),
        ("2. COOKIE-ACTIE", "Morgen op je telefoon", "Klik je voortaan blind op 'Alles accepteren', of check je even welke gegevens je weggeeft?", LIME),
        ("3. NAAR DE PRINTER", "Printen op het ONC", "Check of jouw .STL-bestand goed is opgeslagen zodat jouw Data-Avatar straks uit de 3D-printer komt!", CORAL_LIGHT),
    ]
    for idx, (tag, head, desc, col) in enumerate(cards_s12):
        left = Inches(0.65 + idx * 4.1)
        add_card(s12, left, Inches(1.85), Inches(3.82), Inches(4.1), CARD, col, 1.5)
        add_badge(s12, left + Inches(0.28), Inches(2.15), Inches(2.3), tag, CARD_DARK, col)
        add_title(s12, head, top=Inches(2.68), size=19, color=TEXT, left=left + Inches(0.28), width=Inches(3.26))
        add_bullets(s12, left + Inches(0.28), Inches(3.45), Inches(3.26), Inches(2.2), [("", desc)], font_size=15.5)

    add_callout(s12, "Goed gewerkt!", "Jouw persoonlijke Data-Keychain is veilig, gecodeerd en klaar voor de 3D-printer op het ONC.", VIOLET, RGBColor(26, 20, 48), VIOLET)
    set_notes(s12, "Sluit klassikaal af met de buurman-ontsleuteltest en de vraag wat ze vanaf morgen anders doen bij cookies.")

    # Voeg subtiele slidenummers (01 / 14) rechtsonder toe op elke slide
    total_slides = len(prs.slides)
    for idx, sl in enumerate(prs.slides, start=1):
        num_tb = sl.shapes.add_textbox(Inches(11.65), Inches(7.10), Inches(1.03), Inches(0.32))
        ntf = num_tb.text_frame
        ntf.margin_left = ntf.margin_right = ntf.margin_top = ntf.margin_bottom = 0
        np = ntf.paragraphs[0]
        np.alignment = PP_ALIGN.RIGHT
        nr = np.add_run()
        nr.text = f"{idx:02d} / {total_slides:02d}"
        nr.font.name = FONT_MONO
        nr.font.size = Pt(10)
        nr.font.color.rgb = MUTED

    pptx_path = OUT_DIR / "Gecodeerde_Data_Keychain_Workshop.pptx"
    prs.save(pptx_path)
    print(f"Saved: {pptx_path}")


if __name__ == "__main__":
    build_deck()
