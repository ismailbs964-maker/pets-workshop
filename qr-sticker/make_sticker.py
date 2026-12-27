"""Build a print-ready WhatsApp QR sticker.

Run:  .qrvenv/bin/python qr-sticker/make_sticker.py
Outputs (qr-sticker/out/):
  whatsapp-qr-sticker.png        2400x2400, transparent die-cut corners
  whatsapp-qr-sticker-print-10cm.pdf  10 x 10 cm page at 300 DPI
  whatsapp-qr-sticker-preview.png small proof on white
"""

from __future__ import annotations

import os

import numpy as np
import qrcode
from PIL import Image, ImageDraw

import drawing
import textrender as tr

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
FONTS = os.path.join(ROOT, "assets", "fonts")
OUT = os.path.join(HERE, "sticker")

# The link the sticker points at (trailing empty "&text=" dropped: same target,
# shorter payload = less dense / easier to scan code).
URL = "https://api.whatsapp.com/send?phone=201055213555"

DISPLAY_PHONE = "0105 521 3555"

DESIGN = 2400  # design canvas (px @ 300 dpi ≈ 20.3 cm)
SS = 2  # supersampling factor

# palette
GREEN_TOP = (35, 205, 120)
GREEN_BOTTOM = (10, 106, 82)
DEEP = (7, 62, 50)
CARD_WHITE = (255, 255, 255)
ACCENT = (11, 118, 84)

WHATSAPP_PATH = (
    "M17.472 14.382c-.297-.149-1.758-.867-2.03-.967-.273-.099-.471-.148-.67.15"
    "-.197.297-.767.966-.94 1.164-.173.199-.347.223-.644.075-.297-.15-1.255-.463"
    "-2.39-1.475-.883-.788-1.48-1.761-1.653-2.059-.173-.297-.018-.458.13-.606"
    ".134-.133.298-.347.446-.52.149-.174.198-.298.298-.497.099-.198.05-.371-.025"
    "-.52-.075-.149-.669-1.612-.916-2.207-.242-.579-.487-.5-.669-.51-.173-.008"
    "-.371-.01-.57-.01-.198 0-.52.074-.792.372-.272.297-1.04 1.016-1.04 2.479 0 "
    "1.462 1.065 2.875 1.213 3.074.149.198 2.096 3.2 5.077 4.487.709.306 1.262.489 "
    "1.694.625.712.227 1.36.195 1.871.118.571-.085 1.758-.719 2.006-1.413.248-.694"
    ".248-1.289.173-1.413-.074-.124-.272-.198-.57-.347m-5.421 7.403h-.004a9.87 9.87 "
    "0 01-5.031-1.378l-.361-.214-3.741.982.998-3.648-.235-.374a9.86 9.86 0 01-1.51"
    "-5.26c.001-5.45 4.436-9.884 9.888-9.884 2.64 0 5.122 1.03 6.988 2.898a9.825 "
    "9.825 0 012.893 6.994c-.003 5.45-4.437 9.884-9.885 9.884m8.413-18.297A11.815 "
    "11.815 0 0012.05 0C5.495 0 .16 5.335.157 11.892c0 2.096.547 4.142 1.588 "
    "5.945L.057 24l6.305-1.654a11.882 11.882 0 005.683 1.448h.005c6.554 0 11.89"
    "-5.335 11.893-11.893a11.821 11.821 0 00-3.48-8.413Z"
)


# ---------------------------------------------------------------------------
# QR code
# ---------------------------------------------------------------------------


def qr_matrix(url: str = URL, border: int = 0):
    qr = qrcode.QRCode(
        error_correction=qrcode.constants.ERROR_CORRECT_H,
        box_size=1,
        border=border,
    )
    qr.add_data(url)
    qr.make(fit=True)
    return qr.get_matrix()


def finder_origins(matrix) -> list[tuple[int, int]]:
    """Top-left module coordinates of the three 7x7 finder patterns."""
    n = len(matrix)
    cands = [(0, 0), (0, n - 7), (n - 7, 0)]
    out = []
    for y, x in cands:
        if all(matrix[y + dy][x + dx] for dy in range(7) for dx in range(7)):
            out.append((y, x))
    return out


def qr_image(px: int, color=DEEP, radius_ratio=0.10, eye_style=True) -> Image.Image:
    matrix = qr_matrix()
    n = len(matrix)
    box = px // n
    px = box * n
    img = Image.new("RGBA", (px, px), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    r = max(1, int(round(box * radius_ratio)))

    finders = finder_origins(matrix)
    skip: set[tuple[int, int]] = set()
    for fy, fx in finders:
        for dy in range(-1, 8):
            for dx in range(-1, 8):
                skip.add((fy + dy, fx + dx))

    for y in range(n):
        for x in range(n):
            if not matrix[y][x]:
                continue
            if eye_style and (y, x) in skip:
                continue
            d.rounded_rectangle(
                [x * box, y * box, (x + 1) * box - 1, (y + 1) * box - 1],
                radius=r,
                fill=color,
            )

    if eye_style:
        for fy, fx in finders:
            x0, y0 = fx * box, fy * box
            x1, y1 = x0 + 7 * box, y0 + 7 * box
            m = box  # one module
            d.rounded_rectangle([x0, y0, x1 - 1, y1 - 1], radius=int(m * 2.1), fill=color)
            # clear inner 5 modules
            d.rounded_rectangle(
                [x0 + m, y0 + m, x1 - m - 1, y1 - m - 1],
                radius=int(m * 1.45),
                fill=(255, 255, 255, 0),
            )
            d.rounded_rectangle(
                [x0 + 2 * m, y0 + 2 * m, x1 - 2 * m - 1, y1 - 2 * m - 1],
                radius=int(m * 0.95),
                fill=color,
            )

    return img


# ---------------------------------------------------------------------------
# sticker
# ---------------------------------------------------------------------------


def text_img(text: str, weight: str, size: float, color) -> Image.Image:
    font = os.path.join(FONTS, f"Cairo-{weight}.ttf")
    arr = tr.render(text, font, size * SS, color=color)
    return Image.fromarray(arr, "RGBA")


def paste_center(canvas: Image.Image, img: Image.Image, cx: int, top: int) -> int:
    """Paste img horizontally centered on cx at y=top (design units)."""
    x = int(cx * SS - img.width / 2)
    canvas.alpha_composite(img, (x, int(top * SS)))
    return int(img.height / SS)


def build() -> Image.Image:
    S = DESIGN * SS
    canvas = Image.new("RGBA", (S, S), (0, 0, 0, 0))

    # --- die-cut white base ------------------------------------------------
    base = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    base.paste(Image.new("RGBA", (S, S), (255, 255, 255, 255)), (0, 0))
    base.putalpha(drawing.rounded_mask((S, S), 300 * SS))
    shadow, pad = drawing.drop_shadow(
        base.getchannel("A"), offset=(0, 14 * SS), blur=22 * SS, opacity=90
    )
    canvas.alpha_composite(shadow, (-pad, -pad))

    # --- inner green body --------------------------------------------------
    inner_w = S - 120 * SS  # 60 design px white border on each side
    grad = drawing.vertical_gradient((inner_w, inner_w), GREEN_TOP, GREEN_BOTTOM).convert("RGBA")
    grad.alpha_composite(
        drawing.radial_glow(
            (inner_w, inner_w), (255, 255, 255), center=(0.5, 0.02), radius=0.9, strength=0.16
        )
    )
    grad.putalpha(drawing.rounded_mask((inner_w, inner_w), 252 * SS))

    paws = [
        (250, 250, 230, -18, 20),
        (2140, 300, 200, 16, 18),
        (300, 2050, 250, 12, 16),
        (2110, 1990, 210, -12, 18),
        (150, 1150, 160, 30, 12),
        (2260, 1200, 160, -30, 12),
    ]
    for px_, py_, size, rot, alpha in paws:
        p = drawing.paw(size * SS, color=(255, 255, 255, int(alpha / 100 * 255)), angle=rot)
        grad.alpha_composite(p, (int(px_ * SS - p.width / 2), int(py_ * SS - p.height / 2)))
    canvas.alpha_composite(grad, (60 * SS, 60 * SS))

    cx = DESIGN // 2
    y = 152.0

    # --- brand row ---------------------------------------------------------
    icon_size = 104
    icon = drawing.svg_path_image(WHATSAPP_PATH, (0, 0, 24, 24), icon_size * SS, (255, 255, 255, 255))
    word = text_img("واتساب", "Bold", 82, (255, 255, 255, 255))
    gap = 24 * SS
    row_w = icon.width + gap + word.width
    row_h = max(icon.height, word.height) / SS
    x0 = int(cx * SS - row_w / 2)
    canvas.alpha_composite(icon, (x0, int((y + (row_h - icon.height / SS) / 2) * SS)))
    canvas.alpha_composite(
        word, (x0 + icon.width + gap, int((y + (row_h - word.height / SS) / 2) * SS))
    )
    y += row_h + 26

    # --- headline ----------------------------------------------------------
    head = text_img("للطلب والاستفسار", "Black", 190, (255, 255, 255, 255))
    y += paste_center(canvas, head, cx, y) + 46

    # --- white card --------------------------------------------------------
    card_top = y
    card_w = 1460.0
    card_pad = 92.0
    qr_px = card_w - 2 * card_pad
    number = text_img(DISPLAY_PHONE, "Black", 106, ACCENT + (255,))
    card_h = card_pad + qr_px + 40 + number.height / SS + 58

    card_mask = drawing.rounded_mask((int(card_w * SS), int(card_h * SS)), 118 * SS)
    card_shadow, cpad = drawing.drop_shadow(
        card_mask, offset=(0, 16 * SS), blur=26 * SS, opacity=105
    )
    canvas.alpha_composite(card_shadow, (int((cx - card_w / 2) * SS) - cpad, int(card_top * SS) - cpad))
    white = Image.new("RGBA", card_mask.size, CARD_WHITE + (255,))
    white.putalpha(card_mask)
    canvas.alpha_composite(white, (int((cx - card_w / 2) * SS), int(card_top * SS)))

    # QR code
    qr = qr_image(int(qr_px * SS))
    qrx = int(cx * SS - qr.width / 2)
    qry = int((card_top + card_pad) * SS)
    canvas.alpha_composite(qr, (qrx, qry))

    # WhatsApp badge in the middle of the code
    badge_size = int(qr.width * 0.215)
    badge = Image.new("RGBA", (badge_size, badge_size), CARD_WHITE + (255,))
    badge.putalpha(drawing.rounded_mask((badge_size, badge_size), int(badge_size * 0.30)))
    glyph = drawing.svg_path_image(
        WHATSAPP_PATH, (0, 0, 24, 24), int(badge_size * 0.68), (37, 211, 102, 255)
    )
    badge.alpha_composite(glyph, ((badge_size - glyph.width) // 2, (badge_size - glyph.height) // 2))
    canvas.alpha_composite(
        badge,
        (int(qr.width / 2 + qrx - badge_size / 2), int(qr.height / 2 + qry - badge_size / 2)),
    )

    # phone number under the code
    paste_center(canvas, number, cx, card_top + card_pad + qr_px + 40)
    y = card_top + card_h + 30

    # --- footer hint -------------------------------------------------------
    hint = text_img("امسح الكود بكاميرا الموبايل", "Bold", 70, (255, 255, 255, 242))
    paste_center(canvas, hint, cx, y + max(0.0, (2296 - y - hint.height / SS) / 2))

    return canvas


def main() -> None:
    os.makedirs(OUT, exist_ok=True)
    hi = build()
    sticker = hi.resize((DESIGN, DESIGN), Image.LANCZOS)
    sticker.save(os.path.join(OUT, "whatsapp-qr-sticker.png"))

    # proof on white (as it will look printed / on a phone)
    proof = Image.new("RGB", (DESIGN, DESIGN), "white")
    proof.paste(sticker, (0, 0), sticker)
    proof.save(os.path.join(OUT, "whatsapp-qr-sticker-preview.png"))

    # print PDF: exactly 10 x 10 cm (300 dpi) -- the 2400 px PNG can be printed
    # at any size up to ~20 cm without quality loss.
    pdf_px = round(10 / 2.54 * 300)
    pdf_img = Image.new("RGB", (pdf_px, pdf_px), "white")
    pdf_img.paste(sticker.resize((pdf_px, pdf_px), Image.LANCZOS), (0, 0), sticker.resize((pdf_px, pdf_px), Image.LANCZOS))
    pdf_img.save(os.path.join(OUT, "whatsapp-qr-sticker-print-10cm.pdf"), "PDF", resolution=300.0)
    print("wrote", OUT)


if __name__ == "__main__":
    main()
