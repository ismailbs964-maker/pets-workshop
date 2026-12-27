"""Decode the finished sticker at many sizes; fail loudly if the QR broke.

Run:  PYTHONPATH=qr-sticker .qrvenv/bin/python qr-sticker/verify.py
"""

from __future__ import annotations

import io
import os
import sys

import zxingcpp
from PIL import Image, ImageFilter

from make_sticker import URL

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sticker")
PREVIEW = os.path.join(OUT, "whatsapp-qr-sticker-preview.png")


def decodes(img: Image.Image) -> bool:
    results = zxingcpp.read_barcodes(img.convert("RGB"))
    return bool(results) and results[0].text == URL


def main() -> int:
    if not os.path.exists(PREVIEW):
        print(f"missing {PREVIEW} — run make_sticker.py first")
        return 1

    img = Image.open(PREVIEW).convert("RGB")
    failures: list[str] = []

    # 1. size sweep (typical phone-camera resolutions for a 10 cm sticker)
    for size in range(240, 1560, 10):
        if not decodes(img.resize((size, size), Image.LANCZOS)):
            failures.append(f"size {size}px")

    base = img.resize((900, 900), Image.LANCZOS)

    # 2. JPEG compression
    buf = io.BytesIO()
    base.save(buf, "JPEG", quality=60)
    if not decodes(Image.open(buf)):
        failures.append("jpeg q60")

    # 3. blur / low light / glare / noise
    checks = {
        "blur": base.filter(ImageFilter.GaussianBlur(1.4)),
        "low light": base.point(lambda v: int(v * 0.55)),
        "glare": base.point(lambda v: min(255, int(v * 1.45))),
        "rotation 15deg": base.rotate(15, resample=Image.BICUBIC, expand=True, fillcolor="white"),
        "skew 15%": base.transform(
            base.size,
            Image.AFFINE,
            (1, 0.15, -0.15 * base.size[0] / 2, 0, 1, 0),
            resample=Image.BICUBIC,
            fillcolor="white",
        ),
    }
    for label, variant in checks.items():
        if not decodes(variant):
            failures.append(label)

    if failures:
        print(f"FAILED ({len(failures)}): {', '.join(failures[:15])}")
        return 1

    print(f"OK — '{URL}' decodes at every size (240–1550 px) and under "
          "blur, low light, glare, rotation and skew.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
