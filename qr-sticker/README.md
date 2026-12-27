# WhatsApp QR sticker

Sticker artwork with a scannable WhatsApp QR code for **0105 521 3555**.

The code points to:

```
https://api.whatsapp.com/send?phone=201055213555
```

(The trailing empty `&text=` from the original link was dropped — it changes nothing
about where the code lands, and a shorter payload keeps the QR grid coarse enough
to stay readable when printed small.)

## Files

| File | Use |
| --- | --- |
| `sticker/whatsapp-qr-sticker.png` | 2400 × 2400 px, transparent die-cut corners (~20 cm @ 300 dpi) — the master file for a print shop |
| `sticker/whatsapp-qr-sticker-print-10cm.pdf` | 10 × 10 cm page, 300 dpi — send this straight to a printer |
| `sticker/whatsapp-qr-sticker-preview.png` | proof with a white background (what it looks like printed / on a phone) |

## Rebuild

```bash
python3 -m venv .qrvenv
.qrvenv/bin/pip install qrcode pillow matplotlib uharfbuzz fonttools numpy zxing-cpp
PYTHONPATH=qr-sticker .qrvenv/bin/python qr-sticker/make_sticker.py   # artwork
PYTHONPATH=qr-sticker .qrvenv/bin/python qr-sticker/verify.py         # decode check
```

`verify.py` decodes the finished sticker at many sizes (240–1550 px) and fails if any
size does not read back as the WhatsApp link, so a style change can never silently
break the code.

## How it is built

* QR: `qrcode`, error correction **H** (30 % recovery, needed for the logo in the
  middle), 2-module-safe rounded modules, redrawn finder eyes, WhatsApp badge at
  21.5 % of the code width.
* Layout/compositing: Pillow at 2× supersampling (`make_sticker.py`), so every edge,
  shadow and paw print is anti-aliased.
* Arabic text: Pillow in this project has no libraqm, so `textrender.py` shapes text
  with **HarfBuzz** (correct joining/ligatures) and rasterizes the outlines through
  matplotlib's Agg renderer. Fonts: Cairo (Regular/Bold/Black) from
  `assets/fonts/`, OFL licensed — see `assets/fonts/OFL.txt`.
* WhatsApp glyph: official simple-icons path, rasterized with `drawing.py`.

## Editing

Brand colours, texts and the phone number are constants at the top of
`make_sticker.py` (`GREEN_TOP`, `GREEN_BOTTOM`, `ACCENT`, `DISPLAY_PHONE`, `URL`).
Sticker body geometry is in `build()`, the QR styling in `qr_image()`.
