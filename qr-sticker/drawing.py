"""Small vector/PIL helpers used to compose the QR sticker."""

from __future__ import annotations

import math

import numpy as np
from PIL import Image, ImageDraw, ImageFilter

# ----------------------------------------------------------------------------
# SVG path -> RGBA image (uses matplotlib's Agg rasterizer, nonzero winding)
# ----------------------------------------------------------------------------


def svg_path_image(
    path_d: str,
    viewbox: tuple[float, float, float, float],
    size: int,
    color: tuple[int, int, int, int] = (255, 255, 255, 255),
) -> Image.Image:
    """Rasterize an SVG path into a square RGBA image (nonzero winding, AA)."""
    from fontTools.pens.qu2cuPen import Qu2CuPen
    from fontTools.pens.recordingPen import RecordingPen
    from fontTools.svgLib.path import parse_path
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    from matplotlib.figure import Figure
    from matplotlib.path import Path as MplPath
    from matplotlib.patches import PathPatch

    vb_x, vb_y, vb_w, vb_h = viewbox
    rec = RecordingPen()
    parse_path(path_d, rec)
    flat = RecordingPen()
    rec.replay(Qu2CuPen(flat, max_err=0.05, all_cubic=True))

    verts: list[tuple[float, float]] = []
    codes: list[int] = []
    for op, args in flat.value:
        if op == "moveTo":
            (p,) = args
            verts.append((p[0], p[1]))
            codes.append(MplPath.MOVETO)
        elif op == "lineTo":
            (p,) = args
            verts.append((p[0], p[1]))
            codes.append(MplPath.LINETO)
        elif op == "curveTo":
            for p in args:
                verts.append((p[0], p[1]))
                codes.append(MplPath.CURVE4)
        elif op == "closePath":
            verts.append(verts[-1] if verts else (0, 0))
            codes.append(MplPath.CLOSEPOLY)
    mpl_path = MplPath(verts, codes)

    fig = Figure(figsize=(size / 200, size / 200), dpi=200)
    fig.patch.set_alpha(0.0)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(vb_x, vb_x + vb_w)
    ax.set_ylim(vb_y, vb_y + vb_h)  # SVG coords are already y-down -> invert axis
    ax.invert_yaxis()
    ax.axis("off")
    ax.patch.set_alpha(0.0)
    ax.add_patch(PathPatch(mpl_path, facecolor=tuple(c / 255 for c in color), edgecolor="none"))
    FigureCanvasAgg(fig).draw()
    return Image.fromarray(np.asarray(fig.canvas.buffer_rgba()).copy(), "RGBA")


# ----------------------------------------------------------------------------
# gradients / shapes
# ----------------------------------------------------------------------------


def vertical_gradient(size: tuple[int, int], top: tuple, bottom: tuple) -> Image.Image:
    w, h = size
    t = np.linspace(0, 1, h)[:, None]
    top_a = np.array(top, dtype=float)
    bottom_a = np.array(bottom, dtype=float)
    rows = top_a + (bottom_a - top_a) * t
    arr = np.repeat(rows[:, None, :], w, axis=1).astype(np.uint8)
    return Image.fromarray(arr, "RGB" if arr.shape[2] == 3 else "RGBA")


def radial_glow(size: tuple[int, int], color: tuple, center=(0.5, 0.15), radius=0.75, strength=0.85):
    w, h = size
    yy, xx = np.mgrid[0:h, 0:w]
    cx, cy = center[0] * w, center[1] * h
    d = np.sqrt(((xx - cx) / w) ** 2 + ((yy - cy) / h) ** 2) / radius
    a = np.clip(1 - d, 0, 1) ** 2 * strength
    arr = np.zeros((h, w, 4), dtype=np.uint8)
    arr[..., 0] = color[0]
    arr[..., 1] = color[1]
    arr[..., 2] = color[2]
    arr[..., 3] = (a * 255).astype(np.uint8)
    return Image.fromarray(arr, "RGBA")


def rounded_mask(size: tuple[int, int], radius: int, ss: int = 4) -> Image.Image:
    w, h = size
    m = Image.new("L", (w * ss, h * ss), 0)
    ImageDraw.Draw(m).rounded_rectangle([0, 0, w * ss - 1, h * ss - 1], radius * ss, fill=255)
    return m.resize((w, h), Image.LANCZOS)


def drop_shadow(mask: Image.Image, offset=(0, 18), blur=26, opacity=110) -> Image.Image:
    w, h = mask.size
    pad = blur * 3
    canvas = Image.new("L", (w + 2 * pad, h + 2 * pad), 0)
    canvas.paste(mask, (pad + offset[0], pad + offset[1]))
    canvas = canvas.filter(ImageFilter.GaussianBlur(blur))
    canvas = canvas.point(lambda v: int(v * opacity / 255))
    arr = np.zeros((canvas.height, canvas.width, 4), dtype=np.uint8)
    arr[..., 3] = np.asarray(canvas)
    return Image.fromarray(arr, "RGBA"), pad


# ----------------------------------------------------------------------------
# decorative paw print
# ----------------------------------------------------------------------------


def paw(size: int, color=(255, 255, 255, 255), angle: float = 0.0, ss: int = 4) -> Image.Image:
    """Classic chunky paw print, drawn supersampled then downscaled."""
    S = size * ss
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    def ellipse(cx, cy, rw, rh, rot=0.0):
        layer = Image.new("RGBA", (S, S), (0, 0, 0, 0))
        ImageDraw.Draw(layer).ellipse(
            [cx * S - rw * S / 2, cy * S - rh * S / 2, cx * S + rw * S / 2, cy * S + rh * S / 2],
            fill=color,
        )
        if rot:
            layer = layer.rotate(rot, resample=Image.BICUBIC, center=(cx * S, cy * S))
        img.alpha_composite(layer)

    # toes: outer two sit lower, middle two higher
    ellipse(0.235, 0.335, 0.175, 0.235, -24)
    ellipse(0.415, 0.225, 0.175, 0.245, -8)
    ellipse(0.615, 0.225, 0.175, 0.245, 8)
    ellipse(0.795, 0.335, 0.175, 0.235, 24)
    # main pad
    ellipse(0.515, 0.705, 0.44, 0.35, 0)
    img = img.resize((size, size), Image.LANCZOS)
    if angle:
        img = img.rotate(angle, resample=Image.BICUBIC, expand=True)
    return img
