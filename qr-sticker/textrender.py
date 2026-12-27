"""Shape & rasterize text with HarfBuzz + matplotlib (full Arabic support).

Pillow in this environment has no libraqm, so arabic_reshaper-style hacks are
needed for PIL text. Instead we shape with HarfBuzz (proper joining, ligatures,
contextual forms) and rasterize the resulting outlines with matplotlib's Agg
renderer (subset of Cairo/FreeType quality, supports compound glyph paths).
"""

from __future__ import annotations

from dataclasses import dataclass
from functools import lru_cache

import numpy as np
import uharfbuzz as hb
from fontTools.pens.qu2cuPen import Qu2CuPen
from fontTools.pens.recordingPen import DecomposingRecordingPen, RecordingPen
from fontTools.ttLib import TTFont
from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure
from matplotlib.path import Path as MplPath
from matplotlib.patches import PathPatch


@dataclass
class Run:
    glyphs: list[tuple[int, float, float, float]]  # gid, x_adv, x_off, y_off
    advance: float


class Font:
    def __init__(self, path: str):
        with open(path, "rb") as fh:
            self.data = fh.read()
        self.tt = TTFont(path, lazy=False)
        self.upem = self.tt["head"].unitsPerEm
        self.order = self.tt.getGlyphOrder()
        self.glyphset = self.tt.getGlyphSet()
        self.hbface = hb.Face(self.data)
        self.hbfont = hb.Font(self.hbface)
        self.hbfont.scale = (self.upem, self.upem)

    def shape(self, text: str, features: dict | None = None) -> Run:
        buf = hb.Buffer()
        buf.add_str(text)
        buf.guess_segment_properties()
        hb.shape(self.hbfont, buf, features or {})
        glyphs = [
            (i.codepoint, p.x_advance, p.x_offset, p.y_offset)
            for i, p in zip(buf.glyph_infos, buf.glyph_positions)
        ]
        adv = sum(g[1] for g in glyphs)
        return Run(glyphs, adv)

    @lru_cache(maxsize=4096)
    def _paths(self, gid: int):
        """Return list of contours, each a list of segments in font units."""
        name = self.order[gid]
        decomposed = DecomposingRecordingPen(self.glyphset)
        self.glyphset[name].draw(decomposed)
        rec = RecordingPen()
        decomposed.replay(Qu2CuPen(rec, max_err=0.15, all_cubic=True))
        contours: list[list[tuple]] = []
        for op, args in rec.value:
            if op == "moveTo":
                contours.append([(op, args)])
            elif op in ("lineTo", "curveTo", "closePath"):
                if not contours:
                    contours.append([])
                contours[-1].append((op, args))
        return tuple(tuple(c) for c in contours)


@lru_cache(maxsize=32)
def get_font(path: str) -> Font:
    return Font(path)


def _layout(font: Font, runs: list[Run], size: float):
    """Build matplotlib Path vertices/codes, y flipped (font -> screen coords)."""
    s = size / font.upem
    verts: list[tuple[float, float]] = []
    codes: list[int] = []
    x = 0.0
    for run in runs:
        for gid, xadv, xoff, yoff in run.glyphs:
            gx = x + xoff
            gy = yoff
            for contour in font._paths(gid):
                first = True
                for op, args in contour:
                    if op == "moveTo":
                        (p,) = args
                        verts.append(((gx + p[0]) * s, (gy + p[1]) * s))
                        codes.append(MplPath.MOVETO)
                        first = True
                    elif op == "lineTo":
                        (p,) = args
                        verts.append(((gx + p[0]) * s, (gy + p[1]) * s))
                        codes.append(MplPath.LINETO)
                    elif op == "curveTo":
                        for p in args:
                            verts.append(((gx + p[0]) * s, (gy + p[1]) * s))
                            codes.append(MplPath.CURVE4)
                    elif op == "closePath":
                        verts.append(verts[-1] if verts else (0, 0))
                        codes.append(MplPath.CLOSEPOLY)
            x += xadv
    return MplPath(verts, codes)


def render(
    text: str,
    font_path: str,
    size: float,
    color: str | tuple = "#FFFFFF",
    *,
    features: dict | None = None,
    stroke: float = 0.0,
    stroke_color: str | tuple = "#000000",
    tracking: float = 0.0,
    pad: int = 8,
):
    """Rasterize `text` to a tight RGBA numpy array (h, w, 4) with alpha."""
    font = get_font(font_path)
    run = font.shape(text, features)
    if tracking:
        run = Run(
            [(g[0], g[1] + tracking * font.upem, g[2], g[3]) for g in run.glyphs],
            run.advance + tracking * font.upem * len(run.glyphs),
        )
    path = _layout(font, [run], size)
    ext = path.get_extents()
    x0, y0 = ext.x0 - pad, ext.y0 - pad
    w = max(1, int(np.ceil(ext.width)) + 2 * pad)
    h = max(1, int(np.ceil(ext.height)) + 2 * pad)

    fig = Figure(figsize=(w / 100, h / 100), dpi=100)
    fig.patch.set_alpha(0.0)
    FigureCanvasAgg(fig)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(x0, x0 + w)
    ax.set_ylim(y0, y0 + h)
    ax.axis("off")
    ax.patch.set_alpha(0.0)
    def _c(c):
        if isinstance(c, tuple) and len(c) == 4 and max(c) > 1:
            return tuple(v / 255 for v in c)
        return c

    patch = PathPatch(
        path,
        facecolor=_c(color),
        edgecolor=_c(stroke_color) if stroke else "none",
        linewidth=stroke,
        joinstyle="round",
        capstyle="round",
    )
    ax.add_patch(patch)
    canvas = FigureCanvasAgg(fig)
    canvas.draw()
    arr = np.asarray(canvas.buffer_rgba()).copy()
    return arr
