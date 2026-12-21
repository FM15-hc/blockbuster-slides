"""Background plates for cinematic slides.

1. grade(): colour-grade a real photo so every image in the deck shares one mood
   (warmth, saturation, contrast, crush). Use this on user/stock photos.
2. scene(): a procedural atmospheric landscape (sky, sun glow, cloud banks, layered
   ridges with haze, optional silhouettes). A *fallback* when no photos exist --
   at 25-35% opacity over black it reads as a moody matte painting.

CLI:
    python backdrop.py grade in.jpg out.jpg --warmth 0.25 --saturation 1.1
    python backdrop.py scene out.jpg --palette golden --motif temple --seed 3 [--tall]
Motifs: none, temple, ruins, columns, city, pines, castle, pyramids
Palettes: golden, dusk, night, ember, mist, dawn
"""
from __future__ import annotations

import argparse
import os
import sys

import numpy as np
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from overlays import _blur, fbm, smoothstep  # noqa: E402

PALETTES = {
    #          sky top         horizon          sun glow         far ridge        near ground      haze/fog
    "golden": ((22, 18, 26), (214, 150, 78), (255, 212, 140), (126, 98, 82), (26, 20, 18), (222, 176, 120)),
    "dusk":   ((16, 14, 34), (196, 98, 76), (255, 170, 120), (96, 70, 92), (18, 14, 24), (190, 120, 110)),
    "night":  ((4, 7, 18), (40, 62, 96), (190, 210, 240), (34, 46, 68), (6, 8, 14), (70, 92, 126)),
    "ember":  ((18, 6, 6), (182, 62, 22), (255, 150, 60), (92, 36, 24), (16, 6, 4), (200, 90, 40)),
    "mist":   ((52, 60, 64), (170, 178, 172), (236, 236, 222), (112, 122, 120), (30, 34, 34), (196, 200, 194)),
    "dawn":   ((30, 40, 70), (236, 168, 140), (255, 226, 190), (120, 110, 130), (28, 26, 36), (230, 196, 184)),
}


# ---------------------------------------------------------------- grading
def grade(src, out=None, warmth: float = 0.2, saturation: float = 1.05, contrast: float = 1.08,
          brightness: float = 0.95, crush: float = 0.04, max_side: int = 2560) -> Image.Image:
    """Warm, slightly desaturated filmic grade. warmth -1..1 (negative = cool/teal)."""
    im = Image.open(src).convert("RGB") if isinstance(src, str) else src.convert("RGB")
    if max(im.size) > max_side:
        im.thumbnail((max_side, max_side), Image.Resampling.LANCZOS)
    im = ImageEnhance.Color(im).enhance(saturation)
    im = ImageEnhance.Contrast(im).enhance(contrast)
    im = ImageEnhance.Brightness(im).enhance(brightness)
    a = np.asarray(im, np.float32) / 255
    a[..., 0] *= 1 + 0.10 * warmth
    a[..., 1] *= 1 + 0.02 * warmth
    a[..., 2] *= 1 - 0.14 * warmth
    a = np.clip((a - crush) / (1 - crush), 0, 1)                      # deepen blacks
    lum = a.mean(axis=2, keepdims=True)                               # teal shadows / warm highlights
    a += (0.03 * warmth) * (lum - 0.5) * np.array([1, 0.2, -1])
    res = Image.fromarray((np.clip(a, 0, 1) * 255).astype(np.uint8))
    if out:
        res.save(out, quality=92)
    return res


# ---------------------------------------------------------------- scene pieces
def _ridge(w: int, seed: int, base: float, amp: float, rough: float = 0.5, octaves: int = 7) -> np.ndarray:
    """1-D ridge line (y in px per column) by midpoint-style octave noise."""
    rng = np.random.default_rng(seed)
    x = np.linspace(0, 1, w)
    y = np.zeros(w)
    a, f = 1.0, 2
    for _ in range(octaves):
        pts = rng.uniform(-1, 1, f + 1)
        y += a * np.interp(x, np.linspace(0, 1, f + 1), pts)
        a *= rough
        f *= 2
    return base + amp * y / 2


def _silhouette(draw: ImageDraw.ImageDraw, motif: str, w: int, h: int, ridge: np.ndarray, rng, color):
    """Draw a motif standing on the nearest ridge (ridge[x] = ground y at column x)."""

    def ground(x0, x1):   # lowest ground point under a span, so nothing floats
        a, b = int(max(0, min(x0, x1))), int(min(w, max(x0, x1) + 1))
        return float(ridge[a:b].max()) if b > a else float(ridge[min(w - 1, a)])

    def sink(x0, x1, y):  # fill from y down to the image bottom (merges with ground)
        draw.rectangle([x0, y, x1, h], fill=color)
    g = int(np.median(ridge))

    def temple(cx, width, height):
        g = ground(cx - width / 2, cx + width / 2)
        sink(cx - width / 2, cx + width / 2, g - height * 0.06)
        col_n = 8
        step = (width * 0.86) / (col_n - 1)
        x0 = cx - width * 0.43
        col_w = step * 0.38
        top = g - height
        draw.rectangle([cx - width / 2, g - height * 0.06, cx + width / 2, g + 4], fill=color)           # stylobate
        for i in range(col_n):
            x = x0 + i * step
            draw.rectangle([x - col_w / 2, top + height * 0.28, x + col_w / 2, g], fill=color)
        draw.rectangle([cx - width * 0.47, top + height * 0.16, cx + width * 0.47, top + height * 0.30], fill=color)  # entablature
        draw.polygon([(cx - width * 0.49, top + height * 0.17), (cx + width * 0.49, top + height * 0.17), (cx, top)], fill=color)

    def columns(cx, n, height, spread, broken=False):
        for i in range(n):
            x = cx + (i - n / 2) * spread
            hh = height * (rng.uniform(0.35, 1.0) if broken else 1.0)
            cw = height * 0.075
            g = ground(x - cw, x + cw)
            sink(x - cw * 0.7, x + cw * 0.7, g - cw * 0.3)
            draw.rectangle([x - cw / 2, g - hh, x + cw / 2, g], fill=color)
            draw.rectangle([x - cw * 0.8, g - hh - cw * 0.35, x + cw * 0.8, g - hh], fill=color)

    if motif == "temple":
        temple(w * rng.uniform(0.62, 0.74), w * 0.30, h * 0.24)
    elif motif == "ruins":
        columns(w * 0.70, 6, h * 0.30, w * 0.035, broken=True)
        columns(w * 0.16, 3, h * 0.22, w * 0.03, broken=True)
        for _ in range(5):
            bx = rng.uniform(0.05, 0.95) * w
            bw = w * rng.uniform(0.02, 0.05)
            g = ground(bx, bx + bw)
            draw.rectangle([bx, g - h * 0.025, bx + bw, h], fill=color)
    elif motif == "columns":
        columns(w * 0.08, 2, h * 0.9, w * 0.06)
        columns(w * 0.94, 2, h * 0.9, w * 0.06)
    elif motif == "city":
        x = 0.0
        while x < w:
            bw = rng.uniform(0.006, 0.022) * w
            core = np.exp(-((x / w - 0.62) ** 2) / (2 * 0.12 ** 2))      # taller downtown cluster
            bh = h * (0.02 + 0.16 * core * rng.uniform(0.3, 1.0) + rng.uniform(0, 0.03))
            g = ground(x, x + bw)
            draw.rectangle([x, g - bh, x + bw, h], fill=color)
            if core > 0.5 and rng.random() < 0.15:                      # occasional spire
                draw.rectangle([x + bw * 0.45, g - bh - h * 0.05, x + bw * 0.55, g - bh], fill=color)
            x += bw + rng.uniform(0, 0.004) * w
    elif motif == "pines":
        for _ in range(60):
            px = rng.uniform(0, 1) * w
            ph = rng.uniform(0.06, 0.2) * h
            g = ground(px - ph * 0.22, px + ph * 0.22)
            draw.polygon([(px, g - ph), (px - ph * 0.22, g + 2), (px + ph * 0.22, g + 2)], fill=color)
    elif motif == "castle":
        cx, cw, chh = w * 0.66, w * 0.22, h * 0.16
        g = ground(cx - cw / 2, cx + cw / 2)
        sink(cx - cw / 2, cx + cw / 2, g)
        draw.rectangle([cx - cw / 2, g - chh, cx + cw / 2, g], fill=color)
        for tx in (cx - cw / 2, cx + cw / 2 - w * 0.03, cx - w * 0.015):
            th = chh * rng.uniform(1.5, 2.1)
            draw.rectangle([tx, g - th, tx + w * 0.03, g], fill=color)
            draw.polygon([(tx - 4, g - th), (tx + w * 0.03 + 4, g - th), (tx + w * 0.015, g - th - h * 0.06)], fill=color)
        for i in range(14):
            mx = cx - cw / 2 + i * cw / 14
            draw.rectangle([mx, g - chh - h * 0.015, mx + cw / 28, g - chh], fill=color)
    elif motif == "pyramids":
        for cx, s in ((0.62, 0.34), (0.82, 0.24), (0.30, 0.16)):
            ph = s * h
            g = ground(cx * w - ph, cx * w + ph)
            draw.polygon([(cx * w - ph * 1.05, g + 2), (cx * w + ph * 1.05, g + 2), (cx * w, g - ph)], fill=color)


def scene(out=None, palette: str = "golden", motif: str = "none", seed: int = 0,
          w: int = 2560, h: int = 1440, tall: bool = False, sun_x: float | None = None) -> Image.Image:
    """Atmospheric matte-painting plate. tall=True makes a 4:3 plate for vertical morph pans."""
    if tall:
        h = int(w * 0.75)
    rng = np.random.default_rng(seed)
    top, hor, sun, far, near, haze = (np.array(c, np.float32) for c in PALETTES[palette])
    horizon = 0.64 * h
    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)

    # sky gradient + sun glow
    t = np.clip(yy / horizon, 0, 1) ** 1.6
    img = top + (hor - top) * t[..., None]
    sx = (sun_x if sun_x is not None else rng.uniform(0.3, 0.7)) * w
    d = np.sqrt((xx - sx) ** 2 + ((yy - horizon * 0.94) * 1.6) ** 2) / w
    glow = np.exp(-d * 6.0) * 0.9 + np.exp(-d * 26) * 0.6
    img += (sun - img) * np.clip(glow, 0, 1)[..., None]

    # cloud banks lit from the sun side
    n = fbm(h, w, seed + 5, octaves=6, base=2, stretch=3.0)
    band = smoothstep(0.0, 0.35, yy / horizon) * (1 - smoothstep(0.75, 1.0, yy / horizon))
    c = smoothstep(0.45, 0.85, n) * band * 0.85
    lit = 0.35 + 0.65 * np.clip(glow * 2.2, 0, 1)
    cloud_col = top * 0.6 + (sun * 0.9 - top * 0.6) * lit[..., None]
    img += (cloud_col - img) * c[..., None]

    # layered ridges: farther = hazier and lighter (atmospheric perspective)
    layers = 4
    sil = None
    for i in range(layers):
        k = i / (layers - 1)
        col = far + (near - far) * k
        col = col + (haze - col) * (0.55 * (1 - k))
        ridge = _ridge(w, seed + 11 + i, horizon + h * (0.02 + 0.09 * k), h * (0.16 - 0.05 * k), rough=0.52)
        mask = (yy >= ridge[None, :]).astype(np.float32)
        mask = _blur(mask, 2.5 - 2 * k)
        if i == layers - 1 and motif != "none":
            # silhouettes stand on the nearest ridge and share its colour/shading (no seams)
            sil_img = Image.new("L", (w, h), 0)
            _silhouette(ImageDraw.Draw(sil_img), motif, w, h, ridge, rng, 255)
            sil = np.asarray(sil_img.filter(ImageFilter.GaussianBlur(1.2)), np.float32) / 255
            mask = np.maximum(mask, sil)
        shade = 1 - 0.25 * smoothstep(0, h * 0.25, yy - ridge[None, :])
        img = img * (1 - mask[..., None]) + (col * shade[..., None]) * mask[..., None]
        if i < layers - 1:   # mist pooled in the valley in front of each ridge
            fog = np.exp(-((yy - (ridge.mean() + h * 0.05)) ** 2) / (2 * (h * 0.03) ** 2))
            fog *= smoothstep(0.35, 0.9, fbm(h, w, seed + 40 + i, octaves=5, base=2, stretch=5))
            img += (haze - img) * (fog * 0.45)[..., None]

    if sil is not None:   # rim light: silhouettes catch a little sun on their top edges
        rim = np.clip(sil - np.roll(sil, 3, axis=0), 0, 1) * np.clip(glow * 1.6, 0, 1)
        img += (sun - img) * (rim * 0.6)[..., None]
    pil = Image.fromarray(np.clip(img, 0, 255).astype(np.uint8))

    # film grain + gentle vignette
    arr = np.asarray(pil, np.float32)
    arr += rng.normal(0, 3.2, (h, w, 1))
    r = np.sqrt(((xx / w - 0.5) / 0.5) ** 2 + ((yy / h - 0.5) / 0.5) ** 2) / np.sqrt(2)
    arr *= (1 - 0.45 * smoothstep(0.45, 1.0, r))[..., None]
    res = Image.fromarray(np.clip(arr, 0, 255).astype(np.uint8))
    if out:
        res.save(out, quality=92)
    return res


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    g = sub.add_parser("grade")
    g.add_argument("src")
    g.add_argument("out")
    g.add_argument("--warmth", type=float, default=0.2)
    g.add_argument("--saturation", type=float, default=1.05)
    g.add_argument("--contrast", type=float, default=1.08)
    g.add_argument("--brightness", type=float, default=0.95)
    s = sub.add_parser("scene")
    s.add_argument("out")
    s.add_argument("--palette", default="golden", choices=sorted(PALETTES))
    s.add_argument("--motif", default="none")
    s.add_argument("--seed", type=int, default=0)
    s.add_argument("--tall", action="store_true", help="4:3 plate for vertical morph pans")
    s.add_argument("--sun-x", type=float)
    a = ap.parse_args()
    if a.cmd == "grade":
        grade(a.src, a.out, a.warmth, a.saturation, a.contrast, a.brightness)
    else:
        scene(a.out, a.palette, a.motif, a.seed, tall=a.tall, sun_x=a.sun_x)
    print(a.out)
