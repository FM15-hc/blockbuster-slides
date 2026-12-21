"""Procedural transparent overlays for cinematic slides: clouds, mist, smoke, embers, dust,
vignette, text scrim, flare, god rays, grain.

Real cloud/smoke PNGs from the web are often "fake PNGs" (checkerboard baked in), so
these are generated instead: soft, alpha-correct, and tinted to match the deck.

CLI:
    python overlays.py --set epic --outdir assets/          # standard set for a style
    python overlays.py --kind cloud --seed 7 --tint 236,222,200 --out cloud.png
Python:
    from overlays import cloud, mist, vignette, dust, make_set
"""
from __future__ import annotations

import argparse
import os

import numpy as np
from PIL import Image


# ---------------------------------------------------------------- noise helpers
def fbm(h: int, w: int, seed: int = 0, octaves: int = 5, base: int = 3,
        stretch: float = 1.0, persistence: float = 0.5) -> np.ndarray:
    """Fractal value noise in [0, 1], shape (h, w). stretch>1 elongates horizontally."""
    rng = np.random.default_rng(seed)
    out = np.zeros((h, w), np.float32)
    amp, total = 1.0, 0.0
    for o in range(octaves):
        gy = max(2, int(base * 2 ** o))
        gx = max(2, int(gy * (w / h) / stretch))
        grid = rng.random((gy, gx)).astype(np.float32)
        layer = np.asarray(Image.fromarray(grid).resize((w, h), Image.Resampling.BICUBIC))
        out += layer * amp
        total += amp
        amp *= persistence
    out /= total
    lo, hi = np.percentile(out, 1), np.percentile(out, 99)
    return np.clip((out - lo) / (hi - lo + 1e-6), 0, 1)


def smoothstep(e0, e1, x):
    """Hermite step; e0/e1/x may be scalars or broadcastable arrays."""
    t = np.clip((x - e0) / (e1 - e0), 0, 1)
    return t * t * (3 - 2 * t)


def _box(a: np.ndarray, r: int, axis: int) -> np.ndarray:
    pad = [(0, 0), (0, 0)]
    pad[axis] = (r + 1, r)
    c = np.cumsum(np.pad(a, pad, mode="edge"), axis=axis, dtype=np.float64)
    n = a.shape[axis]
    hi = np.take(c, np.arange(2 * r + 1, 2 * r + 1 + n), axis=axis)
    lo = np.take(c, np.arange(0, n), axis=axis)
    return ((hi - lo) / (2 * r + 1)).astype(np.float32)


def _blur(a: np.ndarray, sigma: float) -> np.ndarray:
    """Approximate Gaussian blur (three box passes) on a float array."""
    r = max(1, int(round(sigma)))
    out = a.astype(np.float32)
    for _ in range(3):
        out = _box(_box(out, r, 0), r, 1)
    return out


def _rgba(rgb: np.ndarray, alpha: np.ndarray) -> Image.Image:
    arr = np.dstack([np.clip(rgb, 0, 255), np.clip(alpha * 255, 0, 255)]).astype(np.uint8)
    return Image.fromarray(arr)  # uint8 HxWx4 -> RGBA


def _trim(img: Image.Image, pad: int = 8) -> Image.Image:
    a = np.asarray(img)[:, :, 3]
    ys, xs = np.where(a > 3)
    if len(xs) == 0:
        return img
    return img.crop((max(0, xs.min() - pad), max(0, ys.min() - pad),
                     min(img.width, xs.max() + pad), min(img.height, ys.max() + pad)))


# ---------------------------------------------------------------- overlays
def cloud(seed: int = 0, w: int = 1800, h: int = 1000, tint=(236, 222, 200),
          shade=(118, 104, 92), puffs: int = 16, flat_base: bool = True) -> Image.Image:
    """A puffy, top-lit cumulus cloud with soft alpha. Tint = lit colour, shade = shadow colour."""
    rng = np.random.default_rng(seed)
    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
    dens = np.zeros((h, w), np.float32)
    base_y = h * 0.66
    for _ in range(puffs):
        u = rng.uniform(0.12, 0.88)
        dome = 1 - abs(u - 0.5) * 2                      # taller in the middle
        r = w * rng.uniform(0.05, 0.11) * (0.55 + 0.75 * dome)
        cx = u * w
        cy = base_y - r * (0.15 + 1.1 * dome * rng.uniform(0.5, 1.0))
        dens += np.exp(-((xx - cx) ** 2 + (yy - cy) ** 2) / (2 * (r * 0.62) ** 2))
    detail = fbm(h, w, seed + 101, octaves=6, base=4)
    fine = fbm(h, w, seed + 202, octaves=4, base=18)
    if flat_base:   # soft, slightly ragged flat underside, like real cumulus
        edge = base_y - h * 0.03 + (detail - 0.5) * h * 0.05
        dens *= 1 - smoothstep(edge, edge + h * 0.07, yy)
    dens = dens * (0.5 + 0.9 * detail)
    eroded = dens - 0.30 * (1 - fine)                    # wispy, broken edges
    alpha = _blur(smoothstep(0.16, 0.95, eroded), 1.5)
    # light the cloud as a height field, sun from upper-left
    hf = _blur(dens, 12) + 0.18 * detail
    gy, gx = np.gradient(hf)
    k = 70.0
    nx, ny, nz = -gx * k, -gy * k, np.ones_like(hf)
    norm = np.sqrt(nx ** 2 + ny ** 2 + nz ** 2)
    lx, ly, lz = -0.35, -0.80, 0.50
    lam = np.clip((nx * lx + ny * ly + nz * lz) / (norm * np.sqrt(lx * lx + ly * ly + lz * lz)), 0, 1)
    core = _blur(dens, 30)
    core = smoothstep(0.35, 1.0, core / (core.max() + 1e-6))
    light = np.clip(0.36 + 0.78 * lam - 0.22 * core + 0.22 * (detail - 0.5), 0, 1.05)
    # shadowed underside thins out instead of turning into a dark fringe
    alpha = alpha * (0.30 + 0.70 * smoothstep(0.25, 0.75, light))
    tint, shade = np.array(tint, np.float32), np.array(shade, np.float32)
    rgb = shade + (tint - shade) * (0.15 + 0.85 * light[..., None])
    return _trim(_rgba(rgb, alpha))


def mist(seed: int = 0, w: int = 2400, h: int = 700, tint=(225, 210, 190), strength: float = 0.75) -> Image.Image:
    """A horizontal band of drifting fog; lay it across the lower third or over a horizon."""
    yy = np.linspace(0, 1, h, dtype=np.float32)[:, None]
    band = np.exp(-((yy - 0.55) ** 2) / (2 * 0.18 ** 2))
    n = fbm(h, w, seed, octaves=6, base=2, stretch=4.0)
    alpha = band * smoothstep(0.25, 0.95, n) * strength
    xx = np.linspace(0, 1, w, dtype=np.float32)[None, :]
    alpha *= smoothstep(0.0, 0.12, xx) * smoothstep(1.0, 0.88, xx)     # soft ends
    rgb = np.broadcast_to(np.array(tint, np.float32), (h, w, 3)) * (0.85 + 0.15 * n[..., None])
    return _rgba(rgb, alpha)


def vignette(w: int = 1920, h: int = 1080, strength: float = 0.85, inner: float = 0.45) -> Image.Image:
    """Black radial edge darkening. Place full-bleed on top of the background image."""
    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
    r = np.sqrt(((xx / w - 0.5) / 0.5) ** 2 + ((yy / h - 0.5) / 0.5) ** 2) / np.sqrt(2)
    alpha = smoothstep(inner * 0.75, 1.0, r) * strength
    return _rgba(np.zeros((h, w, 3), np.float32), alpha)


def dust(seed: int = 0, w: int = 1920, h: int = 1080, count: int = 260,
         tint=(255, 214, 160), glow: bool = True) -> Image.Image:
    """Floating motes / embers. Use warm tint for embers, pale for dust, white for snow."""
    rng = np.random.default_rng(seed)
    alpha = np.zeros((h, w), np.float32)
    for _ in range(count):
        x, y = int(rng.uniform(0, w)), int(rng.uniform(0, h))
        r = rng.choice([1, 1, 1, 2, 2, 3])
        a = rng.uniform(0.25, 1.0)
        alpha[max(0, y - r):y + r, max(0, x - r):x + r] = np.maximum(alpha[max(0, y - r):y + r, max(0, x - r):x + r], a)
    if glow:
        alpha = np.clip(alpha + _blur(alpha, 6) * 2.2, 0, 1)
    alpha = _blur(alpha, 0.8)
    rgb = np.broadcast_to(np.array(tint, np.float32), (h, w, 3))
    return _rgba(rgb, alpha)


def smoke(seed: int = 0, w: int = 2400, h: int = 1100, tint=(132, 118, 106), strength: float = 0.85) -> Image.Image:
    """A billowing band of smoke: dense low, ragged and torn at the top, soft at every edge.
    Lay two copies over a battle or fire at different heights and drift them sideways at
    different speeds (parallax)."""
    yy = np.linspace(0, 1, h, dtype=np.float32)[:, None]
    xx = np.linspace(0, 1, w, dtype=np.float32)[None, :]
    n = fbm(h, w, seed, octaves=6, base=3, stretch=1.6)
    n2 = fbm(h, w, seed + 7, octaves=5, base=7)
    top = smoothstep(0.08, 0.55, yy + (n - 0.5) * 0.55)            # torn upper edge
    alpha = smoothstep(0.32, 0.92, n * 0.7 + n2 * 0.4) * top * strength
    alpha *= smoothstep(0.0, 0.12, xx) * smoothstep(1.0, 0.88, xx) * (1 - smoothstep(0.86, 1.0, yy))
    shade = (0.62 + 0.55 * n2)[..., None]                              # lit tops, darker folds
    rgb = np.array(tint, np.float32) * shade
    return _rgba(rgb, _blur(alpha, 2.0))


def scrim(w: int = 1600, h: int = 900, core: float = 0.2) -> Image.Image:
    """A soft black pool with no visible edge. Put it behind a text block, so a photo can stay
    bright everywhere else and the words still read."""
    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
    r = np.sqrt(((xx / w - 0.5) / 0.5) ** 2 + ((yy / h - 0.5) / 0.5) ** 2)
    alpha = (1 - smoothstep(core, 1.0, r)) ** 1.4
    return _rgba(np.zeros((h, w, 3), np.float32), alpha)


def flare(w: int = 2400, h: int = 360, tint=(255, 196, 130), core=(255, 246, 228)) -> Image.Image:
    """Anamorphic lens-flare streak: a thin hot core with a long horizontal falloff and a soft
    bloom. Sweep it across a title with a motion path (start and end it off-canvas)."""
    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
    x = (xx - w / 2) / (w / 2)                       # -1..1
    y = (yy - h / 2) / (h / 2)
    streak = np.exp(-(y / 0.035) ** 2) * np.exp(-np.abs(x) / 0.32)          # long thin line
    halo = np.exp(-(y / 0.16) ** 2) * np.exp(-np.abs(x) / 0.12) * 0.45      # thicker near the core
    bloom = np.exp(-((x * 5.5) ** 2 + (y * 2.4) ** 2)) * 0.9                # round hot spot
    edge = (1 - smoothstep(0.7, 1.0, np.abs(x))) * (1 - smoothstep(0.6, 1.0, np.abs(y)))  # no visible bounds
    alpha = np.clip(streak + halo + bloom, 0, 1) * edge
    heat = np.clip(bloom * 1.4 + streak * 0.5, 0, 1)[..., None]            # white-hot centre, tinted tails
    rgb = np.array(tint, np.float32) * (1 - heat) + np.array(core, np.float32) * heat
    return _rgba(rgb, alpha)


def rays(size: int = 1800, seed: int = 0, tint=(255, 226, 180), spread=(15, 75), count: int = 14,
         strength: float = 0.55) -> Image.Image:
    """God rays fanning out from the image centre (the light source). Angles in degrees,
    0 = right, 90 = down. Place the image so its centre sits where the light comes from (a top
    corner, partly off-canvas); a slow rotate or drift makes the light breathe."""
    rng = np.random.default_rng(seed)
    yy, xx = np.mgrid[0:size, 0:size].astype(np.float32)
    dx, dy = xx - size / 2, yy - size / 2
    r = np.sqrt(dx ** 2 + dy ** 2) / (size / 2)
    ang = np.degrees(np.arctan2(dy, dx))
    beams = np.zeros_like(r)
    lo, hi = spread
    for _ in range(count):
        a0 = rng.uniform(lo, hi)
        width = rng.uniform(1.0, 4.5)
        beams += np.exp(-((ang - a0) / width) ** 2) * rng.uniform(0.35, 1.0)
    cone = smoothstep(lo - 8, lo + 4, ang) * (1 - smoothstep(hi - 4, hi + 8, ang))
    falloff = np.exp(-r / 0.55) * smoothstep(0.0, 0.08, r) * (1 - smoothstep(0.55, 0.98, r))
    alpha = np.clip(beams, 0, 1) * cone * falloff * strength
    alpha = _blur(alpha, 2.0)
    rgb = np.broadcast_to(np.array(tint, np.float32), (size, size, 3))
    return _rgba(rgb, alpha)


def grain(w: int = 1920, h: int = 1080, seed: int = 0, amount: float = 0.5) -> Image.Image:
    """Film grain: fine light and dark specks on transparency. Lay full-bleed on top at ~8-15%."""
    rng = np.random.default_rng(seed)
    n = _blur(rng.normal(0, 1, (h, w)).astype(np.float32), 0.5)
    n /= n.std() + 1e-6
    alpha = np.clip(np.abs(n) * amount * 0.5, 0, 1)
    light = (n > 0).astype(np.float32)[..., None]
    rgb = np.array((255, 250, 240), np.float32) * light + np.array((10, 8, 6), np.float32) * (1 - light)
    return _rgba(rgb, alpha)


STYLE_TINTS = {   # (cloud lit, cloud shade, mist, dust)
    "epic":  ((236, 222, 200), (118, 104, 92), (225, 210, 190), (255, 214, 160)),
    "noir":  ((222, 224, 230), (96, 100, 112), (205, 210, 220), (230, 235, 245)),
    "ember": ((244, 205, 165), (120, 70, 50), (235, 170, 120), (255, 150, 70)),
    "frost": ((226, 236, 246), (110, 128, 150), (210, 225, 240), (240, 248, 255)),
}


FLARE_TINTS = {"epic": (255, 196, 130), "noir": (190, 215, 255), "ember": (255, 150, 70), "frost": (150, 205, 255)}


def make_set(style: str = "epic", outdir: str = "assets", seed: int = 1) -> dict:
    """Write the standard overlay set for a style; returns {name: path}. Skips files that exist."""
    os.makedirs(outdir, exist_ok=True)
    lit, shade, fog, mote = STYLE_TINTS.get(style, STYLE_TINTS["epic"])
    jobs = {
        "cloud_a": lambda: cloud(seed, tint=lit, shade=shade),
        "cloud_b": lambda: cloud(seed + 1, tint=lit, shade=shade, puffs=13),
        "cloud_c": lambda: cloud(seed + 2, tint=lit, shade=shade, puffs=20),
        "mist": lambda: mist(seed + 3, tint=fog),
        "vignette": lambda: vignette(),
        "dust": lambda: dust(seed + 4, tint=mote, count=200 if style != "ember" else 320),
        "flare": lambda: flare(tint=FLARE_TINTS.get(style, FLARE_TINTS["epic"])),
        "rays": lambda: rays(seed=seed + 5, tint=fog),
        "grain": lambda: grain(seed=seed + 6),
        "smoke": lambda: smoke(seed + 7, tint=tuple(int(c * 0.58) for c in fog)),
        # two screens tall, so the sparks can rise a whole frame
        "embers": lambda: dust(seed + 8, h=2160, count=150, tint=(255, 138, 58)),
        "scrim": lambda: scrim(),
    }
    paths = {}
    for name, fn in jobs.items():
        p = os.path.join(outdir, f"{style}_{name}.png")
        if not os.path.exists(p):
            fn().save(p)
        paths[name] = p
    return paths


def _rgb(s: str):
    return tuple(int(v) for v in s.split(","))


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--set", help="write the standard set for a style: epic|noir|ember|frost")
    ap.add_argument("--outdir", default="assets")
    ap.add_argument("--kind", choices=["cloud", "mist", "vignette", "dust"])
    ap.add_argument("--seed", type=int, default=0)
    ap.add_argument("--tint", type=_rgb)
    ap.add_argument("--out")
    a = ap.parse_args()
    if a.set:
        for k, v in make_set(a.set, a.outdir, max(a.seed, 1)).items():
            print(k, v)
    elif a.kind and a.out:
        kw = {"seed": a.seed} if a.kind != "vignette" else {}
        if a.tint and a.kind != "vignette":
            kw["tint"] = a.tint
        {"cloud": cloud, "mist": mist, "vignette": vignette, "dust": dust}[a.kind](**kw).save(a.out)
        print(a.out)
    else:
        ap.error("use --set STYLE or --kind KIND --out FILE")
