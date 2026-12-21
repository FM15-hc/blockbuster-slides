"""Cinematic PowerPoint builder: python-pptx plus the raw OOXML that python-pptx lacks
(Morph / Zoom / Push transitions, picture transparency, soft edges, letter-spacing).

Typical use (from a build script in the user's project):

    import sys; sys.path.insert(0, r"<skill>/scripts")
    from cinematic import Deck
    deck = Deck(style="epic")
    deck.title_reveal("img/rome.jpg", "ROMAN\\nEMPIRE", kicker="THE", body="It emerged from ...")
    deck.chapter("img/forum.jpg", "I", "THE REPUBLIC", subtitle="509 - 27 BC")
    deck.timeline([dict(date="753 BC", title="Rome is founded", text="...", image="img/a.jpg"), ...])
    deck.save("Rome.pptx")

Every recipe returns the slides it created so you can add more shapes with the
low-level helpers (add_picture, add_text, add_dot, add_rule, set_transition, ...).
Geometry is in EMU: W x H = 12192000 x 6858000 (13.333in x 7.5in, 16:9).
"""
from __future__ import annotations

import glob
import hashlib
import os
import sys
import unicodedata
from dataclasses import dataclass, replace

from lxml import etree
from PIL import Image, ImageFilter, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from motion import CAMERA, PERSISTENT, Motion, set_advance, slide_transition, write_timing  # noqa: E402

W, H = 12192000, 6858000
IN, PT = 914400, 12700
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
NS_P15 = "http://schemas.microsoft.com/office/powerpoint/2012/main"


# =============================================================== styles
@dataclass
class Style:
    name: str = "epic"
    title_font: str = "Felix Titling"      # display caps for big titles
    heading_font: str = "Garamond"         # dates, event titles, quotes
    body_font: str = "Gill Sans MT"        # paragraphs
    text: str = "EFE4CC"                   # warm sand, never pure white
    muted: str = "B9AD98"
    bg: str = "000000"
    image_opacity: float = 0.30            # video: picture transparency 70%
    event_image_opacity: float = 0.28      # video: 75% transparency + soft edges
    overlay_opacity: float = 0.62          # video: cloud transparency ~40%
    title_tracking: float = 10.0           # pt; video: "Expanded by 10"
    body_tracking: float = 1.5
    kicker_tracking: float = 8.0
    title_max_pt: float = 118            # video: title spans ~55-65% of the width
    dust: bool = False                     # floating motes overlay on title/closing
    flare: bool = True                     # anamorphic light sweep across the title and closing
    rays: bool = True                      # god rays falling from a corner on title and closing
    scrim: float = 0.0                     # soft black pool behind text blocks (0.4-0.6 with bright photos)
    focus_pull: bool = False               # full-bleed shots open soft and pull into focus (rack focus)


STYLES = {
    "epic": Style(),
    "noir": Style("noir", "Bodoni MT", "Bodoni MT", "Segoe UI Light", "F2F2F2", "A6A6A6",
                  image_opacity=0.32, overlay_opacity=0.5),
    "ember": Style("ember", "Castellar", "Perpetua", "Gill Sans MT", "F4D9B8", "C49A6C",
                   image_opacity=0.34, overlay_opacity=0.55, title_tracking=6, dust=True),
    "frost": Style("frost", "Perpetua Titling MT", "Perpetua", "Tw Cen MT", "E6EEF5", "9FB3C4",
                   image_opacity=0.30, overlay_opacity=0.55),
}

# Fallbacks when a style font lacks glyphs (e.g. Greek, Cyrillic, accented caps).
FALLBACKS = {
    "display": ["Garamond", "Palatino Linotype", "Constantia", "Cambria"],
    "serif": ["Garamond", "Palatino Linotype", "Constantia", "Cambria", "Georgia"],
    "sans": ["Segoe UI Light", "Segoe UI", "Bahnschrift", "Calibri", "Arial"],
}
FONT_ROLE = {"Felix Titling": "display", "Perpetua Titling MT": "display", "Castellar": "display",
             "Engravers MT": "display", "Copperplate Gothic Light": "display",
             "Gill Sans MT": "sans", "Tw Cen MT": "sans", "Segoe UI Light": "sans", "Segoe UI": "sans",
             "Bahnschrift": "sans", "Calibri": "sans", "Arial": "sans"}


# =============================================================== fonts: lookup, coverage, measuring
_FONT_MAP: dict | None = None
_FONT_CACHE: dict = {}


def _font_dirs():
    home = os.path.expanduser("~")
    return [os.path.join(os.environ.get("WINDIR", "C:/Windows"), "Fonts"),
            os.path.join(os.environ.get("LOCALAPPDATA", home), "Microsoft", "Windows", "Fonts"),
            "/Library/Fonts", os.path.join(home, "Library/Fonts"), "/System/Library/Fonts",
            "/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts",
            "/usr/share/fonts", "/usr/local/share/fonts", os.path.join(home, ".fonts"),
            os.path.join(home, ".local/share/fonts")]


def font_path(family: str) -> str | None:
    """Locate a font file by family name ('Gill Sans MT', 'Segoe UI Light', ...)."""
    global _FONT_MAP
    if _FONT_MAP is None:
        _FONT_MAP = {}
        for d in _font_dirs():
            for p in glob.glob(os.path.join(d, "**", "*.[tToO][tT][fFcC]"), recursive=True):
                try:
                    fam, sty = ImageFont.truetype(p, 10).getname()
                except Exception:
                    continue
                fam, sty = (fam or "").lower(), (sty or "").lower()
                full = f"{fam} {sty}"
                if sty in ("regular", "normal", "roman", "book") or fam not in _FONT_MAP:
                    _FONT_MAP[fam] = p
                _FONT_MAP.setdefault(full, p)
    return _FONT_MAP.get(family.lower())


def _font(family: str, px: int = 200):
    key = (family, px)
    if key not in _FONT_CACHE:
        p = font_path(family)
        _FONT_CACHE[key] = ImageFont.truetype(p, px) if p else None
    return _FONT_CACHE[key]


def covers(family: str, text: str) -> bool:
    """True if the font has glyphs for every non-space character (unknown font: assume yes)."""
    if all(ord(c) < 128 for c in text):
        return True
    f = _font(family, 40)
    if f is None:
        return True
    nd = f.getmask("\U0010FFFD")
    nd = (nd.size, bytes(nd))
    for c in set(text):
        if c.isspace() or ord(c) < 128:
            continue
        m = f.getmask(c)
        if (m.size, bytes(m)) == nd:
            return False
    return True


def pick_font(family: str, text: str) -> str:
    """The family itself if it covers the text, otherwise the first fallback that does."""
    if covers(family, text):
        return family
    for alt in FALLBACKS[FONT_ROLE.get(family, "serif")]:
        if font_path(alt) and covers(alt, text):
            return alt
    return family


def measure(text: str, family: str, size_pt: float, tracking_pt: float = 0.0) -> float:
    """Advance width of one line in points (estimate if the font file is unavailable)."""
    f = _font(family)
    if f is None:
        return len(text) * size_pt * 0.62 + tracking_pt * max(0, len(text) - 1)
    return f.getlength(text) / 200 * size_pt + tracking_pt * max(0, len(text) - 1)


def wrap(text: str, family: str, size_pt: float, width_pt: float, tracking_pt: float = 0.0) -> list[str]:
    lines = []
    for para in text.split("\n"):
        cur = ""
        for word in para.split():
            trial = f"{cur} {word}".strip()
            if cur and measure(trial, family, size_pt, tracking_pt) > width_pt:
                lines.append(cur)
                cur = word
            else:
                cur = trial
        lines.append(cur)
    return lines


_GREEK_ACCENTS = {"̀", "́", "͂", "̓", "̔", "ͅ"}  # tonos/varia, perispomeni, breathings, iota sub.


def caps_text(text: str) -> str:
    """Upper-case text the way typesetters do it. Greek capitals drop their accents
    (ά -> Α, ή -> Η) and an unaccented ι/υ after an accented vowel gets a dialytika
    (Μάιος -> ΜΑΪΟΣ). Other scripts keep their accents (Café -> CAFÉ)."""
    out, prev_greek_accented = [], False
    for ch in text:
        base = unicodedata.normalize("NFD", ch)
        is_greek = "Ͱ" <= base[0] <= "Ͽ" or "ἀ" <= ch <= "῿"
        if is_greek:
            marks = [m for m in base[1:] if m not in _GREEK_ACCENTS]
            accented = len(marks) < len(base) - 1
            letter = unicodedata.normalize("NFC", base[0] + "".join(marks)).upper()
            if prev_greek_accented and base[0] in "ιυ" and len(base) == 1:
                letter = {"ι": "Ϊ", "υ": "Ϋ"}[base[0]]
            prev_greek_accented = accented and base[0] in "αεηου"
            out.append(letter)
        else:
            prev_greek_accented = False
            out.append(ch.upper())
    return "".join(out)


def fit_size(text: str, family: str, width_emu: int, max_pt: float, min_pt: float = 10,
             tracking_pt: float = 0.0, caps: bool = False) -> float:
    """Largest size (pt) at which every explicit line of text fits the width."""
    t = caps_text(text) if caps else text
    width_pt = width_emu / PT
    size = max_pt
    while size > min_pt:
        if all(measure(line, family, size, tracking_pt) <= width_pt for line in t.split("\n")):
            return size
        size -= 2
    return min_pt


def text_height(text, family, size_pt, width_emu, tracking_pt=0.0, line_spacing=1.0, caps=False) -> int:
    """PowerPoint sets a line at 1.2 x the size x the spacing, whatever the font's own metrics."""
    t = caps_text(text) if caps else text
    n = len(wrap(t, family, size_pt, width_emu / PT, tracking_pt))
    return int(n * size_pt * 1.2 * line_spacing * PT)


def balance(text: str, family: str, size_pt: float, width_pt: float, tracking_pt: float = 0.0) -> str:
    """The text with '\\n' where its lines even out (CSS text-wrap: balance): the narrowest width
    that keeps the greedy number of lines, so no line is left with a lone word. A ' · ' stays
    with the word before it. Pass the result to add_text (a '\\n' starts a paragraph there); in
    run text of your own write <a:br/> instead, since python-pptx does not turn '\\n' into one."""
    toks: list[str] = []
    for word in " ".join(text.split()).split(" "):
        if word == "·" and toks:
            toks[-1] += " ·"
        else:
            toks.append(word)

    def greedy(width):
        lines, cur = [], ""
        for t in toks:
            trial = f"{cur} {t}" if cur else t
            if cur and measure(trial, family, size_pt, tracking_pt) > width:
                lines.append(cur)
                cur = t
            else:
                cur = trial
        return lines + [cur]

    n = len(greedy(width_pt))
    if n < 2:
        return text
    lo, hi = 0.0, float(width_pt)
    for _ in range(32):
        mid = (lo + hi) / 2
        lo, hi = (lo, mid) if len(greedy(mid)) <= n else (mid, hi)
    return "\n".join(greedy(hi))


# =============================================================== low-level shape helpers
def set_background(slide, hex_color: str = "000000"):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string(hex_color)


def _name(shape, name):
    if name:
        shape.name = name if name.startswith("!!") else "!!" + name   # '!!' = forced Morph pairing


def _effect_lst(sppr):
    eff = sppr.find(qn("a:effectLst"))
    if eff is None:
        eff = etree.SubElement(sppr, qn("a:effectLst"))
        for tag in ("a:scene3d", "a:sp3d", "a:extLst"):     # keep schema order
            nxt = sppr.find(qn(tag))
            if nxt is not None:
                nxt.addprevious(eff)
                break
    return eff


def set_soft_edge(shape, radius_pt: float):
    if radius_pt > 0:
        e = _effect_lst(shape._element.spPr)
        etree.SubElement(e, qn("a:softEdge")).set("rad", str(int(radius_pt * PT)))


def set_picture_opacity(pic, opacity: float):
    if opacity < 1:
        blip = pic._element.find(".//" + qn("a:blip"))
        amf = etree.Element(qn("a:alphaModFix"))
        amf.set("amt", str(int(max(0, min(1, opacity)) * 100000)))
        blip.insert(0, amf)


def add_picture(slide, path, x, y, w, h, *, name=None, opacity=1.0, soft_edge=0.0,
                focus=(0.5, 0.5), fit="cover"):
    """Picture filling the box. fit='cover' crops (no stretching); focus = point to keep centred."""
    pic = slide.shapes.add_picture(path, Emu(int(x)), Emu(int(y)), Emu(int(w)), Emu(int(h)))
    if fit == "cover":
        with Image.open(path) as im:
            iw, ih = im.size
        ir, br = iw / ih, w / h
        if abs(ir - br) > 1e-3:
            if ir > br:
                ex = 1 - br / ir
                pic.crop_left, pic.crop_right = ex * focus[0], ex * (1 - focus[0])
            else:
                ex = 1 - ir / br
                pic.crop_top, pic.crop_bottom = ex * focus[1], ex * (1 - focus[1])
    set_picture_opacity(pic, opacity)
    set_soft_edge(pic, soft_edge)
    _name(pic, name)
    return pic


def add_text(slide, text, x, y, w, h=None, *, font, size, color="EFE4CC", tracking=0.0,
             align="center", anchor="top", bold=False, italic=False, caps=False,
             line_spacing=1.0, opacity=1.0, name=None, auto_font=True):
    """Text box with letter-spacing (pt), caps, opacity. Picks a fallback font if glyphs are missing."""
    if auto_font:
        font = pick_font(font, text)
    if h is None:
        h = text_height(text, font, size, w, tracking, line_spacing, caps) + int(size * 0.3 * PT)
    tb = slide.shapes.add_textbox(Emu(int(x)), Emu(int(y)), Emu(int(w)), Emu(int(h)))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}[anchor]
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"center": PP_ALIGN.CENTER, "left": PP_ALIGN.LEFT, "right": PP_ALIGN.RIGHT,
                       "justify": PP_ALIGN.JUSTIFY}[align]
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = caps_text(line) if caps else line   # real capitals: correct Greek, robust everywhere
        f = r.font
        f.name, f.size, f.bold, f.italic = font, Pt(size), bold, italic
        f.color.rgb = RGBColor.from_string(color)
        rpr = r._r.get_or_add_rPr()
        if tracking:
            rpr.set("spc", str(int(round(tracking * 100))))
        if caps:
            rpr.set("cap", "all")
        if opacity < 1:
            clr = rpr.find(".//" + qn("a:srgbClr"))
            etree.SubElement(clr, qn("a:alpha")).set("val", str(int(opacity * 100000)))
    _name(tb, name)
    return tb


def _plain_shape(slide, kind, x, y, w, h, color, opacity, name):
    shp = slide.shapes.add_shape(kind, Emu(int(x)), Emu(int(y)), Emu(int(w)), Emu(int(h)))
    st = shp._element.find(qn("p:style"))
    if st is not None:                       # drop theme style (avoids default shadow/outline)
        shp._element.remove(st)
    shp.fill.solid()
    shp.fill.fore_color.rgb = RGBColor.from_string(color)
    if opacity < 1:
        clr = shp._element.spPr.find(".//" + qn("a:srgbClr"))
        etree.SubElement(clr, qn("a:alpha")).set("val", str(int(opacity * 100000)))
    shp.line.fill.background()
    _name(shp, name)
    return shp


def add_dot(slide, cx, cy, d=int(0.16 * IN), color="FFFFFF", opacity=1.0, name=None):
    return _plain_shape(slide, MSO_SHAPE.OVAL, cx - d / 2, cy - d / 2, d, d, color, opacity, name)


def add_rule(slide, x, y, w, thickness_pt=1.0, color="FFFFFF", opacity=1.0, name=None):
    """Hairline as a thin rectangle (morphs more reliably than connectors)."""
    t = thickness_pt * PT
    return _plain_shape(slide, MSO_SHAPE.RECTANGLE, x, y - t / 2, w, t, color, opacity, name)


P15_TRANSITIONS = {"page": "pageCurlDouble", "page_single": "pageCurlSingle", "curtains": "curtains",
                   "peel": "peelOff", "fall": "fallOver", "drape": "drape", "wind": "wind", "prestige": "prestige"}


def set_transition(slide, kind="morph", duration=None, direction="l"):
    """kind: morph | fade | fade_black | zoom | push | none, or a PowerPoint 2013 preset:
    page (double page curl: a book opening), page_single, curtains, peel, fall, drape, wind, prestige.
    push direction: l = new slide enters from the right."""
    sld = slide._element
    for el in list(sld):
        if el.tag in (qn("p:transition"), f"{{{NS_MC}}}AlternateContent"):
            sld.remove(el)
    if kind == "none":
        return
    dur = int((duration if duration is not None else {"morph": 2.0, "zoom": 1.0, "push": 1.0}.get(kind, 1.2)) * 1000)
    if kind in P15_TRANSITIONS:
        inner = f'<p15:prstTrans prst="{P15_TRANSITIONS[kind]}"/>'
    else:
        inner = {"morph": '<p159:morph option="byObject"/>', "fade": "<p:fade/>", "fade_black": '<p:fade thruBlk="1"/>',
                 "zoom": '<p:zoom dir="in"/>', "push": f'<p:push dir="{direction}"/>'}[kind]
    fallback = "<p:fade/>" if (kind == "morph" or kind in P15_TRANSITIONS) else inner
    if kind == "morph":
        choice = f'<mc:Choice xmlns:p159="{NS_P159}" xmlns:p14="{NS_P14}" Requires="p159">'
    elif kind in P15_TRANSITIONS:
        choice = f'<mc:Choice xmlns:p15="{NS_P15}" xmlns:p14="{NS_P14}" Requires="p15">'
    else:
        choice = f'<mc:Choice xmlns:p14="{NS_P14}" Requires="p14">'
    xml = (f'<mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}">{choice}'
           f'<p:transition spd="slow" p14:dur="{dur}">{inner}</p:transition></mc:Choice>'
           f'<mc:Fallback><p:transition spd="slow">{fallback}</p:transition></mc:Fallback></mc:AlternateContent>')
    el = etree.fromstring(xml)
    anchor = sld.find(qn("p:clrMapOvr"))
    if anchor is None:
        anchor = sld.find(qn("p:cSld"))
    anchor.addnext(el)


def set_notes(slide, notes: str | None):
    if notes:
        slide.notes_slide.notes_text_frame.text = notes


# =============================================================== the deck + recipes
ENTRANCES = {"fade", "rise", "settle", "fly_in", "wipe"}
LETTERBOX = 2.39                       # cinemascope aspect for the optional black bars


class Deck:
    """A 16:9 black deck with cinematic recipes.

    motion    choreographed auto-playing animations on every recipe (Ken Burns camera drift,
              settling titles, drawing rules, word-by-word quotes). False = static slides.
    letterbox black 2.39:1 cinema bars on every slide (they slide in on the first slide).
    grain     film-grain overlay opacity (0 = off, 0.06-0.12 is subtle).
    autoplay  movie mode: every slide advances by itself once its animations and a reading
              pause are over, so Slide Show (or render.py --film) plays the deck like a film.
    pace      multiplies the reading pause in autoplay (1.3 = slower).
    Overlays (clouds, mist, vignette, dust, flare, rays, grain) are generated once into
    assets_dir; images are downscaled/cached into assets_dir/_img."""

    def __init__(self, style="epic", assets_dir="cinematic_assets", *, motion=True, letterbox=False,
                 grain=0.0, autoplay=False, pace=1.0, **style_overrides):
        base = STYLES[style] if isinstance(style, str) else style
        self.style = replace(base, **style_overrides) if style_overrides else base
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Emu(W), Emu(H)
        self._layout = self.prs.slide_layouts[6]
        self.assets_dir = assets_dir
        self._overlays = None
        self.motion, self.letterbox, self.grain = motion, letterbox, grain
        self.autoplay, self.pace = autoplay, pace
        self._fx: dict[int, Motion] = {}
        self._hold: dict[int, float] = {}

    # ---------- plumbing
    def new_slide(self, notes=None, transition=None, duration=None):
        s = self.prs.slides.add_slide(self._layout)
        set_background(s, self.style.bg)
        set_notes(s, notes)
        if transition:
            set_transition(s, transition, duration)
        return s

    def anim(self, slide) -> Motion:
        """The Motion (effect list) of a slide; add effects to it before save()."""
        return self._fx.setdefault(slide.slide_id, Motion())

    def hold(self, slide, seconds: float):
        """Autoplay: how long the slide stays after its animations end (overrides the estimate)."""
        self._hold[slide.slide_id] = seconds

    def overlay(self, kind: str) -> str:
        if self._overlays is None:
            from overlays import make_set
            self._overlays = make_set(self.style.name if self.style.name in ("epic", "noir", "ember", "frost") else "epic",
                                      self.assets_dir)
        return self._overlays[kind]

    def img(self, path: str, max_side: int = 2400) -> str:
        """Downscale large photos and convert odd formats so the .pptx stays small."""
        with Image.open(path) as im:
            ok = im.format in ("JPEG", "PNG") and max(im.size) <= max_side
            if ok:
                return path
            key = hashlib.md5(f"{os.path.abspath(path)}{os.path.getmtime(path)}".encode()).hexdigest()[:10]
            d = os.path.join(self.assets_dir, "_img")
            os.makedirs(d, exist_ok=True)
            alpha = im.mode in ("RGBA", "LA", "P")
            out = os.path.join(d, f"{key}.{'png' if alpha else 'jpg'}")
            if not os.path.exists(out):
                im2 = im.convert("RGBA" if alpha else "RGB")
                im2.thumbnail((max_side, max_side), Image.Resampling.LANCZOS)
                if alpha:
                    im2.save(out)
                else:
                    im2.save(out, quality=90)
            return out

    def _cloud(self, slide, kind, x, y, w, name, opacity=None):
        p = self.overlay(kind)
        with Image.open(p) as im:
            h = w * im.height / im.width
        return add_picture(slide, p, x, y, w, h, name=name, fit="stretch",
                           opacity=self.style.overlay_opacity if opacity is None else opacity)

    def _vignette(self, slide, name="vignette"):
        return add_picture(slide, self.overlay("vignette"), 0, 0, W, H, name=name, fit="stretch")

    def _rays(self, slide, corner="left", name="rays", opacity=0.55):
        """God rays from a top corner. Returns the picture (or None if the style has none)."""
        if not self.style.rays:
            return None
        size = W * 1.5
        cx = W * (0.08 if corner == "left" else 0.92)
        p = add_picture(slide, self.overlay("rays"), cx - size / 2, -H * 0.12 - size / 2, size, size,
                        name=name, fit="stretch", opacity=opacity)
        if corner == "right":
            p._element.spPr.find(qn("a:xfrm")).set("flipH", "1")
        return p

    def _flare(self, slide, cy, name="flare", opacity=0.9):
        """Flare streak parked off-canvas left at height cy; sweep it with Motion.path(dx=2.75)."""
        if not self.style.flare:
            return None
        fw = W * 1.4
        fh = fw * 360 / 2400
        return add_picture(slide, self.overlay("flare"), -W * 1.5, cy - fh / 2, fw, fh, name=name,
                           fit="stretch", opacity=opacity)

    def _kb(self, slide, pic, scale=1.07, dur=18.0, drift=(0.0, 0.0), at=0.0):
        """Ken Burns on a picture, with the drift clamped so no edge is ever exposed."""
        if pic is None:
            return
        lim = (scale - 1) / 2 * 0.85
        w_frac, h_frac = pic.width / W, pic.height / H
        dx = max(-lim * w_frac, min(lim * w_frac, drift[0]))
        dy = max(-lim * h_frac, min(lim * h_frac, drift[1]))
        self.anim(slide).ken_burns(pic, at=at, dur=dur, scale=scale, drift=(dx, dy))

    def _kb_to(self, slide, pic, scale=1.07, dur=18.0, drift=(0.0, 0.0), at=0.0):
        """The same clamped Ken Burns as _kb(), but the picture is moved to where the move ENDS and
        grows into place from there (Motion.ken_burns_to). Use it on a picture that a Morph slide
        carries away (reel.py): Morph starts paired shapes from their static geometry, so this one
        leaves from exactly where the audience sees it. Call it after any twin (focus pull) has
        copied the picture's original geometry."""
        if pic is None:
            return
        lim = (scale - 1) / 2 * 0.85
        w_frac, h_frac = pic.width / W, pic.height / H
        dx = max(-lim * w_frac, min(lim * w_frac, drift[0]))
        dy = max(-lim * h_frac, min(lim * h_frac, drift[1]))
        cx, cy = pic.left + pic.width / 2 + dx * W, pic.top + pic.height / 2 + dy * H
        w, h = pic.width * scale, pic.height * scale
        pic.left, pic.top = Emu(int(round(cx - w / 2))), Emu(int(round(cy - h / 2)))
        pic.width, pic.height = Emu(int(round(w))), Emu(int(round(h)))
        self.anim(slide).ken_burns_to(pic, at=at, dur=dur, scale=scale, drift=(dx, dy))

    def _scrim(self, slide, cx, cy, w, h, name, opacity=None):
        """Soft black pool behind a text block (Style.scrim > 0): the photo can stay bright
        everywhere else and the words still read. Returns None when scrims are off."""
        op = self.style.scrim if opacity is None else opacity
        if op <= 0:
            return None
        return add_picture(slide, self.overlay("scrim"), cx - w / 2, cy - h / 2, w, h, name=name,
                           fit="stretch", opacity=op)

    def _soft_copy(self, path, opacity):
        """Blurred copy of a photo, pre-darkened to look like the photo at `opacity` over black."""
        key = hashlib.md5(f"{os.path.abspath(path)}{os.path.getmtime(path)}{opacity:.3f}".encode()).hexdigest()[:10]
        d = os.path.join(self.assets_dir, "_img")
        os.makedirs(d, exist_ok=True)
        out = os.path.join(d, f"soft_{key}.jpg")
        if not os.path.exists(out):
            with Image.open(path) as im:
                im = im.convert("RGB")
                im.thumbnail((1600, 1600), Image.Resampling.LANCZOS)
                im = im.filter(ImageFilter.GaussianBlur(max(im.size) / 120))
                im = im.point(lambda v: int(v * opacity))
                im.save(out, quality=88)
        return out

    def _focus_pull(self, slide, bg, path, opacity, at=0.0, dur=2.6):
        """Rack focus: a blurred twin sits on the photo and dissolves away, so the shot opens soft
        and pulls sharp. save() removes it when a Morph slide follows (Morph would bring it back)."""
        if not (self.style.focus_pull and self.motion):
            return None
        soft = slide.shapes.add_picture(self._soft_copy(path, opacity), bg.left, bg.top, bg.width, bg.height)
        soft.crop_left, soft.crop_right = bg.crop_left, bg.crop_right
        soft.crop_top, soft.crop_bottom = bg.crop_top, bg.crop_bottom
        _name(soft, bg.name.lstrip("!") + "_focus")
        bg._element.addnext(soft._element)                 # right above the photo
        self.anim(slide).fade_out(soft, at=at, dur=dur)
        return soft

    def atmosphere(self, slide, kinds, above=None, strength=1.0, dur=22.0):
        """Moving air between the photo and the words. kinds: one or a list of
        'smoke'  two torn smoke banks drifting opposite ways (parallax)
        'embers' sparks rising through the frame, a near and a far layer
        'dust'   motes floating in the light
        'mist'   low fog rolling across the lower third
        'haze'   a pale band at the horizon
        Layers go right above `above` (the photo); without it, on top. Names are unique per slide,
        so Morph never pairs them."""
        if not kinds:
            return []
        kinds = [kinds] if isinstance(kinds, str) else list(kinds)
        m = self.anim(slide)
        tag = f"atmo{slide.slide_id}"
        made = []

        def layer(kind, x, y, w, h, op, dx, dy, j, flip=False):
            p = add_picture(slide, self.overlay(kind if kind != "haze" else "mist"), x, y, w, h,
                            name=f"{tag}_{kind}{j}", fit="stretch", opacity=min(1.0, op * strength))
            if flip:
                p._element.spPr.find(qn("a:xfrm")).set("flipH", "1")
            m.drift(p, dx=dx, dy=dy, dur=dur)
            made.append(p)

        for kind in kinds:
            if kind == "smoke":
                layer("smoke", -W * 0.35, H * 0.28, W * 1.7, H * 0.85, 0.70, 0.10, 0.0, 0)
                layer("smoke", -W * 0.20, H * 0.52, W * 1.5, H * 0.75, 0.55, -0.14, -0.02, 1, flip=True)
            elif kind == "embers":
                layer("embers", 0, 0, W, H * 2, 0.95, 0.03, -0.85, 0)
                layer("embers", -W * 0.15, -H * 0.3, W * 1.3, H * 2.6, 0.70, -0.05, -1.25, 1, flip=True)
            elif kind == "dust":
                layer("dust", -W * 0.05, -H * 0.05, W * 1.1, H * 1.1, 0.55, 0.025, -0.035, 0)
            elif kind == "mist":
                layer("mist", -W * 0.15, H * 0.58, W * 1.3, H * 0.45, 0.42, -0.06, 0.0, 0)
            elif kind == "haze":
                layer("haze", -W * 0.2, H * 0.20, W * 1.4, H * 0.50, 0.22, 0.04, 0.0, 0)
            else:
                raise ValueError(f"unknown atmosphere {kind!r}")
        if above is not None:
            anchor = above._element
            for p in made:
                anchor.addnext(p._element)
                anchor = p._element
        return made

    def _backdrop(self, s, image, name, opacity, *, focus=(0.5, 0.5), camera=None,
                  default_camera=(1.07, 0.0, 0.0), dur=18.0, atmosphere=None, focus_pull=True, vignette=True):
        """Full-bleed photo with its camera move, optional rack focus, atmosphere and vignette.
        camera = (scale, dx, dy): how far the shot pushes in and which way it drifts (fractions of
        the slide; +dx moves the photo right, +dy moves it down = the camera tilts up)."""
        path = self.img(image)
        bg = add_picture(s, path, 0, 0, W, H, name=name, opacity=opacity, focus=focus)
        soft = self._focus_pull(s, bg, path, opacity) if focus_pull else None
        sc, dx, dy = camera or default_camera
        self._kb(s, bg, scale=sc, dur=dur, drift=(dx, dy))
        if soft is not None:
            self._kb(s, soft, scale=sc, dur=dur, drift=(dx, dy))
        self.atmosphere(s, atmosphere, above=soft if soft is not None else bg)
        if vignette:
            self._vignette(s)
        return bg

    def _cinema_layers(self, slide, first):
        """Letterbox bars and grain, on top of everything; identical names so Morph holds them still."""
        m = self.anim(slide)
        if self.grain:
            add_picture(slide, self.overlay("grain"), 0, 0, W, H, name="grain", fit="stretch", opacity=self.grain)
        if self.letterbox:
            bar = int((H - W / LETTERBOX) / 2)
            top = _plain_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, W, bar, "000000", 1.0, "lb_top")
            bot = _plain_shape(slide, MSO_SHAPE.RECTANGLE, 0, H - bar, W, bar, "000000", 1.0, "lb_bot")
            if first:
                m.fly_in(top, at=0.0, dur=2.2, side="top")
                m.fly_in(bot, at=0.0, dur=2.2, side="bottom")

    def _reading_time(self, slide) -> float:
        words = 0
        for sh in slide.shapes:
            if sh.has_text_frame and 0 <= sh.left < W and 0 <= sh.top < H:
                words += len(sh.text_frame.text.split())
        return max(2.5, 1.2 + words * 0.32) * self.pace

    def save(self, path: str):
        slides = list(self.prs.slides)
        for i, s in enumerate(slides):
            self._cinema_layers(s, first=(i == 0))
        for i, s in enumerate(slides):
            m = self._fx.get(s.slide_id, Motion())
            kind_here = slide_transition(s)[0]
            nxt = slides[i + 1] if i + 1 < len(slides) else None
            next_morph = nxt is not None and slide_transition(nxt)[0] == "morph"
            next_names = {sh.name for sh in nxt.shapes} if next_morph else set()
            prev_names = {sh.name for sh in slides[i - 1].shapes} if (kind_here == "morph" and i > 0) else set()
            if next_morph:            # Morph starts from the static slide, where the soft twin is still on
                soft = [sh._element for sh in s.shapes if sh.name.endswith("_focus")]
                for el in soft:
                    el.getparent().remove(el)
                m.effects = [e for e in m.effects if not any(e.shape._element is el for el in soft)]
            keep = []
            for e in m.effects:
                if e.kind in PERSISTENT and e.name in next_names:
                    continue          # Morph would snap it back to its start position
                if e.kind in ENTRANCES and e.name in prev_names:
                    continue          # Morph already carries it in; an entrance would hide it first
                keep.append(e)
            if self.autoplay:
                end = max([e.span() for e in keep if e.kind not in CAMERA], default=0.0) if self.motion else 0.0
                length = end + self._hold.get(s.slide_id, self._reading_time(s))
                # PowerPoint waits for running animations before auto-advancing, so camera moves
                # must end with the slide; shorter shots get a proportionally gentler move.
                for e in keep:
                    if e.kind in CAMERA and e.at + e.dur > length:
                        k = max(0.45, min(1.0, (length - e.at) / e.dur))
                        e.dur = max(1.0, length - e.at)
                        if e.kind in ("ken_burns", "ken_burns_to"):   # _to still ends at its static geometry
                            e.opts["scale"] = 1 + (e.opts.get("scale", 1.07) - 1) * k
                            dx, dy = e.opts.get("drift", (0.0, 0.0))
                            e.opts["drift"] = (dx * k, dy * k)
                        else:
                            e.opts["dx"], e.opts["dy"] = e.opts.get("dx", 0.0) * k, e.opts.get("dy", 0.0) * k
                set_advance(s, length)
            if self.motion:
                write_timing(s, keep)
        os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
        self.prs.save(path)
        return path

    # ---------- recipe 1: the title reveal (video 0:11-4:29)
    def title_reveal(self, image, title, kicker=None, body=None, notes=(None, None),
                     clouds=True, focus=(0.5, 0.5), first=True):
        """Two slides. Slide A: dim photo (top 3/4 showing), big tracked title, clouds in corners;
        the kicker fades in, the title settles, god rays glow and a flare sweeps across.
        Slide B (Morph 2s): camera tilts down -- photo pans up, title and clouds fly up and out at
        different speeds (parallax) while the body paragraph rises in from below the slide.
        Pass body=None for a single title slide."""
        st = self.style
        tall_h = int(H * 4 / 3)
        image = self.img(image)
        tsize = fit_size(title, pick_font(st.title_font, title), int(W * 0.70), st.title_max_pt,
                         tracking_pt=st.title_tracking, caps=True)
        tfont = pick_font(st.title_font, title)
        n_lines = len(title.split("\n"))
        title_h = int(n_lines * tsize * 1.02 * PT)
        ksize = max(22, round(tsize * 0.30))
        kick_h = int(ksize * 1.3 * PT) if kicker else 0
        gap = int(tsize * 0.10 * PT)
        block = kick_h + gap + title_h
        top = int(H * 0.49 - block / 2)

        bsize = 16
        bw = int(W * 0.62)
        body_h = 0
        if body:
            bfont = pick_font(st.body_font, body)
            while bsize > 12 and text_height(body, bfont, bsize, bw, st.body_tracking, 1.45, True) > H * 0.5:
                bsize -= 1
            body_h = text_height(body, bfont, bsize, bw, st.body_tracking, 1.45, True)

        def build(s, phase):
            up = phase == "B"
            sh = {"bg": add_picture(s, image, 0, -(tall_h - H) if up else 0, W, tall_h, name="bg",
                                    opacity=st.image_opacity, focus=focus)}
            if st.dust:
                sh["dust"] = add_picture(s, self.overlay("dust"), 0, -H * 0.35 if up else 0, W, H, name="dust",
                                         fit="stretch", opacity=0.8)
            if not up:
                sh["rays"] = self._rays(s, "left")
            ty = top + kick_h + gap
            box_h = title_h + int(tsize * 0.4 * PT)
            ty_up = -box_h - H * 0.06                       # title leaves through the top edge
            if not up:
                sh["flare"] = self._flare(s, ty + title_h * 0.5)
            sh["title_scrim"] = self._scrim(s, W / 2, (ty_up if up else ty) + title_h * 0.45, W * 0.95,
                                            title_h + kick_h + H * 0.45, "title_scrim")
            if body:                                        # rides in with the paragraph
                sh["body_scrim"] = self._scrim(s, W / 2, (H / 2) if up else (H * 1.12 + body_h / 2), bw * 1.45,
                                               body_h + H * 0.42, "body_scrim")
            if kicker:                                      # kicker drifts further: the lines separate
                sh["kicker"] = add_text(s, kicker, W * 0.1, (ty_up - kick_h - H * 0.22) if up else top, W * 0.8,
                                        kick_h, font=st.title_font, size=ksize, color=st.text,
                                        tracking=st.title_tracking, caps=True, name="kicker")
            sh["title"] = add_text(s, title, W * 0.05, ty_up if up else ty, W * 0.9, box_h,
                                   font=tfont, size=tsize, color=st.text, tracking=st.title_tracking, caps=True,
                                   line_spacing=0.86, name="title")
            if clouds:      # foreground moves furthest (parallax)
                sh["cloud_a"] = self._cloud(s, "cloud_a", W * (0.74 if up else 0.60), -H * (1.05 if up else 0.08),
                                            W * 0.50, "cloud_a")
                sh["cloud_b"] = self._cloud(s, "cloud_b", -W * (0.30 if up else 0.14), H * (-0.62 if up else 0.62),
                                            W * 0.58, "cloud_b")
            if body:
                sh["body"] = add_text(s, body, (W - bw) / 2, ((H - body_h) / 2) if up else H * 1.12, bw,
                                      body_h + PT * 20, font=st.body_font, size=bsize, color=st.text,
                                      tracking=st.body_tracking, caps=True, line_spacing=1.45, name="title_body")
            self._vignette(s)
            return sh

        a = self.new_slide(notes[0] if isinstance(notes, tuple) else notes,
                           transition="fade_black" if first else "fade", duration=1.5)
        sa = build(a, "A")
        m = self.anim(a)
        m.fade(sa.get("title_scrim"), at=0.0, dur=1.0)
        m.fade(sa.get("rays"), at=0.3, dur=3.5)
        m.fade(sa.get("kicker"), at=0.8, dur=1.8)
        m.settle(sa["title"], at=1.1, dur=3.0, scale=1.07)
        m.path(sa.get("flare"), dx=2.75, at=1.5, dur=4.6, ease=False)
        self._kb(a, sa["bg"], scale=1.06, dur=20, drift=(0, -0.01))   # dropped if Morph follows
        if not body:
            return [a]
        b = self.new_slide(notes[1] if isinstance(notes, tuple) else None, transition="morph", duration=2.0)
        sb = build(b, "B")
        self._kb(b, sb["bg"], scale=1.05, dur=22, drift=(0, -0.008))
        return [a, b]

    # ---------- recipe 2: chapter divider (Zoom transition between sections)
    def chapter(self, image, numeral, title, subtitle=None, kicker=None, transition="zoom", notes=None, focus=(0.5, 0.5),
                camera=None, atmosphere=None, duration=None):
        """Section opener: photo (opens soft and pulls focus if Style.focus_pull), drifting mist,
        faint god rays, the title settling while a light streak sweeps across it.
        camera=(scale, dx, dy) sets the shot's move; atmosphere adds smoke/embers/dust/mist/haze."""
        st = self.style
        s = self.new_slide(notes, transition=transition, duration=duration)
        m = self.anim(s)
        if image:
            self._backdrop(s, image, "chapter_bg", st.image_opacity, focus=focus, camera=camera,
                           default_camera=(1.08, 0.012, 0.0), dur=16, atmosphere=atmosphere, vignette=False)
        mist = add_picture(s, self.overlay("mist"), -W * 0.1, H * 0.62, W * 1.2, H * 0.42, name="chapter_mist",
                           fit="stretch", opacity=0.45)
        m.drift(mist, dx=-0.05, dur=24)
        self._vignette(s)
        m.fade(self._rays(s, "left", name="chapter_rays", opacity=0.30), at=0.5, dur=3.5)
        k = kicker or (f"CHAPTER {numeral}" if numeral else None)
        tsize = fit_size(title, pick_font(st.title_font, title), int(W * 0.8), 96, tracking_pt=st.title_tracking * 0.8, caps=True)
        th = int(len(title.split("\n")) * tsize * 1.05 * PT)
        y = int(H * 0.47 - th / 2)
        m.fade(self._scrim(s, W / 2, y + th * 0.55, W * 0.9, th + H * 0.55, "chapter_scrim"), at=0.0, dur=1.2)
        fl = self._flare(s, y + th / 2, name="chapter_flare", opacity=0.7)
        m.path(fl, dx=2.75, at=1.4, dur=4.4, ease=False)
        if k:
            m.fade(add_text(s, k, W * 0.2, y - H * 0.11, W * 0.6, font=st.body_font, size=14, color=st.muted,
                            tracking=st.kicker_tracking, caps=True, name="chapter_kicker"), at=0.3, dur=1.3)
        m.settle(add_text(s, title, W * 0.08, y, W * 0.84, th + int(tsize * 0.3 * PT), font=st.title_font, size=tsize,
                          color=st.text, tracking=st.title_tracking * 0.8, caps=True, line_spacing=0.9,
                          name="chapter_title"), at=0.6, dur=2.6, scale=1.08)
        m.wipe(add_rule(s, W / 2 - IN * 0.6, y + th + H * 0.05, IN * 1.2, 1.0, st.text, 0.6, name="chapter_rule"),
               at=1.8, dur=1.1, direction="center")
        if subtitle:
            m.rise(add_text(s, subtitle, W * 0.2, y + th + H * 0.10, W * 0.6, font=st.body_font, size=14,
                            color=st.muted, tracking=st.kicker_tracking * 0.6, caps=True, name="chapter_sub"),
                   at=2.2, dur=1.4)
        return [s]

    # ---------- recipe 3: timeline (video 4:29-10:25)
    def timeline(self, events, mode="pan", entry="zoom", line_y=0.36, notes=None):
        """events: [dict(date=, title=, text=, image=)]. mode='pan': one continuous Morph camera move
        along a line (each event waits off-slide to the right). mode='push': simpler, Push transitions.
        The first slide draws the line and builds the first event; each event photo drifts."""
        st = self.style
        n = len(events)
        ly = int(H * line_y)
        imgs = [self.img(e["image"]) if e.get("image") else None for e in events]
        tw, dw = int(W * 0.66), int(W * 0.38)

        def event(s, i, cx, show_line_dot=True):
            e = events[i]
            sh = {}
            if imgs[i]:
                sh["img"] = add_picture(s, imgs[i], cx - W * 0.39, H * 0.0, W * 0.78, H, name=f"tl{i}_img",
                                        opacity=st.event_image_opacity, soft_edge=100,
                                        focus=e.get("focus", (0.5, 0.5)))
            sh["scrim"] = self._scrim(s, cx, ly + H * 0.07, W * 0.80, H * 0.74, f"tl{i}_scrim")
            sh["date"] = add_text(s, e["date"], cx - W * 0.25, ly - H * 0.115, W * 0.5, font=st.heading_font, size=26,
                                  color=st.text, tracking=1.0, name=f"tl{i}_date")
            if show_line_dot:
                sh["dot"] = add_dot(s, cx, ly, color=st.text, name=f"tl{i}_dot")
            tsize = fit_size(e["title"], pick_font(st.heading_font, e["title"]), tw, 54, 28)
            th = text_height(e["title"], pick_font(st.heading_font, e["title"]), tsize, tw, 0, 0.95)
            sh["title"] = add_text(s, e["title"], cx - tw / 2, ly + H * 0.075, tw, th + PT * 8, font=st.heading_font,
                                   size=tsize, color=st.text, line_spacing=0.95, name=f"tl{i}_title")
            if e.get("text"):
                sh["text"] = add_text(s, e["text"], cx - dw / 2, ly + H * 0.075 + th + H * 0.035, dw, font=st.body_font,
                                      size=16, color=st.text, opacity=0.92, line_spacing=1.2, name=f"tl{i}_text")
            return sh

        def build_in(m, sh, t0=0.0):
            m.fade(sh.get("img"), at=t0, dur=2.0)
            m.fade(sh.get("scrim"), at=t0, dur=2.0)
            m.settle(sh.get("dot"), at=t0 + 0.7, dur=0.8, scale=2.5)
            m.rise(sh.get("date"), at=t0 + 0.8, dur=1.2)
            m.rise(sh.get("title"), at=t0 + 1.0, dur=1.4)
            m.fade(sh.get("text"), at=t0 + 1.5, dur=1.4)

        slides = []
        for k in range(n):
            note = notes[k] if isinstance(notes, (list, tuple)) and k < len(notes) else None
            trans = entry if k == 0 else ("morph" if mode == "pan" else "push")
            s = self.new_slide(note, transition=trans, duration={"morph": 1.6}.get(trans))
            m = self.anim(s)
            if mode == "pan":
                # line runs from the first dot to the last dot; everything shifts left by k slide-widths
                x0 = W / 2 - k * W
                length = (n - 1) * W + (W if n == 1 else 0)
                line = add_rule(s, x0, ly, length, 1.0, st.text, 0.75, name="tl_line")
                shapes = {}
                for i in range(max(0, k - 1), min(n, k + 2)):
                    shapes[i] = event(s, i, W / 2 + (i - k) * W)
                if k == 0:
                    visible = (W - x0) / length                  # draw the on-screen part in ~1.2 s
                    m.wipe(line, at=0.3, dur=min(12.0, 1.2 / max(visible, 0.05)), direction="left")
                    build_in(m, shapes[0], 0.0)
                sc, dx, dy = events[k].get("camera", (1.06, 0.008, 0.0))
                self._kb(s, shapes[k].get("img"), scale=sc, dur=14, drift=(dx, dy))
            else:
                lx0 = W / 2 if k == 0 else 0
                lx1 = W / 2 if k == n - 1 else W
                line = add_rule(s, lx0, ly, lx1 - lx0, 1.0, st.text, 0.75, name="tl_line")
                sh = event(s, k, W / 2)
                if k == 0:
                    m.wipe(line, at=0.2, dur=1.0, direction="left")
                build_in(m, sh, 0.1)
                sc, dx, dy = events[k].get("camera", (1.06, 0.008, 0.0))
                self._kb(s, sh.get("img"), scale=sc, dur=14, drift=(dx, dy), at=2.0)
            self.atmosphere(s, events[k].get("atmosphere"))
            # photos at the back, then their atmosphere, then the text scrims; the line and words on top
            tree = s.shapes._spTree
            back = ([sh for sh in s.shapes if sh.name.endswith("_img")]
                    + [sh for sh in s.shapes if sh.name.startswith("!!atmo")]
                    + [sh for sh in s.shapes if sh.name.endswith("_scrim")])
            for j, pic in enumerate(back):
                tree.remove(pic._element)
                tree.insert(2 + j, pic._element)
            slides.append(s)
        return slides

    # ---------- recipe 4: statement / quote (words appear one by one)
    def statement(self, text, kicker=None, attribution=None, image=None, transition="fade", notes=None, italic=True,
                  align="center", focus=(0.5, 0.5), camera=None, atmosphere=None):
        """A quote whose words appear one by one. align='left' sets it in the left half, beside a
        subject on the right of the photo (a portrait, a statue)."""
        st = self.style
        s = self.new_slide(notes, transition=transition)
        m = self.anim(s)
        if image:
            self._backdrop(s, image, "stmt_bg", st.image_opacity * 0.75, focus=focus, camera=camera,
                           default_camera=(1.07, -0.01, 0.0), dur=18, atmosphere=atmosphere)
        left = align == "left"
        tw = int(W * (0.50 if left else 0.70))
        tx = W * 0.08 if left else (W - tw) / 2
        font = pick_font(st.heading_font, text)
        size = 44
        while size > 26 and text_height(text, font, size, tw, 0, 1.15) > H * 0.45:
            size -= 2
        th = text_height(text, font, size, tw, 0, 1.15)
        y = int((H - th) / 2)
        m.fade(self._scrim(s, tx + tw / 2, y + th / 2, tw * 1.45, th + H * 0.55, "stmt_scrim"), at=0.0, dur=1.2)
        sx, sw = (tx, tw) if left else (W * 0.2, W * 0.6)
        if kicker:
            m.fade(add_text(s, kicker, sx, y - H * 0.1, sw, font=st.body_font, size=13, color=st.muted,
                            tracking=st.kicker_tracking, caps=True, align=align, name="stmt_kicker"), at=0.2, dur=1.4)
        q = add_text(s, text, tx, y, tw, th + PT * 10, font=font, size=size, color=st.text,
                     italic=italic, line_spacing=1.15, align=align, name="stmt_text")
        m.fade(q, at=0.8, dur=0.9, iterate="word", gap=0.3)
        if attribution:
            m.fade(add_text(s, "—  " + attribution, sx, y + th + H * 0.05, sw, font=st.body_font,
                            size=13, color=st.muted, tracking=st.kicker_tracking * 0.6, caps=True, align=align,
                            name="stmt_attr"),
                   at=m.effects[-1].span() + 0.4, dur=1.4)
        return [s]

    # ---------- recipe 5: split (image melts into black on one side, text on the other)
    def split(self, image, heading, body, kicker=None, side="left", transition="fade", notes=None, focus=(0.5, 0.5),
              camera=None, atmosphere=None):
        st = self.style
        s = self.new_slide(notes, transition=transition)
        m = self.anim(s)
        ix = -W * 0.04 if side == "left" else W * 0.46
        pic = add_picture(s, self.img(image), ix, -H * 0.04, W * 0.58, H * 1.08, name="split_img",
                          opacity=min(1.0, st.image_opacity * 2.3), soft_edge=90, focus=focus)
        m.fade(pic, at=0.0, dur=1.8)
        sc, dx, dy = camera or (1.06, 0.008 if side == "left" else -0.008, 0.0)
        self._kb(s, pic, scale=sc, dur=16, drift=(dx, dy))
        self.atmosphere(s, atmosphere, above=pic)
        tx = W * 0.57 if side == "left" else W * 0.08
        cw = int(W * 0.35)
        hfont = pick_font(st.heading_font, heading)
        hs = fit_size(heading, hfont, cw, 46, 28)
        hh = text_height(heading, hfont, hs, cw, 0, 1.0)
        bh = text_height(body, pick_font(st.body_font, body), 16, cw, 0, 1.4)
        y = int((H - (hh + bh + H * 0.12)) / 2)
        # the text column sits on black: a strong pool there keeps drifting smoke/embers on the photo side
        op = min(0.92, max(st.scrim * 1.6, 0.85 if atmosphere else 0.0))
        self._scrim(s, tx + cw / 2, H / 2, cw * 1.6, H * 1.15, "split_scrim", opacity=op)
        if kicker:
            m.fade(add_text(s, kicker, tx, y - H * 0.07, cw, font=st.body_font, size=12, color=st.muted,
                            tracking=st.kicker_tracking * 0.7, caps=True, align="left", name="split_kicker"),
                   at=0.4, dur=1.2)
        m.rise(add_text(s, heading, tx, y, cw, hh + PT * 8, font=st.heading_font, size=hs, color=st.text,
                        align="left", name="split_heading"), at=0.6, dur=1.4)
        m.wipe(add_rule(s, tx, y + hh + H * 0.04, IN * 0.9, 1.0, st.text, 0.6, name="split_rule"),
               at=1.2, dur=0.9, direction="left")
        m.fade(add_text(s, body, tx, y + hh + H * 0.08, cw, bh + PT * 10, font=st.body_font, size=16, color=st.text,
                        opacity=0.9, line_spacing=1.4, align="left", name="split_body"), at=1.5, dur=1.6)
        return [s]

    # ---------- recipe 6: big number
    def big_number(self, value, label, text=None, image=None, transition="fade", notes=None, focus=(0.5, 0.5),
                   camera=None, atmosphere=None):
        st = self.style
        s = self.new_slide(notes, transition=transition)
        m = self.anim(s)
        if image:
            self._backdrop(s, image, "num_bg", st.image_opacity * 0.8, focus=focus, camera=camera,
                           default_camera=(1.08, 0.0, -0.01), dur=16, atmosphere=atmosphere)
        size = fit_size(value, pick_font(st.title_font, value), int(W * 0.8), 180, tracking_pt=st.title_tracking)
        vh = int(size * 1.05 * PT)
        y = int(H * 0.44 - vh / 2)
        m.fade(self._scrim(s, W / 2, y + vh * 0.5 + H * 0.08, W * 0.85, vh + H * 0.6, "num_scrim"), at=0.0, dur=1.2)
        m.settle(add_text(s, value, 0, y, W, vh, font=st.title_font, size=size, color=st.text,
                          tracking=st.title_tracking, name="num_value"), at=0.3, dur=2.4, scale=1.18)
        m.fade(add_text(s, label, W * 0.15, y + vh + H * 0.02, W * 0.7, font=st.body_font, size=16, color=st.text,
                        tracking=st.kicker_tracking, caps=True, name="num_label"), at=1.4, dur=1.3)
        if text:
            m.fade(add_text(s, text, W * 0.28, y + vh + H * 0.11, W * 0.44, font=st.body_font, size=15, color=st.muted,
                            line_spacing=1.3, name="num_text"), at=2.0, dur=1.5)
        return [s]

    # ---------- recipe 7: closing (end title)
    def closing(self, title="THANK YOU", subtitle=None, image=None, notes=None, focus=(0.5, 0.5), camera=None,
                atmosphere=None):
        st = self.style
        s = self.new_slide(notes, transition="fade_black", duration=1.5)
        m = self.anim(s)
        if image:
            self._backdrop(s, image, "close_bg", st.image_opacity, focus=focus, camera=camera,
                           default_camera=(1.08, 0.0, 0.01), dur=22, atmosphere=atmosphere, vignette=False)
        rays = self._rays(s, "right", name="close_rays", opacity=0.45)
        m.fade(rays, at=0.2, dur=3.5)
        ca = self._cloud(s, "cloud_c", W * 0.55, -H * 0.06, W * 0.52, "close_cloud_a")
        cb = self._cloud(s, "cloud_b", -W * 0.12, H * 0.64, W * 0.55, "close_cloud_b")
        m.drift(ca, dx=0.05, dy=0.0, dur=28)
        m.drift(cb, dx=-0.04, dy=0.0, dur=28)
        if st.dust:
            d = add_picture(s, self.overlay("dust"), 0, 0, W, H, name="close_dust", fit="stretch", opacity=0.8)
            m.drift(d, dx=0.0, dy=-0.04, dur=26)
        tfont = pick_font(st.title_font, title)
        size = fit_size(title, tfont, int(W * 0.8), 110, tracking_pt=st.title_tracking, caps=True)
        th = int(len(title.split("\n")) * size * 1.05 * PT)
        y = int(H * 0.47 - th / 2)
        m.fade(self._scrim(s, W / 2, y + th * 0.6, W * 0.95, th + H * 0.5, "close_scrim"), at=0.0, dur=1.2)
        fl = self._flare(s, y + th / 2, name="close_flare")
        t = add_text(s, title, W * 0.05, y, W * 0.9, th + int(size * 0.3 * PT), font=st.title_font, size=size,
                     color=st.text, tracking=st.title_tracking, caps=True, line_spacing=0.9, name="close_title")
        m.fade(t, at=0.6, dur=1.6, iterate="letter", gap=0.12)
        t_end = m.effects[-1].span()
        m.path(fl, dx=2.75, at=1.2, dur=4.8, ease=False)
        if subtitle:
            m.fade(add_text(s, subtitle, W * 0.2, y + th + H * 0.05, W * 0.6, font=st.body_font, size=14,
                            color=st.muted, tracking=st.kicker_tracking * 0.6, caps=True, name="close_sub"),
                   at=t_end + 0.2, dur=1.6)
        self._vignette(s)
        return [s]

    # ---------- recipe 8: push-in (Morph dolly into a detail of one photo)
    def push_in(self, image, focus=(0.5, 0.5), zoom=1.8, title=None, text=None, kicker=None,
                detail_title=None, detail_text=None, transition="fade", notes=(None, None), camera=None,
                atmosphere=None):
        """Two slides on one photo. A: the wide shot with a caption. B (Morph 2.6s): the camera
        pushes in so `focus` (x, y fractions of the photo) fills the centre, and a second
        caption rises. A real dolly move: use it to go from a place to one detail in it."""
        st = self.style
        image = self.img(image)

        def caption(s, k, t, body, prefix, at0, rise=True):
            m = self.anim(s)
            cw = int(W * 0.42)
            x = W * 0.07
            y = H * 0.60
            sc = self._scrim(s, x + cw * 0.45, H * 0.72, cw * 1.7, H * 0.62, "push_scrim")
            if prefix == "push_a":
                m.fade(sc, at=0.0, dur=1.2)
            if k:
                m.fade(add_text(s, k, x, y - H * 0.07, cw, font=st.body_font, size=12, color=st.muted,
                                tracking=st.kicker_tracking * 0.7, caps=True, align="left",
                                name=f"{prefix}_kicker"), at=at0, dur=1.2)
            if t:
                hs = fit_size(t, pick_font(st.heading_font, t), cw, 44, 26)
                hh = text_height(t, pick_font(st.heading_font, t), hs, cw, 0, 1.0)
                m.rise(add_text(s, t, x, y, cw, hh + PT * 8, font=st.heading_font, size=hs, color=st.text,
                                align="left", name=f"{prefix}_title"), at=at0 + 0.2, dur=1.4)
                y += hh + H * 0.03
            if body:
                m.fade(add_text(s, body, x, y, cw, font=st.body_font, size=15, color=st.text, opacity=0.9,
                                line_spacing=1.35, align="left", name=f"{prefix}_text"), at=at0 + 0.7, dur=1.5)

        a = self.new_slide(notes[0] if isinstance(notes, tuple) else notes, transition=transition)
        pa = add_picture(a, image, 0, 0, W, H, name="push_bg", opacity=min(1, st.image_opacity * 1.2))
        self.atmosphere(a, atmosphere, above=pa)
        self._vignette(a)
        caption(a, kicker, title, text, "push_a", 0.4)
        b = self.new_slide(notes[1] if isinstance(notes, tuple) else None, transition="morph", duration=2.6)
        zw, zh = W * zoom, H * zoom
        fx, fy = focus
        bx = min(0, max(W - zw, W / 2 - fx * zw))
        by = min(0, max(H - zh, H / 2 - fy * zh))
        pb = add_picture(b, image, bx, by, zw, zh, name="push_bg", opacity=min(1, st.image_opacity * 1.2))
        sc, dx, dy = camera or (1.04, 0.0, 0.0)
        self._kb(b, pb, scale=sc, dur=16, drift=(dx, dy))
        self.atmosphere(b, atmosphere, above=pb)
        self._vignette(b)
        caption(b, None, detail_title, detail_text, "push_b", 0.2)
        return [a, b]

    # ---------- recipe 10: prologue (a film's cold open)
    def prologue(self, lines, hold=3.0, transition="fade_black", notes=None, italic=True):
        """Black frame; one line at a time fades up in the centre, holds, and fades away, like a
        film's opening cards. The last line stays until the cut. Use it before title_reveal:
        'Athens, 480 BC.' / 'The Persians have burned the city.' / ..."""
        st = self.style
        s = self.new_slide(notes, transition=transition, duration=1.5)
        m = self.anim(s)
        t = 0.8
        for i, line in enumerate(lines):
            font = pick_font(st.heading_font, line)
            size = fit_size(line, font, int(W * 0.72), 40, 24)
            lh = text_height(line, font, size, int(W * 0.72), 0, 1.2)
            box = add_text(s, line, W * 0.14, H * 0.48 - lh / 2, W * 0.72, lh + PT * 10, font=font, size=size,
                           color=st.text, italic=italic, line_spacing=1.2, name=f"prologue_card{i}")
            m.fade(box, at=t, dur=1.8)
            if i < len(lines) - 1:
                m.fade_out(box, at=t + 1.8 + hold, dur=1.3)
                t += 1.8 + hold + 1.6
        self.hold(s, hold + 0.8)
        return [s]

    # ---------- recipe 9: end credits (the text rolls up like a film's credits)
    def credits(self, sections, title=None, image=None, seconds_per_screen=9.0, notes=None):
        """sections: [(heading, [line, line, ...]), ...]. Everything starts below the slide and
        rolls up past the top at film-credits speed; it plays by itself on the slide."""
        st = self.style
        s = self.new_slide(notes, transition="fade_black", duration=1.5)
        m = self.anim(s)
        if image:
            bg = add_picture(s, self.img(image), 0, 0, W, H, name="credits_bg", opacity=st.image_opacity * 0.5)
            self._kb(s, bg, scale=1.06, dur=30)
            self._vignette(s)
        y = H * 1.04
        boxes = []
        cw = int(W * 0.6)
        if title:
            ts = fit_size(title, pick_font(st.title_font, title), cw, 54, tracking_pt=st.title_tracking * 0.8, caps=True)
            boxes.append(add_text(s, title, (W - cw) / 2, y, cw, font=st.title_font, size=ts, color=st.text,
                                  tracking=st.title_tracking * 0.8, caps=True, name="credits_title"))
            y += ts * 1.3 * PT + H * 0.12
        for i, (head, lines) in enumerate(sections):
            boxes.append(add_text(s, head, (W - cw) / 2, y, cw, font=st.body_font, size=12, color=st.muted,
                                  tracking=st.kicker_tracking * 0.7, caps=True, name=f"credits_h{i}"))
            y += 12 * 1.6 * PT
            body = "\n".join(lines)
            bh = text_height(body, pick_font(st.heading_font, body), 20, cw, 0, 1.25)
            boxes.append(add_text(s, body, (W - cw) / 2, y, cw, bh + PT * 6, font=st.heading_font, size=20,
                                  color=st.text, line_spacing=1.25, name=f"credits_b{i}"))
            y += bh + H * 0.10
        travel = (y - H * 1.04) + H * 1.08                 # until the last line has left the top
        dur = travel / H * seconds_per_screen
        for b in boxes:
            m.path(b, dx=0.0, dy=-travel / H, at=0.6, dur=dur, ease=False)
        return [s]
