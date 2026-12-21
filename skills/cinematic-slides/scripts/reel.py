"""Reel transitions: every slide is born from the one before it.

Studied from a Mix Slides reel ("pov: you were asked to make the powerpoint", Instagram, Dec 2026):
a history deck where nothing ever just fades. Colour blocks grow into the next slide's
background, the slide tilts away into darkness, a slide shrinks into a screen inside the next
scene, the camera pans across one desk, a magazine cover opens like a book. The rule behind all
of it: **the next slide grows out of something on this one, and the camera never cuts.**
references/reel.md has the shot-by-shot study and the PowerPoint behaviour this relies on.

connect() adds that to two finished slides without changing what either slide shows. It only
adds *staged copies* (outside the canvas, fully transparent, or beneath the opaque photo) and
renames shapes so that Morph pairs them, then sets Morph on the second slide (deckdiff.py proves it):

    from reel import connect
    connect(deck, a, b, "pan_left", incoming=b_soft)        # A leaves left, B's picture comes in
    connect(deck, b, c, "recede", incoming=c_soft)          # B shrinks away into the distance
    connect(deck, c, d, "tilt_down", hold=[(c_rule, d_rule)])
    connect(deck, d, e, "page")                             # double page curl: the book opens
    connect(deck, e, f, "cards", incoming=f_soft)           # inserts two bridge slides after e

Moves
    pan_left / pan_right   the camera travels sideways across one world. A's pictures leave with
                           the camera, its words faster (parallax); B's picture arrives edge to edge.
    tilt_down / tilt_up    the same, vertically (tilt_down: A rises out of frame, B rises from below).
    recede                 A shrinks into the distance and dissolves while B's picture settles
                           from 118% behind it (the reel's "slide becomes a screen" pull-back).
    emerge                 B's picture grows out of a small card in the middle of A (from a video,
                           a black slide or a quote card) while A dissolves.
    page                   PowerPoint's double page curl (no Morph): for sources, books, letters.

Compound moves (several motions at once, as in the reel; prefer them, the simple moves alone
read as plain):
    pullback               B's picture starts close on `focus` (2.7x) and pulls back: out of a
                           black prologue onto the cover.
    fall                   A, as one object, turns and drops out of the frame into the dark.
    cards                  three Morphs over two bridge slides (advance at once): A becomes a card
                           on a dark table while B's card slides in; the camera glides to B's card;
                           it fills the frame. Photos are cropped to the cards and curtains hide
                           what Morph would show past their edges.
    strips                 B's picture drops in as vertical strips from above and below in turn.
    dive                   the camera plunges into `focus` on A while B opens out of that point.
    sweep_left / _right    colour panels (terracotta, gold, dark) sweep across with the pan.
    title=True             with any move: A's title stays and its words cross-fade into B's.

What travels: every shape the audience sees on A at the click (on the canvas, not ended by an
exit, not atmosphere or grain). What is held: kickers (paired in place; a changed word
cross-fades, e.g. «Κεφάλαιο 39» -> «Κεφάλαιο 40»), lens layers (shade, vignette) that are the
same picture on both slides, and any (a_shape, b_shape) in `hold` (B's shape is renamed to A's,
so Morph carries one into the other: a rule can travel to become the next title's underline).
What arrives: `incoming` and B's shading that is not held, staged on A together, so B's picture
is never seen unshaded (otherwise its shade would fade in late and the photo flash bright).
Staged copies are invisible on A: off the canvas, fully transparent, or beneath A's opaque photo.

Rules this depends on (verified, references/reel.md):
- A picture A hands over must rest where its Ken Burns ends: use Deck._kb_to, not _kb.
- `incoming` must be visible when B starts (no entrance on it): the focus-pull soft twin, or a
  picture without a fade-in. B's other entrances play after the Morph, as before.
- Call connect() in slide order, after both slides are complete and before deck.save().
"""
from __future__ import annotations

import copy
import math
from types import SimpleNamespace

from lxml import etree
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

from cinematic import ENTRANCES, H, W, set_background, set_transition
from motion import set_advance

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
MOVES = ("pan_left", "pan_right", "tilt_down", "tilt_up", "recede", "emerge", "page",
         "sweep_left", "sweep_right", "strips", "dive", "pullback", "fall", "cards")
DURATION = {"pan_left": 1.6, "pan_right": 1.6, "tilt_down": 1.7, "tilt_up": 1.7, "recede": 1.9, "emerge": 1.9,
            "page": 1.5, "sweep_left": 1.9, "sweep_right": 1.9, "strips": 1.8, "dive": 1.9, "pullback": 2.6,
            "fall": 2.0}
LENS = ("_shade", "_vig")
COME, GO = set(ENTRANCES) | {"appear", "open"}, {"fade_out", "vanish", "close"}      # stage.py's kinds included


# ------------------------------------------------------------------ what the audience sees
def _staged(deck):
    if not hasattr(deck, "_reel_staged"):
        deck._reel_staged = set()
    return deck._reel_staged


def on_canvas(sh) -> bool:
    x, y, w, h = sh.left, sh.top, sh.width, sh.height
    if None in (x, y, w, h):
        return False
    return x < W and x + w > 0 and y < H and y + h > 0


def _steps(deck, slide) -> list:
    """The effects of each step of a LiveDeck slide (stage.py), step 0 first; empty in a plain deck."""
    st = getattr(deck, "_stages", {}).get(slide.slide_id)
    return [sorted(step.effects, key=lambda e: e.at) for step in st.steps] if st else []


def _own_names(deck, slide):
    """Morph pairs shapes by name, and staged copies stay on a slide. A shape still called "TextBox 4" would meet a copy of
    some other slide's "TextBox 4" and fly in from it, so each one gets a name that no other slide has."""
    for sh in slide.shapes:
        media = any(sh._element.find(f".//{A}{t}") is not None for t in ("videoFile", "audioFile"))
        if not sh.name.startswith(("!!", "preload: ")) and sh._element not in _staged(deck) and not media:
            sh.name = f"!!s{slide.slide_id}_{sh.shape_id} {sh.name}"


def hidden_at_end(deck, slide) -> set:
    """Elements an exit effect has hidden by the time the slide is left."""
    fx = deck._fx.get(slide.slide_id)
    gone = {e.shape._element for e in (fx.effects if fx else []) if e.kind == "fade_out"}
    for e in (e for step in _steps(deck, slide) for e in step):
        if e.kind in GO:
            gone.add(e.shape._element)
        elif e.kind in COME:
            gone.discard(e.shape._element)
    return gone


def visible_at_click(deck, slide) -> list:
    """The shapes the audience sees when they click on: on the canvas, not ended by an exit, not
    atmosphere (it drifts; Morph fades it from where it is), grain, media or a staged copy."""
    gone = hidden_at_end(deck, slide) | _staged(deck)
    out = []
    for sh in slide.shapes:
        el = sh._element
        if el in gone or not on_canvas(sh):
            continue
        n = sh.name
        if "atmo" in n or n.lstrip("!") == "grain" or n.startswith("preload: ") or el.find(".//" + qn("p:nvPr") + "/" + A + "videoFile") is not None:
            continue
        out.append(sh)
    return out


def _is_far(sh) -> bool:
    """Full-frame layers (photos, overlays, rays) move with the camera; the rest is 'near'."""
    return sh._element.tag == qn("p:pic") and sh.width >= 0.9 * W and sh.height >= 0.9 * H


def _blip_part(slide, sh):
    b = sh._element.find(".//" + A + "blip")
    if b is None:
        return None
    rid = b.get(f"{{{R_NS}}}embed")
    return slide.part.related_part(rid) if rid else None


# ------------------------------------------------------------------ copying shapes between slides
def _xfrm(el):
    for path in ("p:spPr/a:xfrm", "p:xfrm", "p:grpSpPr/a:xfrm"):
        x = el.find(qn(path.split("/")[0]))
        if x is None:
            continue
        if "/" in path:
            x = x.find(qn(path.split("/")[1]))
        if x is not None:
            return x
    return None


def _scale_text(el, f):
    """Scale everything about text and lines that is absolute (fonts, spacing, insets, widths)."""
    for e in el.iter():
        if not isinstance(e.tag, str):
            continue
        tag = e.tag.split("}")[1] if "}" in e.tag else e.tag
        if tag in ("rPr", "defRPr", "endParaRPr"):
            for k in ("sz", "spc"):
                if e.get(k) is not None:
                    e.set(k, str(max(100 if k == "sz" else -400000, int(round(int(e.get(k)) * f)))))
        elif tag == "spcPts":
            e.set("val", str(int(round(int(e.get("val")) * f))))
        elif tag == "bodyPr":
            for k, d in (("lIns", 91440), ("rIns", 91440), ("tIns", 45720), ("bIns", 45720)):
                e.set(k, str(int(round(int(e.get(k, d)) * f))))
        elif tag == "ln" and e.get("w") is not None:
            e.set("w", str(int(round(int(e.get("w")) * f))))
        elif tag == "gridCol":
            e.set("w", str(int(round(int(e.get("w")) * f))))
        elif tag == "tr":
            e.set("h", str(int(round(int(e.get("h")) * f))))
        elif tag == "tcPr":
            for k, d in (("marL", 91440), ("marR", 91440), ("marT", 45720), ("marB", 45720)):
                e.set(k, str(int(round(int(e.get(k, d)) * f))))
        elif tag == "softEdge":
            e.set("rad", str(int(round(int(e.get("rad")) * f))))


def _set_alpha(el, k):
    """Multiply every colour's and picture's opacity by k (0 = invisible)."""
    for e in el.iter():
        if not isinstance(e.tag, str):
            continue
        tag = e.tag.split("}")[1] if "}" in e.tag else e.tag
        if tag in ("srgbClr", "schemeClr", "prstClr", "sysClr", "scrgbClr", "hslClr"):
            a = e.find(A + "alpha")
            v = int(a.get("val")) if a is not None else 100000
            if a is None:
                a = etree.SubElement(e, A + "alpha")
            a.set("val", str(int(round(v * k))))
        elif tag == "blip":
            m = e.find(A + "alphaModFix")
            v = int(m.get("amt")) if m is not None else 100000
            if m is None:
                m = etree.Element(A + "alphaModFix")
                e.insert(0, m)
            m.set("amt", str(int(round(v * k))))


def copy_shape(src_slide, sh, dst_slide, x, y, w, h, *, rot=None, alpha=None, font_scale=None, z="top", deck=None):
    """A copy of `sh` (same name, so Morph pairs them) on dst_slide at (x, y, w, h). Images and
    links are re-related to the new slide. z: 'top', 'bottom', or an element to go right above.
    Returns the new element."""
    el = copy.deepcopy(sh._element)
    for e in el.iter():
        if not isinstance(e.tag, str):
            continue
        for k, v in list(e.attrib.items()):
            if k.startswith(f"{{{R_NS}}}"):
                rel = src_slide.part.rels[v]
                if rel.is_external:
                    nid = dst_slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                else:
                    nid = dst_slide.part.relate_to(rel.target_part, rel.reltype)
                e.set(k, nid)
    el.find(".//" + qn("p:cNvPr")).set("id", str(dst_slide.shapes._next_shape_id))
    xf = _xfrm(el)
    off, ext = xf.find(A + "off"), xf.find(A + "ext")
    off.set("x", str(int(round(x))))
    off.set("y", str(int(round(y))))
    ext.set("cx", str(max(1, int(round(w)))))
    ext.set("cy", str(max(1, int(round(h)))))
    if rot is not None:
        xf.set("rot", str(int(round(rot * 60000))))
    if font_scale is not None and abs(font_scale - 1) > 1e-6:
        _scale_text(el, font_scale)
    if alpha is not None and alpha < 1:
        _set_alpha(el, alpha)
    tree = dst_slide.shapes._spTree
    if z == "bottom":
        tree.find(qn("p:grpSpPr")).addnext(el)
    elif z == "top":
        tree.append(el)
    else:
        z.addnext(el)
    if deck is not None:
        _staged(deck).add(el)
    return el


# ------------------------------------------------------------------ the moves
def _scale_about(cx, cy, k):
    """Geometry function: a shape scaled by k about the point (cx, cy)."""
    return lambda sh: (cx + (sh.left - cx) * k, cy + (sh.top - cy) * k, sh.width * k, sh.height * k)


def _about(ref, k):
    """Geometry function: a shape scaled by k about the centre of `ref` (its picture's centre)."""
    return _scale_about(ref.left + ref.width / 2, ref.top + ref.height / 2, k)


def _group(sh, ox, oy, k, deg, px, py):
    """Where `sh` goes when the whole slide is scaled by k and turned by deg about (ox, oy), and
    that point is moved to (px, py): (x, y, w, h, rotation)."""
    cx, cy = sh.left + sh.width / 2 - ox, sh.top + sh.height / 2 - oy
    t = math.radians(deg)
    nx = px + k * (cx * math.cos(t) - cy * math.sin(t))
    ny = py + k * (cx * math.sin(t) + cy * math.cos(t))
    w, h = sh.width * k, sh.height * k
    return nx - w / 2, ny - h / 2, w, h, (sh.rotation or 0.0) + deg


def _shape(slide, el):
    return next(s for s in slide.shapes if s._element is el)


def _rect(slide, x, y, w, h, name, fill="000000", alpha=1.0, line=None, line_w=0.75, line_alpha=1.0,
          grad=None, shadow=False, z="top", deck=None):
    """A plain rectangle (no theme style): solid fill, or grad=(hex, peak alpha) for a soft band of light
    that is clear at both sides; optional outline and soft shadow. Returns the element."""
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, int(x), int(y), max(1, int(w)), max(1, int(h)))
    el = sh._element
    st = el.find(qn("p:style"))
    if st is not None:
        el.remove(st)
    sh.name = name
    spPr = el.find(qn("p:spPr"))
    for tag in ("a:solidFill", "a:gradFill", "a:noFill", "a:ln", "a:effectLst"):
        for e in spPr.findall(qn(tag)):
            spPr.remove(e)
    if grad is not None:
        c, peak = grad
        fill_xml = (f'<a:gradFill xmlns:a="{A[1:-1]}" rotWithShape="1"><a:gsLst>'
                    f'<a:gs pos="0"><a:srgbClr val="{c}"><a:alpha val="0"/></a:srgbClr></a:gs>'
                    f'<a:gs pos="50000"><a:srgbClr val="{c}"><a:alpha val="{int(peak * 100000)}"/></a:srgbClr></a:gs>'
                    f'<a:gs pos="100000"><a:srgbClr val="{c}"><a:alpha val="0"/></a:srgbClr></a:gs>'
                    f'</a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>')
    elif fill is None:
        fill_xml = f'<a:noFill xmlns:a="{A[1:-1]}"/>'
    else:
        fill_xml = (f'<a:solidFill xmlns:a="{A[1:-1]}"><a:srgbClr val="{fill}">'
                    f'<a:alpha val="{int(alpha * 100000)}"/></a:srgbClr></a:solidFill>')
    geom = spPr.find(qn("a:prstGeom"))
    geom.addnext(etree.fromstring(fill_xml))
    if line:
        ln = etree.fromstring(f'<a:ln xmlns:a="{A[1:-1]}" w="{int(line_w * 12700)}"><a:solidFill>'
                              f'<a:srgbClr val="{line}"><a:alpha val="{int(line_alpha * 100000)}"/></a:srgbClr>'
                              f'</a:solidFill></a:ln>')
    else:
        ln = etree.fromstring(f'<a:ln xmlns:a="{A[1:-1]}"><a:noFill/></a:ln>')
    spPr.append(ln)
    if shadow:
        spPr.append(etree.fromstring(
            f'<a:effectLst xmlns:a="{A[1:-1]}"><a:outerShdw blurRad="{int(W * 0.02)}" dist="{int(W * 0.006)}" '
            f'dir="5400000" algn="t" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="70000"/></a:srgbClr>'
            f'</a:outerShdw></a:effectLst>'))
    tree = slide.shapes._spTree
    if z == "bottom":
        tree.find(qn("p:grpSpPr")).addnext(el)
    elif z != "top":
        z.addnext(el)
    if deck is not None:
        _staged(deck).add(el)
    return el


def _crop_strip(el, k, n):
    """Keep the k-th of n vertical strips of a picture (its existing crop respected)."""
    bf = el.find(qn("p:blipFill"))
    sr = bf.find(A + "srcRect")
    if sr is None:
        sr = etree.Element(A + "srcRect")
        bf.find(A + "blip").addnext(sr)
    l, r = int(sr.get("l", 0)), int(sr.get("r", 0))
    f = 100000 - l - r
    sr.set("l", str(int(round(l + f * k / n))))
    sr.set("r", str(int(round(r + f * (n - k - 1) / n))))


def _canvas_part(sh):
    """A picture bigger than the canvas (a Ken Burns frame, a lens layer) as only its part on the
    canvas: (stand-in with that geometry, crop to add as fractions l, t, r, b), or (sh, None). A
    card shows a slide's frame, and Morph does not clip, so a card's photos are cropped to it."""
    if sh._element.tag != qn("p:pic") or sh.rotation or None in (sh.left, sh.top, sh.width, sh.height):
        return sh, None
    l, t, w, h = sh.left, sh.top, sh.width, sh.height
    L, T, R, B = max(l, 0), max(t, 0), min(l + w, W), min(t + h, H)
    if (L, T, R, B) == (l, t, l + w, t + h) or R <= L or B <= T:
        return sh, None
    return (SimpleNamespace(left=L, top=T, width=R - L, height=B - T, rotation=0.0),
            ((L - l) / w, (T - t) / h, (l + w - R) / w, (t + h - B) / h))


def _add_crop(el, c):
    """Crop a further share c = (l, t, r, b) of what a picture shows (its existing crop respected)."""
    bf = el.find(qn("p:blipFill"))
    sr = bf.find(A + "srcRect")
    if sr is None:
        sr = etree.Element(A + "srcRect")
        bf.find(A + "blip").addnext(sr)
    l0, t0, r0, b0 = (int(sr.get(k, 0)) for k in "ltrb")
    fx, fy = 100000 - l0 - r0, 100000 - t0 - b0
    for k, v in zip("ltrb", (l0 + fx * c[0], t0 + fy * c[1], r0 + fx * c[2], b0 + fy * c[3])):
        sr.set(k, str(int(round(v))))


def insert_slide_after(deck, ref, transition=None, duration=None, bg="05080F"):
    """A new slide placed right after `ref` in the deck (Deck.new_slide appends at the end)."""
    s = deck.new_slide(None, transition=transition, duration=duration)
    if bg:
        set_background(s, bg)
    lst = deck.prs.slides._sldIdLst
    items = list(lst)
    new = next(i for i in items if int(i.get("id")) == s.slide_id)
    at = next(i for i in items if int(i.get("id")) == ref.slide_id)
    lst.remove(new)
    at.addnext(new)
    return s


def mark_bridge(slide):
    """A slide that only carries motion between two real slides (deckdiff and lint skip it)."""
    slide._element.find(qn("p:cSld")).set("name", "reel bridge")


def is_bridge(slide) -> bool:
    return slide._element.find(qn("p:cSld")).get("name") == "reel bridge"


def visible_at_start(deck, slide) -> list:
    """What the audience sees the moment the slide arrives: on the canvas, no entrance pending,
    not atmosphere, grain, media or a staged copy."""
    fx = deck._fx.get(slide.slide_id)
    later = {e.shape._element for e in (fx.effects if fx else []) if e.kind in ENTRANCES}
    later |= {e.shape._element for step in _steps(deck, slide) for e in step if e.kind in COME}
    out = []
    for sh in slide.shapes:
        el = sh._element
        if el in later or el in _staged(deck) or not on_canvas(sh):
            continue
        n = sh.name
        if "atmo" in n or n.lstrip("!") == "grain" or n.startswith("preload: ") or el.find(".//" + qn("p:nvPr") + "/" + A + "videoFile") is not None:
            continue
        out.append(sh)
    return out


def _hold(sa, sb):
    """B's shape takes A's name: Morph carries one into the other (and save() drops B's entrance)."""
    sb.name = sa.name


BARS = (("D47148", 0.13, 0.95, 0.40, 1.7),    # (colour, width as a share of the slide, opacity,
        (None, 0.34, 0.85, 0.50, 2.1),        #  when it crosses the middle 0..1, distance in slide widths)
        ("05080F", 0.52, 0.97, 0.58, 2.5))    # colour None = a soft band of gold light
GOLD = "E2B66E"


def _sweep_bars(deck, a, b, sign, uid, bars):
    """Panels sweep across the frame during the Morph, the way the reel's red frame panels sweep in:
    each waits off one side on A and off the other on B, so both slides look untouched; different
    distances make them cross at different speeds and moments."""
    for k, (col, wf, op, tc, dist) in enumerate(bars):
        w, D = wf * W, dist * W
        s_off = tc * D - W / 2 - w / 2          # how far past the entry edge it waits on A
        e_off = D - W - s_off - w               # how far past the exit edge it ends on B
        s_off, e_off = max(s_off, 0.02 * W), max(e_off, 0.02 * W)
        name = f"!!reel_bar{uid}_{k}"
        if sign < 0:      # A leaves to the left: panels run right to left
            xa, xb = W + s_off, -w - e_off
        else:
            xa, xb = -w - s_off, W + e_off
        kw = dict(grad=(GOLD, op)) if col is None else dict(fill=col, alpha=op)
        _rect(a, xa, -0.04 * H, w, 1.08 * H, name, deck=deck, **kw)
        _rect(b, xb, -0.04 * H, w, 1.08 * H, name, deck=deck, **kw)


def connect(deck, a, b, move="pan_left", *, incoming=None, outgoing=None, hold=(), duration=None, parallax=1.3,
            kickers=True, lens=True, title=False, recede_to=0.34, settle=1.18, pivot=(0.5, 0.46), focus=None,
            bars=BARS, strips=7):
    """Join slide a to slide b with one of MOVES (see the module docstring).
    outgoing: A's main picture, the one B's picture travels against edge to edge (default: the
    largest picture covering A's whole canvas). title: A's title rewrites itself into B's.
    focus: (fx, fy) in slide fractions, the point a dive goes into or a pullback comes out of."""
    if move not in MOVES:
        raise ValueError(f"move {move!r}: one of {MOVES}")
    _own_names(deck, a)
    _own_names(deck, b)
    if move == "cards":
        return cards(deck, a, b, incoming=incoming, duration=duration)
    dur = duration or DURATION[move]
    if move == "page":
        set_transition(b, "page", dur)
        return
    vis = visible_at_click(deck, a)
    uid = b.slide_id
    fx, fy = focus or pivot

    # held: explicit pairs, then kickers, the title, then identical lens layers
    held, held_b = set(), set()
    for sa, sb in hold:
        _hold(sa, sb)
        held.add(sa._element)
        held_b.add(sb._element)
    for suffix, on in (("_kicker", kickers), ("_title", title)):
        if not on:
            continue
        ka = [s for s in vis if s.name.endswith(suffix)]
        kb = [s for s in b.shapes if s.name.endswith(suffix)]
        if ka and kb and ka[0]._element not in held:
            _hold(ka[0], kb[0])
            held.add(ka[0]._element)
            held_b.add(kb[0]._element)
    as_one = move in ("recede", "fall", "dive", "strips")   # the slide leaves as one object, shading and all
    if lens and not as_one:
        for sa in vis:
            tag = next((t for t in LENS if t in sa.name), None)
            if not tag or sa._element in held:
                continue
            pa = _blip_part(a, sa)
            for sb in b.shapes:
                if (tag in sb.name and pa is not None and _blip_part(b, sb) is pa
                        and (sb.left, sb.top, sb.width, sb.height) == (sa.left, sa.top, sa.width, sa.height)):
                    _hold(sa, sb)
                    held.add(sa._element)
                    held_b.add(sb._element)
                    break
    travel = [s for s in vis if s._element not in held]
    far = [s for s in travel if _is_far(s)]
    near = [s for s in travel if not _is_far(s)]
    covers = [s for s in far if s.left <= 0 and s.top <= 0 and s.left + s.width >= W and s.top + s.height >= H]
    main = outgoing if outgoing is not None else max(covers, key=lambda s: s.width * s.height, default=None)
    # z-order: A's pictures go right above B's incoming picture, under B's shading and words,
    # in A's own order; A's words on top
    if incoming is not None and incoming._element.getparent() is b.shapes._spTree:
        anchor = incoming._element
    else:
        anchor = None

    def far_copy(s, x, y, w, h, **kw):
        nonlocal anchor
        el = copy_shape(a, s, b, x, y, w, h, z=anchor if anchor is not None else "bottom", deck=deck, **kw)
        anchor = el
        return el

    # B's arrivals: its picture, and the shading over it that A does not hand over, come in
    # together (staged on A in B's order), so the picture never shows unshaded for a moment
    arrivals = []
    if incoming is not None:
        arrivals = [incoming] + [sb for sb in b.shapes
                                 if lens and any(t in sb.name for t in LENS) and sb._element not in held_b
                                 and sb._element not in _staged(deck) and on_canvas(sb)]

    def stage_arrivals(place, first_z="bottom", alpha=None, only=None):
        """place(sh) -> (x, y, w, h) on A; the first goes at first_z, the rest right above it."""
        z = first_z
        for sh in (arrivals if only is None else only):
            z = copy_shape(b, sh, a, *place(sh), alpha=alpha, z=z, deck=deck)

    def as_group(k, deg, px, py, alpha, z="top", font=True):
        """A's travelling shapes onto B as one object: scaled by k, turned by deg about (fx, fy)·slide,
        that point moved to (px, py)."""
        top = None
        for s in travel:
            x, y, w, h, rot = _group(s, fx * W, fy * H, k, deg, px, py)
            el = copy_shape(a, s, b, x, y, w, h, rot=rot if deg else None, alpha=alpha,
                            font_scale=k if font else None, z=(top if top is not None else z), deck=deck)
            if z != "top":
                top = el

    if move in ("pan_left", "pan_right", "tilt_down", "tilt_up", "sweep_left", "sweep_right"):
        horiz = move.startswith(("pan", "sweep"))
        sign = -1 if move in ("pan_left", "tilt_down", "sweep_left") else 1      # A's content moves this way
        span = W if horiz else H

        def lead(s):     # how far s must move to leave the canvas entirely
            pos, size = (s.left, s.width) if horiz else (s.top, s.height)
            return (pos + size) if sign < 0 else (span - pos)

        d_far = (lead(main) if main is not None else span) + 1      # the main picture just leaves the frame
        for s in far:
            d = max(d_far, lead(s) + 1)                             # bigger layers (rays) a little faster
            dx, dy = (sign * d, 0) if horiz else (0, sign * d)
            far_copy(s, s.left + dx, s.top + dy, s.width, s.height)
        for s in near:
            d = max(parallax * span, lead(s) + 1)
            dx, dy = (sign * d, 0) if horiz else (0, sign * d)
            copy_shape(a, s, b, s.left + dx, s.top + dy, s.width, s.height, deck=deck)
        back = -sign * (d_far - 0.02 * span)      # B's picture waits just past the far edge, overlapping a little
        bx, by = (back, 0) if horiz else (0, back)
        stage_arrivals(lambda sh: (sh.left + bx, sh.top + by, sh.width, sh.height))
        if move.startswith("sweep"):
            _sweep_bars(deck, a, b, sign, uid, bars)

    elif move == "recede":
        px, py = pivot[0] * W, pivot[1] * H
        for s in travel:          # A as one object, over B: shrinks toward the pivot and dissolves
            cx, cy = s.left + s.width / 2, s.top + s.height / 2
            nx, ny = px + (cx - px) * recede_to, py + (cy - py) * recede_to
            w, h = s.width * recede_to, s.height * recede_to
            copy_shape(a, s, b, nx - w / 2, ny - h / 2, w, h, alpha=0.0, font_scale=recede_to, deck=deck)
        if incoming is not None:     # the next scene is already there, behind, a little closer
            stage_arrivals(_about(incoming, settle))

    elif move == "fall":
        # the reel's tilt into darkness, in 2D: A shrinks, turns and drops away while B settles behind
        as_group(0.56, -8.0, fx * W - 0.04 * W, fy * H + 0.78 * H, 0.0)
        if incoming is not None:
            stage_arrivals(_about(incoming, 1.14))

    elif move == "dive":
        # the camera flies into a point of A; A rushes past and B opens out of that point
        as_group(3.4, 0.0, fx * W, fy * H, 0.0)
        if incoming is not None:
            stage_arrivals(_scale_about(fx * W, fy * H, 0.18), first_z="top", alpha=0.0)

    elif move == "pullback":
        # from black (a prologue) the camera starts close on one point of B and pulls back to all of it
        if incoming is not None:
            stage_arrivals(_scale_about(fx * W, fy * H, 2.7), first_z="top", alpha=0.0)
        for s in travel:          # the cards on black dissolve where they are
            copy_shape(a, s, b, s.left, s.top, s.width, s.height, alpha=0.0, deck=deck)

    elif move == "strips":
        # B's picture drops in as strips, alternately from above and below, over A as A sinks away
        as_group(0.92, 0.0, fx * W, fy * H, 0.0, z="bottom")
        if incoming is not None:
            n, el_in = strips, incoming._element
            m = deck.anim(b)
            z_b, z_a = el_in, "top"
            for k in range(n):
                x = incoming.left + incoming.width * k / n
                w = incoming.width / n
                name = f"!!reel_strip{uid}_{k}"
                sb = copy_shape(b, incoming, b, x, incoming.top, w, incoming.height, z=z_b, deck=deck)
                _crop_strip(sb, k, n)
                _shape(b, sb).name = name
                m.fade_out(_shape(b, sb), at=0.0, dur=0.05)      # the whole picture is underneath
                z_b = sb
                up = (k % 2 == 0)
                y = -incoming.height * (1.04 + 0.10 * k) if up else H + incoming.height * (0.04 + 0.10 * k)
                sa = copy_shape(b, incoming, a, x, y, w, incoming.height, z=z_a, deck=deck)
                _crop_strip(sa, k, n)
                _shape(a, sa).name = name
                z_a = sa
            lens_b = arrivals[1:]
            if lens_b:     # B's shading fades in over everything as the strips land
                stage_arrivals(lambda sh: (sh.left, sh.top, sh.width, sh.height), first_z=z_a, alpha=0.0,
                               only=lens_b)

    elif move == "emerge":
        if incoming is not None:     # a small card in the middle of A that grows into B
            stage_arrivals(_about(incoming, 0.30), first_z="top", alpha=0.0)

    set_transition(b, "morph", dur)


def cards(deck, a, b, *, incoming=None, duration=None, k=0.44, gap=0.62, table="05080F", frame=GOLD):
    """The reel's desk, in three Morphs: A is laid down as a card on a dark table (B's card slides
    in beside it), the camera glides to B's card, and dives into it. Two bridge slides carry the
    motion; they advance by themselves and show nothing of their own."""
    uid = b.slide_id
    va, vb = visible_at_click(deck, a), visible_at_start(deck, b)
    # B's card also shows B's words, which on B itself are still to come: on the cards they carry
    # names of their own, so they glide with the card and fade as it fills the frame, and B's words
    # then arrive with their own animation.
    fx = deck._fx.get(b.slide_id)
    later = [e.shape for e in (fx.effects if fx else []) if e.kind in ENTRANCES]
    later += [e.shape for step in _steps(deck, b)[:1] for e in step if e.kind in COME]      # what waits for a press is not shown yet
    seen = set()
    words = []
    for sh in later:
        if sh._element in seen or not sh.has_text_frame or not sh.text_frame.text.strip() or not on_canvas(sh):
            continue
        seen.add(sh._element)
        words.append(sh)
    order = {el: i for i, el in enumerate(b.shapes._spTree)}
    words.sort(key=lambda sh: order.get(sh._element, 0))
    d1, d2, d3 = duration or (1.3, 1.15, 1.35)
    b1 = insert_slide_after(deck, a, "morph", d1, table)
    b2 = insert_slide_after(deck, b1, "morph", d2, table)
    for s in (b1, b2):
        mark_bridge(s)
        deck.hold(s, 0.0)
        set_advance(s, 0.0)        # on to the next Morph as soon as this one ends, even in a deck run by clicks
    cx, cy = 0.36 * W, 0.50 * H
    fw, fh = W * k * 1.035, H * k * 1.035      # each card sits on a gold-edged board

    def lay(src, shapes, dst, px, py, deg, kk=k, alpha=None, z="top", rename=None):
        top = None
        for i, s in enumerate(shapes):
            part, crop = _canvas_part(s)
            x, y, w, h, rot = _group(part, W / 2, H / 2, kk, deg, px, py)
            el = copy_shape(src, s, dst, x, y, w, h, rot=rot, alpha=alpha, font_scale=kk,
                            z=(top if top is not None else z), deck=deck)
            if crop is not None:
                _add_crop(el, crop)
            if rename:
                el.find(".//" + qn("p:cNvPr")).set("name", f"!!{rename}{uid}_{i}")
            top = el

    def box(px, py, kk=k):
        w, h = fw * kk / k, fh * kk / k
        return px - w / 2, py - h / 2, w, h

    def rot(el, deg):
        if deg:
            _xfrm(el).set("rot", str(int(round(deg * 60000))))
        return el

    # A board is two shapes: its dark fill lies under the card's content, its gold edge over it, so
    # neither ever darkens a slide while it grows to the frame.
    def under(dst, who, px, py, deg, kk=k, alpha=1.0, z="top"):
        x, y, w, h = box(px, py, kk)
        return rot(_rect(dst, x, y, w, h, f"!!reel_board{who}{uid}", fill="02040A", alpha=alpha,
                         shadow=alpha > 0, z=z), deg)

    def edge(dst, who, px, py, deg, kk=k, alpha=1.0):
        x, y, w, h = box(px, py, kk)
        return rot(_rect(dst, x, y, w, h, f"!!reel_edge{who}{uid}", fill=None, line=frame, line_w=1.0,
                         line_alpha=0.85 * alpha), deg)

    def card(dst, src, shapes, who, px, py, deg, kk=k, words_too=False, curtain=None, bands=False):
        under(dst, who, px, py, deg, kk)
        lay(src, shapes, dst, px, py, deg, kk)
        if words_too:
            lay(src, words, dst, px, py, deg, kk, rename="reel_cardword")
        if curtain is not None:
            curtains(dst, px, py, kk, push=curtain)
        if bands:
            frame_bands(dst, px, py, deg, kk)
        edge(dst, who, px, py, deg, kk)

    # A's card is framed by four bands in the table's colour that turn with it: as A shrinks from the
    # full frame onto the table, its photos (bigger than the slide) stay inside the card.
    def frame_bands(dst, px, py, deg, kk):
        t = 0.10 * W
        for side, (x, y, w, h) in (("t", (-t, -t - 1, W + 2 * t, t)), ("b", (-t, H + 1, W + 2 * t, t)),
                                    ("l", (-t - 1, 0, t, H)), ("r", (W + 1, 0, t, H))):
            g = SimpleNamespace(left=x, top=y, width=w, height=h, rotation=0.0)
            gx, gy, gw, gh, gr = _group(g, W / 2, H / 2, kk, deg, px, py)
            rot(_rect(dst, gx, gy, gw, gh, f"!!reel_band{uid}{side}", fill=table), gr)

    # Curtains in the table's colour close round B's card (just inside its gold edge) and open with
    # it as it fills the frame: Morph does not clip, so without them a photo larger than the slide
    # would show past the card. They lie over B's card and under A's, which stays in view as it leaves.
    def curtains(dst, px, py, kk, push=0.0):
        bw, bh = W * kk + 2, H * kk + 2         # 1 EMU clear of the card: at full size, off the slide
        bx, by, big = px - bw / 2, py - bh / 2, 3 * W
        for side, (x, y, w, h) in (("t", (-W, by - big - push * H, 3 * W, big)),
                                    ("b", (-W, by + bh + push * H, 3 * W, big)),
                                    ("l", (bx - big - push * W, -H, big, 3 * H)),
                                    ("r", (bx + bw + push * W, -H, big, 3 * H))):
            _rect(dst, x, y, w, h, f"!!reel_curtain{uid}{side}", fill=table)

    bx1, by1 = cx + gap * W, cy + 0.02 * H
    shift = (W / 2) - bx1
    # on A: B's card waits off the right edge (it slides in), A's board waits at full size, unseen
    under(a, "A", W / 2, H / 2, 0.0, kk=1.0, alpha=0.0, z="bottom")
    card(a, b, vb, "B", cx + 2 * gap * W, cy + 0.04 * H, 7.0, words_too=True)
    frame_bands(a, W / 2, H / 2, 0.0, 1.0)
    edge(a, "A", W / 2, H / 2, 0.0, kk=1.0, alpha=0.0)
    # bridge 1: A lies on the table, slightly turned; B's card has slid in at the right
    card(b1, b, vb, "B", bx1, by1, 4.0, words_too=True, curtain=1.0)
    card(b1, a, va, "A", cx, cy, -3.0, bands=True)
    # bridge 2: the camera glides to B's card, which straightens in the middle; A's slides away left
    card(b2, b, vb, "B", W / 2, H / 2, 0.0, words_too=True, curtain=0.0)
    card(b2, a, va, "A", cx + shift, cy, -5.0, bands=True)
    # on B: B's board grows to the frame (its fill under B, its edge fading), the curtains open past
    # the slide's edges, and A's card goes on off the left edge
    under(b, "B", W / 2, H / 2, 0.0, kk=1.0, alpha=0.0, z="bottom")
    curtains(b, W / 2, H / 2, 1.0)
    edge(b, "B", W / 2, H / 2, 0.0, kk=1.0, alpha=0.0)
    card(b, a, va, "A", cx + shift - 1.2 * W, cy, -9.0, bands=True)
    set_transition(b, "morph", d3)
    return b1, b2


def connect_all(deck, plan):
    """plan: [(a, b, move, kwargs), ...] in slide order."""
    for a, b, move, kw in plan:
        connect(deck, a, b, move, **(kw or {}))


__all__ = ["connect", "connect_all", "cards", "copy_shape", "visible_at_click", "visible_at_start",
           "hidden_at_end", "insert_slide_after", "is_bridge", "MOVES", "DURATION"]
