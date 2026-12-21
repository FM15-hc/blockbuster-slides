"""Native PowerPoint animations (<p:timing>) that play on their own, like a film.

python-pptx cannot write animations; this module writes the same XML PowerPoint writes.
Every effect sits on one clock that starts when the slide's transition ends, so a slide
plays as a choreographed shot (no clicks): kicker fades, title settles, rule draws, camera
drifts. In PowerPoint's Animation Pane they appear as "With Previous" with delays, so
they stay editable by hand.

    m = Motion()
    m.ken_burns(bg, dur=18, scale=1.07, drift=(0.01, 0))   # slow camera push on the photo
    m.fade(kicker, at=0.3)
    m.settle(title, at=0.6, dur=2.6)                        # trailer title: shrinks into place
    m.wipe(rule, at=1.6, direction="center")                # hairline draws outward
    m.rise(subtitle, at=2.0)
    write_timing(slide, m.effects)

Effects (times in seconds):
  fade, rise, settle, fly_in   entrances; fade/rise accept iterate="word"|"letter"
  wipe                         entrance that draws a shape (left|right|center)
  fade_out                     exit
  ken_burns                    slow scale (+ optional drift) of a picture, linear like a dolly
  ken_burns_to                 the same move, but the picture RESTS where the move ends: it grows
                               from 1/scale (and drifts in from -drift) to its static geometry.
                               Use it on a picture a Morph carries off the slide (reel.py)
  drift / path                 move by (dx, dy) in slide fractions; drift is linear, path eased

Morph caution (verified in PowerPoint's video export, see references/reel.md):
- A shape the next Morph slide carries on is tweened from its *static* geometry, not where an
  animation left it: a ken_burns on it snaps back at the cut. Deck.save() drops ken_burns/drift
  on such shapes; ken_burns_to ends AT the static geometry, so it is kept and nothing snaps.
- A shape Morph does not pair leaves from where the audience last saw it (an exit keeps it
  hidden, a Ken Burns keeps its size) and fades out in the first half of the transition.
- A Morph slide's own entrances hide their shapes during the Morph; on a shape the previous
  slide hands over, the entrance would hide it and pop it in again, so save() drops those.
"""
from __future__ import annotations

from dataclasses import dataclass, field

from lxml import etree

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P = f"{{{NS_P}}}"

PERSISTENT = {"ken_burns", "drift"}          # long camera moves that end away from the static geometry
CAMERA = PERSISTENT | {"ken_burns_to"}       # every long camera move: not part of a slide's "read" time


@dataclass
class Effect:
    shape: object
    kind: str
    at: float = 0.0
    dur: float = 1.0
    opts: dict = field(default_factory=dict)

    @property
    def name(self) -> str:
        return self.shape.name

    def span(self) -> float:
        """Seconds from slide start until this effect finishes."""
        d = self.dur
        it = self.opts.get("iterate")
        if it:
            n = _units(self.shape, it)
            d = self.dur * (1 + max(0, n - 1) * self.opts.get("gap", 0.15))
        return self.at + d


def _units(shape, it):
    try:
        text = shape.text_frame.text
    except Exception:  # noqa: BLE001
        return 1
    return max(1, len(text.split()) if it == "word" else len(text.replace(" ", "").replace("\n", "")))


class Motion:
    """Collects effects for one slide."""

    def __init__(self):
        self.effects: list[Effect] = []

    def add(self, shape, kind, at=0.0, dur=1.0, **opts):
        if shape is not None:
            self.effects.append(Effect(shape, kind, float(at), float(dur), opts))
        return self

    def fade(self, shape, at=0.0, dur=1.2, iterate=None, gap=0.15):
        return self.add(shape, "fade", at, dur, iterate=iterate, gap=gap)

    def rise(self, shape, at=0.0, dur=1.4, dist=0.025, iterate=None, gap=0.15):
        return self.add(shape, "rise", at, dur, dist=dist, iterate=iterate, gap=gap)

    def settle(self, shape, at=0.0, dur=2.4, scale=1.08):
        return self.add(shape, "settle", at, dur, scale=scale)

    def fly_in(self, shape, at=0.0, dur=1.6, side="top"):
        return self.add(shape, "fly_in", at, dur, side=side)

    def wipe(self, shape, at=0.0, dur=1.0, direction="left"):
        return self.add(shape, "wipe", at, dur, direction=direction)

    def fade_out(self, shape, at=0.0, dur=1.0):
        return self.add(shape, "fade_out", at, dur)

    def ken_burns(self, shape, at=0.0, dur=18.0, scale=1.07, drift=(0.0, 0.0)):
        return self.add(shape, "ken_burns", at, dur, scale=scale, drift=drift)

    def ken_burns_to(self, shape, at=0.0, dur=18.0, scale=1.07, drift=(0.0, 0.0)):
        """Ken Burns that ends at the shape's static geometry. Place the shape where the move ends
        (Deck._kb_to does it): it starts at 1/scale and -drift and grows/drifts into place."""
        return self.add(shape, "ken_burns_to", at, dur, scale=scale, drift=drift)

    def drift(self, shape, dx, dy=0.0, at=0.0, dur=24.0):
        return self.add(shape, "drift", at, dur, dx=dx, dy=dy)

    def path(self, shape, dx, dy=0.0, at=0.0, dur=2.0, ease=True):
        return self.add(shape, "path", at, dur, dx=dx, dy=dy, ease=ease)

    def end(self) -> float:
        """When the last non-persistent effect finishes (seconds)."""
        spans = [e.span() for e in self.effects if e.kind not in CAMERA]
        return max(spans, default=0.0)


# ----------------------------------------------------------------- XML builders
class _Ids:
    def __init__(self):
        self.n = 0

    def __call__(self):
        self.n += 1
        return self.n


def _tgt(spid):
    return f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'


def _set_vis(ids, spid, val="visible", delay=0):
    return (f'<p:set><p:cBhvr><p:cTn id="{ids()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="{delay}"/>'
            f'</p:stCondLst></p:cTn>{_tgt(spid)}<p:attrNameLst><p:attrName>style.visibility</p:attrName>'
            f'</p:attrNameLst></p:cBhvr><p:to><p:strVal val="{val}"/></p:to></p:set>')


def _anim_effect(ids, spid, filt, ms, transition="in"):
    return (f'<p:animEffect transition="{transition}" filter="{filt}"><p:cBhvr><p:cTn id="{ids()}" dur="{ms}"/>'
            f'{_tgt(spid)}</p:cBhvr></p:animEffect>')


def _anim(ids, spid, attr, v0, v1, ms):
    return (f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{ids()}" dur="{ms}" '
            f'fill="hold"/>{_tgt(spid)}<p:attrNameLst><p:attrName>{attr}</p:attrName></p:attrNameLst></p:cBhvr>'
            f'<p:tavLst><p:tav tm="0"><p:val><p:strVal val="{v0}"/></p:val></p:tav><p:tav tm="100000"><p:val>'
            f'<p:strVal val="{v1}"/></p:val></p:tav></p:tavLst></p:anim>')


def _scale(ids, spid, s, ms):
    v = int(round(s * 100000))
    return (f'<p:animScale><p:cBhvr><p:cTn id="{ids()}" dur="{ms}" fill="hold"/>{_tgt(spid)}</p:cBhvr>'
            f'<p:by x="{v}" y="{v}"/></p:animScale>')


def _motion(ids, spid, dx, dy, ms):
    return (f'<p:animMotion origin="layout" path="M 0 0 L {dx:.5f} {dy:.5f} E" pathEditMode="relative" '
            f'ptsTypes="AA"><p:cBhvr><p:cTn id="{ids()}" dur="{ms}" fill="hold"/>{_tgt(spid)}<p:attrNameLst>'
            f'<p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion>')


WIPE = {"left": (22, 8, "wipe(left)"), "right": (22, 2, "wipe(right)"), "up": (22, 4, "wipe(down)"),
        "down": (22, 1, "wipe(up)"), "center": (16, 42, "barn(outVertical)")}


def _effect_xml(ids, e: Effect, spid: int, grp: int) -> str:
    """One effect node: <p:par><p:cTn presetID ...>behaviours</p:cTn></p:par>."""
    ms = max(1, int(round(e.dur * 1000)))
    delay = int(round(e.at * 1000))
    o = e.opts
    pid = ids()
    attrs = ""
    iterate = ""
    if o.get("iterate"):
        t = {"word": "wd", "letter": "lt"}[o["iterate"]]
        iterate = f'<p:iterate type="{t}"><p:tmPct val="{int(o.get("gap", 0.15) * 100000)}"/></p:iterate>'
    k = e.kind
    if k == "fade":
        preset, cls, sub = 10, "entr", 0
        kids = _set_vis(ids, spid) + _anim_effect(ids, spid, "fade", ms)
    elif k == "rise":
        preset, cls, sub = 42, "entr", 0
        attrs = ' decel="100000"'
        kids = (_set_vis(ids, spid) + _anim_effect(ids, spid, "fade", ms)
                + _anim(ids, spid, "ppt_x", "#ppt_x", "#ppt_x", ms)
                + _anim(ids, spid, "ppt_y", f"#ppt_y+{o.get('dist', 0.025):.4f}", "#ppt_y", ms))
    elif k == "settle":
        preset, cls, sub = 53, "entr", 16
        attrs = ' decel="100000"'
        s = o.get("scale", 1.08)
        kids = (_set_vis(ids, spid) + _anim_effect(ids, spid, "fade", ms)
                + _anim(ids, spid, "ppt_w", f"#ppt_w*{s:.4f}", "#ppt_w", ms)
                + _anim(ids, spid, "ppt_h", f"#ppt_h*{s:.4f}", "#ppt_h", ms))
    elif k == "fly_in":
        preset, cls = 2, "entr"
        attrs = ' decel="100000"'
        side = o.get("side", "top")
        sub = {"top": 1, "bottom": 4, "left": 8, "right": 2}[side]
        if side in ("top", "bottom"):
            v0 = "0-#ppt_h/2" if side == "top" else "1+#ppt_h/2"
            kids = (_set_vis(ids, spid) + _anim(ids, spid, "ppt_x", "#ppt_x", "#ppt_x", ms)
                    + _anim(ids, spid, "ppt_y", v0, "#ppt_y", ms))
        else:
            v0 = "0-#ppt_w/2" if side == "left" else "1+#ppt_w/2"
            kids = (_set_vis(ids, spid) + _anim(ids, spid, "ppt_x", v0, "#ppt_x", ms)
                    + _anim(ids, spid, "ppt_y", "#ppt_y", "#ppt_y", ms))
    elif k == "wipe":
        preset, sub, filt = WIPE[o.get("direction", "left")]
        cls = "entr"
        attrs = ' decel="60000"'
        kids = _set_vis(ids, spid) + _anim_effect(ids, spid, filt, ms)
    elif k == "fade_out":
        preset, cls, sub = 10, "exit", 0
        kids = _anim_effect(ids, spid, "fade", ms, "out") + _set_vis(ids, spid, "hidden", ms - 1)
    elif k == "ken_burns":
        preset, cls, sub = 6, "emph", 0
        kids = _scale(ids, spid, o.get("scale", 1.07), ms)
    elif k == "ken_burns_to":          # from the move's start to the static geometry (verified, no snap)
        preset, cls, sub = 6, "emph", 0
        s = o.get("scale", 1.07)
        dx, dy = o.get("drift", (0.0, 0.0))
        kids = (_anim(ids, spid, "ppt_w", f"#ppt_w/{s:.5f}", "#ppt_w", ms)
                + _anim(ids, spid, "ppt_h", f"#ppt_h/{s:.5f}", "#ppt_h", ms)
                + _anim(ids, spid, "ppt_x", f"#ppt_x{-dx:+.5f}", "#ppt_x", ms)
                + _anim(ids, spid, "ppt_y", f"#ppt_y{-dy:+.5f}", "#ppt_y", ms))
    elif k in ("drift", "path"):
        preset, cls, sub = 0, "path", 0
        if k == "path" and o.get("ease", True):
            attrs = ' accel="50000" decel="50000"'
        kids = _motion(ids, spid, o.get("dx", 0.0), o.get("dy", 0.0), ms)
    else:
        raise ValueError(f"unknown effect kind {k!r}")
    return (f'<p:par><p:cTn id="{pid}" presetID="{preset}" presetClass="{cls}" presetSubtype="{sub}"{attrs} '
            f'fill="hold" grpId="{grp}" nodeType="withEffect"><p:stCondLst><p:cond delay="{delay}"/>'
            f'</p:stCondLst>{iterate}<p:childTnLst>{kids}</p:childTnLst></p:cTn></p:par>')


def _expand(effects):
    """ken_burns with drift = a scale effect plus a separate linear path effect (two entries)."""
    out = []
    for e in effects:
        out.append(e)
        if e.kind == "ken_burns":
            dx, dy = e.opts.get("drift", (0.0, 0.0))
            if dx or dy:
                out.append(Effect(e.shape, "drift", e.at, e.dur, {"dx": dx, "dy": dy}))
    return out


def write_timing(slide, effects) -> int:
    """Replace the slide's <p:timing> with these effects (all auto-start). Returns effect count."""
    sld = slide._element
    for old in sld.findall(P + "timing"):
        sld.remove(old)
    effects = sorted(_expand(effects), key=lambda e: e.at)
    if not effects:
        return 0
    ids = _Ids()
    root, main, click, group = ids(), ids(), ids(), ids()
    grp_count: dict[int, int] = {}
    nodes, builds = [], []
    for e in effects:
        spid = e.shape.shape_id
        g = grp_count.get(spid, 0)
        grp_count[spid] = g + 1
        nodes.append(_effect_xml(ids, e, spid, g))
        if e.shape._element.tag == P + "sp":            # text-capable shapes need a build entry
            builds.append(f'<p:bldP spid="{spid}" grpId="{g}" animBg="1"/>')
    xml = (f'<p:timing xmlns:p="{NS_P}" xmlns:a="{NS_A}"><p:tnLst><p:par>'
           f'<p:cTn id="{root}" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
           f'<p:seq concurrent="1" nextAc="none"><p:cTn id="{main}" dur="indefinite" nodeType="mainSeq">'
           f'<p:childTnLst><p:par><p:cTn id="{click}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>'
           f'<p:cond evt="onBegin" delay="0"><p:tn val="{main}"/></p:cond></p:stCondLst><p:childTnLst>'
           f'<p:par><p:cTn id="{group}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst>'
           f'<p:childTnLst>{"".join(nodes)}</p:childTnLst></p:cTn></p:par>'
           f'</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>'
           f'<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
           f'<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
           f'</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>'
           + (f'<p:bldLst>{"".join(builds)}</p:bldLst>' if builds else "") + '</p:timing>')
    timing = etree.fromstring(xml)
    _insert_after_transition(sld, timing)
    return len(nodes)


def _insert_after_transition(sld, el):
    anchor = None
    for child in sld:
        if child.tag in (P + "transition", f"{{{NS_MC}}}AlternateContent", P + "clrMapOvr", P + "cSld"):
            anchor = child
    anchor.addnext(el)


def set_advance(slide, seconds: float):
    """Auto-advance after `seconds` (movie mode). Clicks still advance too."""
    sld = slide._element
    ms = str(int(round(seconds * 1000)))
    trans = list(sld.iter(P + "transition"))
    if not trans:
        t = etree.SubElement(sld, P + "transition")
        anchor = sld.find(P + "clrMapOvr")
        if anchor is None:
            anchor = sld.find(P + "cSld")
        anchor.addnext(t)
        trans = [t]
    for t in trans:
        t.set("advTm", ms)


def slide_transition(slide) -> tuple[str | None, float]:
    """(kind, seconds) of a slide's transition as written by cinematic.set_transition."""
    sld = slide._element
    for t in sld.iter(P + "transition"):
        dur = None
        for k, v in t.attrib.items():
            if k.endswith("}dur"):
                dur = int(v) / 1000
        kids = [c.tag.split("}")[1] for c in t]
        kind = kids[0] if kids else None
        if kind == "morph" or any(c.tag.endswith("}morph") for c in t):
            kind = "morph"
        return kind, dur if dur is not None else 1.0
    return None, 0.0
