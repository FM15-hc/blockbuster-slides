"""Live, click-driven decks: somebody talks, and each press of theirs gives one finished result.

motion.py plays a slide by itself, like a film. Stage adds steps: step 0 plays by itself when the
slide comes in, and every click() opens a step that waits for a press. Inside a step all effects are
"With Previous" plus delays (seconds), so they stay editable in the Animation Pane.

    from cinematic import add_text
    from stage import LiveDeck, light_words
    deck = LiveDeck(style="epic", assets_dir="build/assets", letterbox=True)
    [s] = deck.chapter("img/forum.jpg", "I", "THE REPUBLIC")       # its own reveal is step 0
    law = add_text(s, "No one stands above the law", x, y, w, font="Garamond", size=30, align="left")
    st = deck.stage(s)
    st.click("the law").fade(law)                                   # press 1
    st.click("one word in the light").fade(light_words(s, law, ["above"]))      # press 2
    deck.save("talk.pptx")

On a slide of your own, without Deck: st = Stage(slide); ...; st.write().

Every Motion effect works inside a step (fade, rise, settle, fly_in, fade_out, ken_burns_to ...), plus:
  appear, vanish, wipe, wipe_out     at once, or uncovered along an edge (see SIDES)
  grow, move                         camera and objects; they end AWAY from where the shape rests
  settle_from, move_from, dolly_from the same moves ending AT rest: the ones to use before a Morph
  dolly                              several layers pushed in together about one point
  video, audio, jump, stop           media; jump is how music makes room for a talking clip
Helpers: light_words, table_rows, shade, dimmed, window, zoomed, disc, leave, still, add_video, add_audio, passage, split_clip,
preload, advance.

references/live.md says when to use what and what PowerPoint does with it (measured);
rehearse.py presses through the result in a real slide show.
"""
from __future__ import annotations

import copy
import io
import json
import os
import re
import subprocess
import sys
import tempfile

from lxml import etree
from PIL import Image, ImageDraw, ImageOps
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.util import Emu, Pt

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import cinematic  # noqa: E402
from cinematic import Deck, set_transition  # noqa: E402
from motion import (NS_A, NS_P, P, Effect, Motion, _anim, _anim_effect, _effect_xml, _expand, _Ids,  # noqa: E402
                    _insert_after_transition, _set_vis, _tgt, set_advance, slide_transition)

A = f"{{{NS_A}}}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

# wipe / wipe_out: where the picture is uncovered (covered) from -> preset, subtype, filter
SIDES = {"left": (22, 8, "wipe(left)"), "right": (22, 2, "wipe(right)"), "up": (22, 4, "wipe(down)"),
         "down": (22, 1, "wipe(up)"), "doors": (16, 37, "barn(outVertical)"), "shut": (16, 21, "barn(inVertical)"),
         "lids": (16, 42, "barn(outHorizontal)")}
ENTER = {"appear", "open", "fade", "rise", "settle", "fly_in", "wipe"}
EXIT = {"vanish", "close", "fade_out"}
AWAY = {"grow", "move", "ken_burns", "drift", "path"}              # they leave the shape off its resting place
OWN = {"appear", "vanish", "open", "close", "grow", "move", "settle_from", "play", "stop"}


class Step:
    def __init__(self, label):
        self.label, self.effects = label, []

    @property
    def length(self) -> float:
        return max((e.span() for e in self.effects), default=0.0)


class Stage(Motion):
    """The steps of one slide. skip=False (default): a press goes straight to the next step, even mid-effect.
    skip=True: a press while something runs jumps to the end of that step first; use it on a slide whose
    clip must not be lost to an early press."""

    def __init__(self, slide, skip=False):
        self.slide, self.skip = slide, skip
        self.steps = [Step("entrance")]
        self.media = []                                            # (picture, "video" | "audio", options)
        prs = slide.part.package.presentation_part.presentation
        self.size = prs.slide_width, prs.slide_height

    @property
    def effects(self):                                             # Motion.add() writes into the current step
        return self.steps[-1].effects

    def click(self, label=""):
        """Open the next step: everything after this waits for a press. The label is for cue sheets and errors."""
        self.steps.append(Step(label))
        return self

    # ---- entrances and exits, at the pace of a talk: the audience must not wait for the slide
    def appear(self, shape, at=0.0):
        return self.add(shape, "appear", at, 0.001)

    def vanish(self, shape, at=0.0):
        return self.add(shape, "vanish", at, 0.001)

    def fade(self, shape, at=0.0, dur=0.4, iterate=None, gap=0.15):
        return super().fade(shape, at, dur, iterate, gap)

    def fade_out(self, shape, at=0.0, dur=0.35):
        return super().fade_out(shape, at, dur)

    def wipe(self, shape, at=0.0, dur=0.45, direction="left"):
        return self.add(shape, "open", at, dur, side=direction)

    def wipe_out(self, shape, at=0.0, dur=0.45, direction="left"):
        return self.add(shape, "close", at, dur, side=direction)

    # ---- camera. accel / decel: the share of the time spent speeding up / slowing down
    def grow(self, shape, scale, at=0.0, dur=1.0, accel=0.0, decel=0.0, sy=None):
        """To scale x its size, about its own centre."""
        return self.add(shape, "grow", at, dur, sx=scale, sy=scale if sy is None else sy, accel=accel, decel=decel)

    def move(self, shape, dx, dy=0.0, at=0.0, dur=1.0, accel=0.0, decel=0.0):
        """By (dx, dy), in fractions of the slide."""
        return self.add(shape, "move", at, dur, dx=dx, dy=dy, accel=accel, decel=decel)

    def move_from(self, shape, dx, dy=0.0, at=0.0, dur=1.0, accel=0.0, decel=0.0):
        """Starts displaced by (dx, dy) and ends where the shape rests."""
        return self.add(shape, "move", at, dur, dx=0.0, dy=0.0, x0=dx, y0=dy, accel=accel, decel=decel)

    def settle_from(self, shape, scale=1.0, dx=0.0, dy=0.0, at=0.0, dur=6.0, accel=0.0, decel=1.0):
        """Starts scale x larger and displaced, and ends exactly where the shape rests, so a Morph or a cut
        afterwards finds it where the camera stopped."""
        return self.add(shape, "settle_from", at, dur, s=scale, dx=dx, dy=dy, accel=accel, decel=decel)

    def dolly(self, shapes, k, about=(0.5, 0.5), at=0.0, dur=6.0, accel=0.1, decel=0.9):
        """The camera moves in by k on the point `about` (slide fractions): all layers grow together and stay aligned."""
        for sh in shapes:
            dx, dy = self._shift(sh, k, about)
            self.grow(sh, k, at, dur, accel, decel)
            if abs(dx) + abs(dy) > 1e-5:
                self.move(sh, dx, dy, at, dur, accel, decel)
        return self

    def dolly_from(self, shapes, k, about=(0.5, 0.5), at=0.0, dur=6.0, accel=0.0, decel=1.0):
        """The same camera pulling back from k to the resting picture."""
        for sh in shapes:
            self.settle_from(sh, k, *self._shift(sh, k, about), at, dur, accel, decel)
        return self

    def _shift(self, sh, k, about):
        w, h = self.size
        return ((k - 1) * ((sh.left + sh.width / 2) / w - about[0]), (k - 1) * ((sh.top + sh.height / 2) / h - about[1]))

    # ---- media
    def video(self, pic, at=0.0, length=None, volume=100, mute=False):
        """Play a clip of this slide. length: how long the step counts as running (default: the whole clip)."""
        self.media.append((pic, "video", dict(volume=volume, mute=mute)))
        return self.add(pic, "play", at, length or getattr(pic, "seconds", 0) or 0.001)

    def audio(self, pic, at=0.0, volume=50, slides: int | str = 1, loop=False, start=0.0):
        """Play a sound. slides: how many slides it lasts, this one included, or "all". PowerPoint ends it when the
        show leaves that range, and NOTHING on a later slide can end it sooner: see jump()."""
        self.media.append((pic, "audio", dict(volume=volume, slides=999 if slides == "all" else slides, loop=loop)))
        return self.add(pic, "play", at, 0.001, start=float(start))

    def jump(self, pic, to, at=0.0):
        """A sound that is playing and belongs to THIS slide goes on from second `to` of its own file. With a silence
        inside the file, music stops for a clip and comes back by itself (score.py cuts such a file)."""
        return self.add(pic, "play", at, 0.001, start=float(to))

    def stop(self, pic, at=0.0):
        """Stop a clip or a sound of this slide."""
        return self.add(pic, "stop", at, 0.001)

    # ---- writing
    def _check(self, before):
        """PowerPoint hides a shape from the start only if its FIRST effect is an entrance."""
        last = {e.shape.shape_id: e.kind for e in before}
        for step in self.steps:
            for e in sorted(step.effects, key=lambda e: e.at):
                i = e.shape.shape_id
                if e.kind in ENTER and i in last and last[i] not in EXIT:
                    raise ValueError(f"{e.name!r}, step {step.label!r}: an entrance after another effect. The shape would be visible "
                                     "from the start. Give it its entrance first, or use a copy of the shape")
                last[i] = e.kind
        for step in self.steps[1:]:
            if not step.effects:
                raise ValueError(f"step {step.label!r} is empty: a press would seem to do nothing")

    def write(self, before=()) -> int:
        """Write the slide's <p:timing>. before: effects that open step 0 (a recipe's own). Returns the effect count."""
        sld = self.slide._element
        for old in sld.findall(P + "timing"):
            sld.remove(old)
        before = list(before)
        self._check(before)
        steps = [(True, before + self.steps[0].effects)] if before or self.steps[0].effects else []
        steps += [(False, s.effects) for s in self.steps[1:]]
        if not steps and not self.media:
            return 0
        ids = _Ids()
        root, main = ids(), ids()
        pars, builds, count, total = [], [], {}, 0
        for auto, effects in steps:
            outer, inner, nodes = ids(), ids(), []
            for e in sorted(_expand(effects), key=lambda e: e.at):
                spid = e.shape.shape_id
                g = count.get(spid, 0)
                if e.kind not in ("play", "stop"):
                    count[spid] = g + 1
                    if e.shape._element.tag == P + "sp":
                        builds.append(f'<p:bldP spid="{spid}" grpId="{g}" animBg="1"/>')
                x = (_own_xml if e.kind in OWN else _effect_xml)(ids, e, spid, g)
                if not auto and not nodes:                         # the step's first effect is the one that waits
                    x = x.replace('nodeType="withEffect"', 'nodeType="clickEffect"', 1)
                nodes.append(x)
            total += len(nodes)
            begin = f'<p:cond evt="onBegin" delay="0"><p:tn val="{main}"/></p:cond>' if auto else ""
            pars.append(f'<p:par><p:cTn id="{outer}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>{begin}</p:stCondLst>'
                        f'<p:childTnLst><p:par><p:cTn id="{inner}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst>'
                        f'<p:childTnLst>{"".join(nodes)}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>')
        seq = ""
        if pars:
            on = lambda evt: f'<p:cond evt="{evt}" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond>'
            seq = (f'<p:seq concurrent="1" nextAc="{"seek" if self.skip else "none"}"><p:cTn id="{main}" dur="indefinite" '
                   f'nodeType="mainSeq"><p:childTnLst>{"".join(pars)}</p:childTnLst></p:cTn>'
                   f'<p:prevCondLst>{on("onPrev")}</p:prevCondLst><p:nextCondLst>{on("onNext")}</p:nextCondLst></p:seq>')
        media = "".join(_media_xml(ids, *m) for m in self.media)
        _insert_after_transition(sld, etree.fromstring(
            f'<p:timing xmlns:p="{NS_P}" xmlns:a="{NS_A}"><p:tnLst><p:par><p:cTn id="{root}" dur="indefinite" restart="never" '
            f'nodeType="tmRoot"><p:childTnLst>{seq}{media}</p:childTnLst></p:cTn></p:par></p:tnLst>'
            + (f'<p:bldLst>{"".join(builds)}</p:bldLst>' if builds else "") + "</p:timing>"))
        return total


def _own_xml(ids, e, spid, grp) -> str:
    ms, o, k, pid = max(1, round(e.dur * 1000)), e.opts, e.kind, ids()
    ease, group = "", f' grpId="{grp}"'
    if k in ("play", "stop"):
        cls, sub, group = "mediacall", 0, ""
        preset, call = (1, f'playFrom({o.get("start", 0.0)})') if k == "play" else (3, "stop")
        kids = f'<p:cmd type="call" cmd="{call}"><p:cBhvr><p:cTn id="{ids()}" dur="{ms}" fill="hold"/>{_tgt(spid)}</p:cBhvr></p:cmd>'
    elif k in ("appear", "vanish"):
        preset, sub, cls = 1, 0, "entr" if k == "appear" else "exit"
        kids = _set_vis(ids, spid, "visible" if k == "appear" else "hidden")
    elif k == "open":
        (preset, sub, filt), cls = SIDES[o["side"]], "entr"
        kids = _set_vis(ids, spid) + _anim_effect(ids, spid, filt, ms)
    elif k == "close":
        (preset, sub, filt), cls = SIDES[o["side"]], "exit"
        kids = _anim_effect(ids, spid, filt, ms, "out") + _set_vis(ids, spid, "hidden", ms - 1)
    else:
        ease = "".join(f' {a}="{int(o[a] * 100000)}"' for a in ("accel", "decel") if o.get(a))
        preset, cls, sub = (0, "path", 0) if k == "move" else (6, "emph", 0)
        if k == "grow":
            kids = (f'<p:animScale><p:cBhvr><p:cTn id="{ids()}" dur="{ms}" fill="hold"/>{_tgt(spid)}</p:cBhvr>'
                    f'<p:by x="{round(o["sx"] * 100000)}" y="{round(o["sy"] * 100000)}"/></p:animScale>')
        elif k == "move":
            kids = (f'<p:animMotion origin="layout" path="M {o.get("x0", 0):.6f} {o.get("y0", 0):.6f} L {o["dx"]:.6f} {o["dy"]:.6f} E" '
                    f'pathEditMode="relative" ptsTypes="AA"><p:cBhvr><p:cTn id="{ids()}" dur="{ms}" fill="hold"/>{_tgt(spid)}'
                    f'<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion>')
        else:                                                      # settle_from
            kids = ""
            if abs(o["s"] - 1) > 1e-6:
                kids = (_anim(ids, spid, "ppt_w", f'#ppt_w*{o["s"]:.5f}', "#ppt_w", ms)
                        + _anim(ids, spid, "ppt_h", f'#ppt_h*{o["s"]:.5f}', "#ppt_h", ms))
            kids += (_anim(ids, spid, "ppt_x", f'#ppt_x{o["dx"]:+.5f}', "#ppt_x", ms)
                     + _anim(ids, spid, "ppt_y", f'#ppt_y{o["dy"]:+.5f}', "#ppt_y", ms))
    return (f'<p:par><p:cTn id="{pid}" presetID="{preset}" presetClass="{cls}" presetSubtype="{sub}"{ease} fill="hold"{group} '
            f'nodeType="withEffect"><p:stCondLst><p:cond delay="{round(e.at * 1000)}"/></p:stCondLst><p:childTnLst>{kids}'
            f'</p:childTnLst></p:cTn></p:par>')


def _media_xml(ids, pic, kind, o) -> str:
    mute = ' mute="1"' if o.get("mute") else ""
    head = f'vol="{int(o["volume"] * 1000)}"{mute}'
    wait = '<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>'
    if kind == "video":
        return (f'<p:video><p:cMediaNode {head}><p:cTn id="{ids()}" fill="hold" display="0">{wait}</p:cTn>{_tgt(pic.shape_id)}'
                f'</p:cMediaNode></p:video>')
    num = f' numSld="{o["slides"]}"' if o["slides"] != 1 else ""
    rep = ' repeatCount="indefinite"' if o["loop"] else ""
    return (f'<p:audio><p:cMediaNode {head}{num} showWhenStopped="0"><p:cTn id="{ids()}"{rep} fill="hold" display="0">{wait}'
            f'<p:endCondLst><p:cond evt="onStopAudio" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst></p:cTn>'
            f'{_tgt(pic.shape_id)}</p:cMediaNode></p:audio>')


# ------------------------------------------------------------------ the deck
class LiveDeck(Deck):
    """A Deck that somebody presents. deck.stage(slide) adds presses to any slide; recipes keep their reveal as step 0."""

    def __init__(self, *args, **kw):
        if kw.get("autoplay"):
            raise ValueError("a live deck waits for its presenter; for a film use Deck(autoplay=True)")
        super().__init__(*args, **kw)
        self._stages: dict[int, Stage] = {}

    def stage(self, slide, skip=None) -> Stage:
        st = self._stages.setdefault(slide.slide_id, Stage(slide))
        if skip is not None:
            st.skip = skip
        return st

    def score(self, talk, voice=None, video=None, lead=70.0, volume=50):
        """Music under the whole talk, silent for the clip on slide `video`. Call it when every slide is there.

        talk   plays from slide 1 to the slide before `video` (to the end without one), in a loop
        voice  starts when `video` comes in. The press that starts the clip sends it to second `lead` of its file, where
               score.py left a silence as long as the clip; after it the music returns and lasts to the last slide,
               whatever has been pressed in the meantime."""
        slides = list(self.prs.slides)
        at = next((i for i, s in enumerate(slides) if video is not None and s.slide_id == video.slide_id), None)
        if at != 0:
            first, a = self.stage(slides[0]), add_audio(slides[0], talk, "Music")
            first.media.append((a, "audio", dict(volume=volume, slides=at or 999, loop=True)))
            first.steps[0].effects.append(Effect(a, "play", 0.05, 0.001, dict(start=0.0)))         # step 0: no press needed
        if at is None:
            return
        st = self.stage(video)
        clips = {id(p) for p, kind, _ in st.media if kind == "video"}
        step = next((s for s in st.steps if any(e.kind == "play" and id(e.shape) in clips for e in s.effects)), None)
        if step is None:
            raise ValueError("no step of that slide plays a clip: add the clip before calling score()")
        when = next(e.at for e in step.effects if e.kind == "play" and id(e.shape) in clips)
        b = add_audio(video, voice, "Music, after the clip")
        st.media.append((b, "audio", dict(volume=volume, slides=len(slides) - at, loop=False)))
        st.steps[0].effects.append(Effect(b, "play", 0.0, 0.001, dict(start=0.0 if step is not st.steps[0] else float(lead))))
        if step is not st.steps[0]:
            step.effects.append(Effect(b, "play", when, 0.001, dict(start=float(lead))))

    def cues(self) -> list:
        """Every press of the talk in order, for the presenter's cue sheet: [(slide, what it brings, seconds until that has
        finished)]. The last press of a slide brings the next slide, and the ones that move on by themselves with it."""
        slides, rows = list(self.prs.slides), []
        auto = [next((int(t.get("advTm")) / 1000 for t in s._element.iter(P + "transition") if t.get("advTm")), None) for s in slides]
        for i, s in enumerate(slides):
            st = self._stages.get(s.slide_id)
            for step in st.steps[1:] if st else ():
                rows.append((i + 1, step.label, max((e.span() for e in step.effects if e.kind not in AWAY and e.kind != "settle_from"), default=0.0)))
            if i + 1 == len(slides) or auto[i] is not None:
                continue
            to, seconds = i, 0.0
            while to == i or (auto[to] is not None and to + 1 < len(slides)):
                seconds += auto[to] or 0.0
                to += 1
                kind, dur = slide_transition(slides[to])
                seconds += dur if kind else 0.0
            rows.append((i + 1, f"slide {i + 2}" + (f", then {to + 1} by itself" if to > i + 1 else ""), seconds))
        return rows

    def _warn(self):
        """Moves and entrances that a Morph would spoil. It starts and ends at resting places, not where an effect left a shape."""
        slides = list(self.prs.slides)
        names = [{sh.name for sh in s.shapes if sh.name.startswith("!!")} for s in slides]
        morph = [slide_transition(s)[0] == "morph" for s in slides] + [False]
        for i, s in enumerate(slides):
            st = self._stages.get(s.slide_id)
            if st is None:
                continue
            for step in st.steps:
                for e in step.effects:
                    if morph[i + 1] and e.name in names[i + 1] and e.kind in AWAY and not (e.kind == "move" and "x0" in e.opts):
                        print(f"! slide {i + 1}, {e.name!r}: {e.kind} ends away from the resting place, and the Morph to slide {i + 2} "
                              "starts from there: a jump. Use settle_from / dolly_from / move_from", file=sys.stderr)
                    if morph[i] and i and step is st.steps[0] and e.kind in ENTER and e.name in names[i - 1]:
                        print(f"! slide {i + 1}, {e.name!r}: Morph carries it in, and its entrance hides it first", file=sys.stderr)

    def save(self, path: str):
        self._warn()
        _no_media_controls(self.prs)
        if not self.motion:                                        # static recipes, but the presses stay
            for st in self._stages.values():
                st.write()
            return super().save(path)
        plain = cinematic.write_timing

        def write(slide, effects):
            st = self._stages.get(slide.slide_id)
            return plain(slide, effects) if st is None else st.write(effects)

        cinematic.write_timing = write
        try:
            return super().save(path)
        finally:
            cinematic.write_timing = plain


def _no_media_controls(prs):
    """No play bar when the mouse passes over a clip during the show."""
    part = next((p for p in prs.part.package.iter_parts() if str(p.partname) == "/ppt/presProps.xml"), None)
    if part is None or b"showMediaCtrls" in part.blob:
        return
    root = etree.fromstring(part.blob)
    show = root.find(P + "showPr")
    if show is None:
        show = etree.fromstring(f'<p:showPr xmlns:p="{NS_P}" showNarration="1"><p:present/><p:sldAll/></p:showPr>')
        root.insert(0, show)
    ext = show.find(P + "extLst")
    if ext is None:
        ext = etree.SubElement(show, P + "extLst")
    ext.append(etree.fromstring(f'<p:ext xmlns:p="{NS_P}" uri="{{2FDB2607-1784-4EEB-B798-7EB5836EED8A}}"><p14:showMediaCtrls '
                                'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" val="0"/></p:ext>'))
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


# ------------------------------------------------------------------ clips
def probe(clip) -> dict:
    """frames, fps, seconds and the colour matrix PowerPoint will use for a clip."""
    r = subprocess.run(["ffprobe", "-v", "error", "-select_streams", "v:0", "-count_packets", "-show_entries",
                        "stream=nb_read_packets,r_frame_rate,height,color_space", "-of", "json", clip], capture_output=True, check=True)
    s = json.loads(r.stdout)["streams"][0]
    a, b = s["r_frame_rate"].split("/")
    frames, fps = int(s["nb_read_packets"]), int(a) / int(b)
    old = s.get("color_space") in ("smpte170m", "bt470bg") or (s.get("color_space") in (None, "unknown") and s["height"] < 720)
    return dict(frames=frames, fps=fps, seconds=frames / fps, matrix="smpte170m" if old else "bt709")


def still(clip, n=0, out=None) -> str:
    """Frame n (-1 = the last) as a picture with the colours PowerPoint shows, so clip and still can swap unseen."""
    info = probe(clip)
    n = n if n >= 0 else info["frames"] + n
    out = out or f"{os.path.splitext(clip)[0]}_f{n}.jpg"
    raw = subprocess.run(["ffmpeg", "-v", "error", "-i", clip, "-vf", f"select=eq(n\\,{n}),scale=in_color_matrix={info['matrix']}"
                          ":in_range=tv:out_range=pc,format=rgb24", "-frames:v", "1", "-f", "image2pipe", "-c:v", "ppm", "-"],
                         capture_output=True, check=True).stdout
    with tempfile.TemporaryFile() as f:
        f.write(raw)
        f.seek(0)
        Image.open(f).convert("RGB").save(out, quality=95, subsampling=0)
    return out


def split_clip(clip, marks, out_dir) -> list[str]:
    """Cut one long camera move into pieces for consecutive slides. marks: the frame where each next piece begins."""
    info = probe(clip)
    os.makedirs(out_dir, exist_ok=True)
    stem, cuts, out = os.path.splitext(os.path.basename(clip))[0], [0, *marks, info["frames"]], []
    for i, (a, b) in enumerate(zip(cuts, cuts[1:]), 1):
        out.append(os.path.join(out_dir, f"{stem}_{i}.mp4"))
        subprocess.run(["ffmpeg", "-v", "error", "-y", "-i", clip, "-vf", f"trim=start_frame={a}:end_frame={b},setpts=PTS-STARTPTS,"
                        f"scale=in_color_matrix={info['matrix']}:out_color_matrix=bt709:in_range=tv:out_range=tv,format=yuv420p", "-an",
                        "-c:v", "libx264", "-profile:v", "high", "-crf", "17", "-preset", "slow", "-g", "10", "-colorspace", "bt709",
                        "-color_primaries", "bt709", "-color_trc", "bt709", "-movflags", "+faststart", out[-1]], check=True)
    return out


def add_video(slide, path, x, y, w, h, name="Clip", poster=None, descr=""):
    """An embedded clip with its own first frame as the poster. No click trigger: a press belongs to the slide."""
    pic = slide.shapes.add_movie(path, Emu(int(x)), Emu(int(y)), Emu(int(w)), Emu(int(h)), poster_frame_image=poster or still(path),
                                 mime_type="video/mp4")
    _drop_timing(slide)
    _label(pic, name, descr or name)
    pic.seconds = probe(path)["seconds"]
    return pic


def passage(stage: Stage, clip, name="Passage", mute=True) -> str:
    """A slide of its own that carries the audience from one picture to the next: the clip fills it, plays by itself, and the
    show goes on by itself, so the next press belongs to the next slide. Returns a still of the last frame: fill the next
    slide with it and the cut cannot be seen. The slide before should end on still(clip)."""
    w, h = stage.size
    info = probe(clip)
    seconds = (info["frames"] - 1) / info["fps"]                   # one spare frame moves on while PowerPoint changes slide
    v = add_video(stage.slide, clip, 0, 0, w, h, name)
    stage.video(v, length=seconds - 0.2, mute=mute)                # the advance waits for running effects: end just before it
    set_transition(stage.slide, "none")
    advance(stage.slide, seconds)
    return still(clip, -1)


def advance(slide, seconds, click=False):
    """The slide moves on by itself after `seconds`. click=False: a press cannot skip it (bridges, passages)."""
    set_advance(slide, seconds)
    for t in slide._element.iter(P + "transition"):
        t.set("advClick", "1" if click else "0")


def preload(slide, source):
    """Put the pictures of `source` (a later slide) at the very back of this one, where its own full picture or clip covers
    them: PowerPoint decodes them now, and the change to `source` does not stall."""
    tree, n = slide.shapes._spTree, 2
    for pic in [sh for sh in source.shapes if sh._element.tag == P + "pic" and not sh._element.findall(".//" + A + "videoFile")
                and not sh._element.findall(".//" + A + "audioFile")]:
        el = copy.deepcopy(pic._element)
        blip = el.find(".//" + A + "blip")
        for c in list(blip):
            if c.tag == A + "extLst":
                blip.remove(c)
        blip.set(R + "embed", slide.part.relate_to(source.part.related_part(blip.get(R + "embed")), RT.IMAGE))
        c = el.find(".//" + P + "cNvPr")
        c.set("id", str(_free_id(slide)))
        c.set("name", "preload: " + pic.name.lstrip("!"))          # without !!: no Morph may pick it up
        _decorative(el)
        tree.insert(n, el)
        n += 1


# ------------------------------------------------------------------ sound
def add_audio(slide, path, name="Sound", descr=""):
    """An embedded sound. Its speaker icon stands right of the slide: easy to find in the editor, never in the show."""
    mime = {".mp3": "audio/mpeg", ".wav": "audio/wav"}.get(os.path.splitext(path)[1].lower(), "audio/mp4")
    w = slide.part.package.presentation_part.presentation.slide_width
    n = sum(1 for _ in slide._element.iter(A + "audioFile"))
    size = 457200
    pic = slide.shapes.add_movie(path, Emu(w + 254000), Emu(254000 + n * (size + 127000)), size, size, poster_frame_image=_speaker(), mime_type=mime)
    _drop_timing(slide)
    _label(pic, name, descr or f"Sound: {name}")
    vf = pic._element.find(".//" + A + "videoFile")
    old = vf.get(R + "link")
    af = etree.Element(A + "audioFile")
    af.set(R + "link", slide.part.relate_to(slide.part.related_part(old), RT.AUDIO))
    vf.getparent().replace(vf, af)
    slide.part.drop_rel(old)
    return pic


def _speaker() -> str:
    path = os.path.join(tempfile.gettempdir(), "cinematic_speaker.png")
    if not os.path.exists(path):
        im = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
        d, light = ImageDraw.Draw(im), (233, 184, 114, 255)
        d.rounded_rectangle((16, 16, 784, 784), 144, fill=(20, 24, 32, 255))
        d.polygon([(160, 312), (264, 312), (408, 184), (408, 616), (264, 488), (160, 488)], fill=light)
        for r in (120, 216):
            d.arc((408 - r, 400 - r, 408 + r, 400 + r), -48, 48, fill=light, width=44)
        im.resize((200, 200), Image.Resampling.LANCZOS).save(path)
    return path


# ------------------------------------------------------------------ words and windows
def light_words(slide, box, words, color="E9B872", underline=False, name=None):
    """A copy of a text box in which only `words` show, in another colour. Fade it in: the words light up in place.
    (PowerPoint's own text-colour effect cannot recolour part of a box.) Underline them too if colour alone must not
    carry the meaning. A word may cross runs; only its first occurrence in the box is lit."""
    el = copy.deepcopy(box._element)
    todo = [words] if isinstance(words, str) else list(words)
    for p in el.iter(A + "p"):
        runs = [r for r in p if r.tag == A + "r"]
        text = "".join(r.find(A + "t").text or "" for r in runs)
        spans = []
        for w in list(todo):
            if w in text:
                spans.append((text.index(w), text.index(w) + len(w)))
                todo.remove(w)
        at = 0
        for r in runs:
            t = r.find(A + "t").text or ""
            cuts = sorted({0, len(t), *(min(max(v - at, 0), len(t)) for s in spans for v in s)})
            for a, b in zip(cuts, cuts[1:]):
                part = copy.deepcopy(r)
                part.find(A + "t").text = t[a:b]
                _paint(part, color, any(s <= at + a and at + b <= e for s, e in spans), underline)
                r.addprevious(part)
            p.remove(r)
            at += len(t)
    if todo:
        raise ValueError(f"not in the text of {box.name!r}: {todo}")
    c = el.find(".//" + P + "cNvPr")
    c.set("id", str(_free_id(slide)))
    c.set("name", name or box.name.lstrip("!") + " in the light")
    _decorative(el)
    box._element.addnext(el)
    return next(sh for sh in slide.shapes if sh._element is el)


def _paint(run, color, lit, underline):
    rpr = run.find(A + "rPr")
    if rpr is None:
        rpr = etree.Element(A + "rPr")
        run.insert(0, rpr)
    for tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "effectLst", "effectDag", "highlight"):
        for old in rpr.findall(A + tag):
            rpr.remove(old)
    fill = etree.Element(A + "solidFill")
    clr = etree.SubElement(fill, A + "srgbClr", val=color)
    if not lit:
        etree.SubElement(clr, A + "alpha", val="0")
    elif underline:
        rpr.set("u", "sng")
    ln = rpr.find(A + "ln")
    if ln is not None:
        rpr.remove(ln)                                             # an outline would draw the hidden words
    rpr.insert(0, fill)


def shade(slide, width=0.62, opacity=0.66, color="000000", side="left", name="!!Shade"):
    """Darkness under the words that is gone before it reaches the subject, so a full picture can stay bright. Fade it in
    when the slide starts on a clip's last frame. The !! name holds it still through a Morph between two such slides."""
    prs = slide.part.package.presentation_part.presentation
    w = prs.slide_width * width
    box = cinematic._plain_shape(slide, MSO_SHAPE.RECTANGLE, 0 if side == "left" else prs.slide_width - w, 0, w, prs.slide_height, color, opacity, name)
    stops = [(0, opacity), (48, opacity * 0.65), (100, 0.0)]
    if side != "left":
        stops = [(100 - p, o) for p, o in reversed(stops)]
    solid = box._element.spPr.find(A + "solidFill")
    solid.getparent().replace(solid, etree.fromstring(
        f'<a:gradFill xmlns:a="{NS_A}" rotWithShape="1"><a:gsLst>' + "".join(
            f'<a:gs pos="{p * 1000}"><a:srgbClr val="{color}"><a:alpha val="{round(o * 100000)}"/></a:srgbClr></a:gs>' for p, o in stops)
        + '</a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>'))
    return box


def leave(stage: Stage, shapes, dur=0.3):
    """Words of the slide before that this slide does not keep: copies of them fade out as it begins. At a cut (a passage)
    they would vanish in one frame."""
    for sh in shapes:
        el = copy.deepcopy(sh._element)
        if el.tag != P + "sp":
            raise ValueError(f"{sh.name!r} is not text or a plain shape")
        c = el.find(".//" + P + "cNvPr")
        c.set("id", str(_free_id(stage.slide)))
        c.set("name", "leaving: " + sh.name.lstrip("!"))
        _decorative(el)
        stage.slide.shapes._spTree.append(el)
        copy_ = next(x for x in stage.slide.shapes if x._element is el)
        stage.steps[0].effects.append(Effect(copy_, "fade_out", 0.0, float(dur), {}))


def _visible(path, ratio, focus):
    """(x, y, w, h), as fractions of the picture: what is seen of it when add_picture() fills a frame of that ratio."""
    with Image.open(path) as im:
        r = im.width / im.height
    if abs(r - ratio) <= 1e-3:
        return 0.0, 0.0, 1.0, 1.0
    w, h = min(1.0, ratio / r), min(1.0, r / ratio)
    return (1 - w) * focus[0], (1 - h) * focus[1], w, h


def window(slide, path, x, y, w, h, centre=None, name="!!Window", circle=False, focus=(0.5, 0.5)):
    """A frame at (x, y, w, h) showing, at its real size, part of a picture that would fill the whole slide: the part behind
    the frame, or the one around `centre` (slide fractions). Give the next slide the same picture, full size or in a frame
    larger than the slide (circle=True: an iris), under the same !! name, and Morph opens the window on a picture that
    stands still. What surrounds the window must be on the next slide too, behind it, under its own !! name: whatever has
    no partner fades to the background colour meanwhile. zoomed() gives it the place that makes the camera go through.
    focus: the same as in add_picture() for the full picture, when the photo is not as wide as the slide."""
    prs = slide.part.package.presentation_part.presentation
    sw, sh = prs.slide_width, prs.slide_height
    cx, cy = centre or ((x + w / 2) / sw, (y + h / 2) / sh)
    crop = cx - w / sw / 2, cy - h / sh / 2, 1 - cx - w / sw / 2, 1 - cy - h / sh / 2
    if centre and min(crop) < -1e-6:                               # without `centre` only what lies off the slide is empty
        raise ValueError("the window looks past the edge of the picture: move `centre`")
    vx, vy, vw, vh = _visible(path, sw / sh, focus)
    pic = slide.shapes.add_picture(path, Emu(int(x)), Emu(int(y)), Emu(int(w)), Emu(int(h)))
    pic.crop_left, pic.crop_top = vx + vw * crop[0], vy + vh * crop[1]
    pic.crop_right, pic.crop_bottom = 1 - vx - vw * (1 - crop[2]), 1 - vy - vh * (1 - crop[3])
    if circle:
        pic.auto_shape_type = MSO_SHAPE.OVAL
    _label(pic, name, "")
    return pic


def zoomed(slide, k, x, y):
    """(x, y, w, h) of a full-slide picture enlarged k times about the point (x, y): the camera comes closer to that point."""
    prs = slide.part.package.presentation_part.presentation
    return x * (1 - k), y * (1 - k), prs.slide_width * k, prs.slide_height * k


def disc(slide, path, cx, cy, r, name="!!Disc", focus=(0.5, 0.5), cut_from=None):
    """A round object cut out of a picture that fills the slide, lying exactly on top of it, so nobody sees it. A disc with
    the same name on the next slide makes a match cut: Morph carries one to the other and dissolves them, and the shield
    turns into a coin. There, fade the full picture in under it, then vanish the disc.
    cut_from: the full picture on this slide. The object is painted out of it, so that no second one stays behind, fading,
    when Morph carries the disc away.
    It is cut from the file on purpose: a crop made by PowerPoint slides across its picture during a Morph, and the object
    drifts out of its circle."""
    prs = slide.part.package.presentation_part.presentation
    vx, vy, vw, vh = _visible(path, prs.slide_width / prs.slide_height, focus)
    with Image.open(path) as im:
        x0, y0, kx, ky = im.width * vx, im.height * vy, im.width * vw / prs.slide_width, im.height * vh / prs.slide_height
        whole = im.convert("RGB")
    box = [x0 + (cx - r) * kx, y0 + (cy - r) * ky, x0 + (cx + r) * kx, y0 + (cy + r) * ky]
    files = [io.BytesIO(), io.BytesIO()]
    whole.crop([round(v) for v in box]).save(files[0], "JPEG", quality=95, subsampling=0)
    if cut_from is not None:                                       # 2 px inside the edge: at rest no dark ring shows
        ImageDraw.Draw(whole).ellipse([box[0] + 2, box[1] + 2, box[2] - 2, box[3] - 2], fill=(0, 0, 0))
        whole.save(files[1], "JPEG", quality=95, subsampling=0)
        blip = cut_from._element.find(".//" + A + "blip")
        old = blip.get(R + "embed")
        blip.set(R + "embed", slide.part.get_or_add_image_part(files[1])[1])
        if f'"{old}"' not in etree.tostring(slide._element).decode():
            slide.part.drop_rel(old)                               # nobody shows the untouched photo any more
    pic = slide.shapes.add_picture(files[0], Emu(int(cx - r)), Emu(int(cy - r)), Emu(int(2 * r)), Emu(int(2 * r)))
    pic.auto_shape_type = MSO_SHAPE.OVAL
    _label(pic, name, "")
    _decorative(pic._element)
    return pic


def dimmed(path, opacity=0.45, bg="000000", out=None) -> str:
    """A copy of the photo as it looks at that opacity on the background, but opaque. Wherever a picture has to hide
    something (table_rows) or travel (reel.py, window), a see-through one gives away what lies behind it."""
    im = ImageOps.exif_transpose(Image.open(path)).convert("RGB")
    out = out or f"{os.path.splitext(path)[0]}_dim{round(opacity * 100)}.jpg"
    Image.blend(Image.new("RGB", im.size, "#" + bg), im, opacity).save(out, quality=95, subsampling=0)
    return out


def table_rows(stage: Stage, picture, rows, x, y, widths, heights, font="Garamond", size=24, color="EFE4CC", accent="E9B872",
               rule="B9AD98", at=0.0, focus=(0.5, 0.5), name="Table"):
    """A real, editable table in the look of the deck: no fill, a thin rule under every row. The header (rows[0]) comes with
    the current step. PowerPoint animates a table only as a whole, so every other row waits under a cover, a crop of
    `picture`, the opaque picture that fills this slide with nothing dark on top of it (see dimmed()). Returns the covers:
        for i, cover in enumerate(covers, 1): st.click(f"row {i}").wipe_out(cover)
    heights: one for all rows, or a list. It must fit the text: PowerPoint would make a row higher, and its cover would not."""
    slide, pt = stage.slide, cinematic.PT
    heights = [heights] * len(rows) if isinstance(heights, (int, float)) else list(heights)
    font = cinematic.pick_font(font, " ".join(t for row in rows for t in row))
    for i, row in enumerate(rows):
        need = max(cinematic.text_height(t, font, size, w - 16 * pt) for t, w in zip(row, widths)) + 8 * pt
        if need > heights[i]:
            raise ValueError(f"row {i} of the table needs {need / cinematic.IN:.2f} in for its text and has {heights[i] / cinematic.IN:.2f}")
    frame = slide.shapes.add_table(len(rows), len(widths), Emu(int(x)), Emu(int(y)), Emu(int(sum(widths))), Emu(int(sum(heights))))
    frame.name, grid = name, frame.table
    grid._tbl.tblPr.find(A + "tableStyleId").text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"                # no style, no grid
    grid.horz_banding = False
    for j, w in enumerate(widths):
        grid.columns[j].width = Emu(int(w))
    for i, row in enumerate(rows):
        grid.rows[i].height = Emu(int(heights[i]))
        for j, words in enumerate(row):
            cell = grid.cell(i, j)
            cell.text, cell.vertical_anchor = words, MSO_ANCHOR.MIDDLE
            cell.margin_left, cell.margin_right, cell.margin_top, cell.margin_bottom = Emu(0), Emu(16 * pt), Emu(4 * pt), Emu(4 * pt)
            for run in (r for p in cell.text_frame.paragraphs for r in p.runs):
                run.font.name, run.font.size, run.font.color.rgb = font, Pt(size), RGBColor.from_string(color if i else accent)
            cell._tc.get_or_add_tcPr().insert(0, etree.fromstring(
                f'<a:lnB xmlns:a="{NS_A}" w="{int((0.75 if i else 1.25) * pt)}"><a:solidFill><a:srgbClr val="{rule if i else accent}">'
                f'<a:alpha val="{60000 if i else 100000}"/></a:srgbClr></a:solidFill></a:lnB>'))
    covers, top = [], y + heights[0]
    for i, h in enumerate(heights[1:], 1):                        # 1 pt lower and wider: a rule lies across the edge of its row
        covers.append(window(slide, picture, x - pt, top + pt, sum(widths) + 2 * pt, h, name=f"cover of row {i}", focus=focus))
        _decorative(covers[-1]._element)
        top += h
    for c in covers:
        stage.appear(c, at)                                        # the covers first, or the rows flash, in a Morph above all
    stage.fade(frame, at=at + 0.05)
    return covers


# ------------------------------------------------------------------ small things
def _free_id(slide) -> int:
    return max(int(i) for i in slide._element.xpath("//@id") if str(i).isdigit()) + 1


def _label(pic, name, descr):
    c = pic._element.find(".//" + P + "cNvPr")
    c.set("name", name)
    c.set("descr", descr)


def _decorative(el):
    """Screen readers skip it: it repeats something that is already there."""
    c = el.find(".//" + P + "cNvPr")
    c.attrib.pop("descr", None)
    ext = c.find(A + "extLst")
    if ext is None:
        ext = etree.SubElement(c, A + "extLst")
    ext.append(etree.fromstring(f'<a:ext xmlns:a="{NS_A}" uri="{{C183D7F6-B498-43B3-948B-1728B52AA6E4}}"><adec:decorative '
                                'xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/></a:ext>'))


def _drop_timing(slide):
    for t in slide._element.findall(P + "timing"):
        slide._element.remove(t)


def steps_of(slide) -> int:
    """How many presses a finished slide takes before the next press leaves it."""
    return len(re.findall('nodeType="clickEffect"', etree.tostring(slide._element).decode()))
