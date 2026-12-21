"""Geometry and motion lint for a cinematic deck (run it before rendering; then still LOOK).

    python lint.py deck.pptx

Flags, per slide:
  EDGE    text box straddling a slide edge (fully off-canvas is fine: that is Morph staging)
  BARS    text inside the letterbox bars (it would be hidden)
  TINY    text under 11 pt
  OVERLAP two on-canvas text boxes overlapping
  PAIR    Morph slide whose '!!' shape is missing from the previous slide while sitting
          on-canvas (it pops in with a fade instead of moving; fine if intended)
  HOLD    a sound that plays across slides, with a play effect longer than this slide's
          auto-advance: a slide show keeps the slide until the music ends (video export does not)
Staged copies (reel.py: fully transparent, or beneath an opaque full-canvas photo) never show,
so they are not checked. Prints each slide's transition, effect count and auto-advance time.
Exit code 1 on problems.
"""
from __future__ import annotations

import os
import sys

from pptx import Presentation
from pptx.util import Emu

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from motion import P, slide_transition  # noqa: E402
from deckdiff import PRESS, effects, hidden_shapes  # noqa: E402


def staged(s, W, H) -> set:
    """Elements the audience never sees (reel.py's staged copies): see deckdiff.hidden_shapes."""
    return hidden_shapes(s, W, H)


def _box(sh):
    return sh.left, sh.top, sh.left + sh.width, sh.top + sh.height


def _on_canvas(b, W, H):
    return b[2] > 0 and b[3] > 0 and b[0] < W and b[1] < H


def _inside(b, W, H):
    return b[0] >= -Emu(12700) and b[1] >= -Emu(12700) and b[2] <= W + 12700 and b[3] <= H + 12700


def _apart(a, b, fx) -> bool:
    """On a click-driven slide: one line has begun to leave when the other comes, so they are never read on top of each other."""
    def stay(sh):
        come, go = 0.0, float("inf")
        for i, (cls, _p, _s, delay, _d) in enumerate(fx.get(str(sh.shape_id), [])):
            if cls == "entr":
                come, go = float(delay or 0) if i == 0 else come, float("inf")
            elif cls == "exit":
                go = float(delay or 0)
        return come, go
    (c0, g0), (c1, g1) = stay(a), stay(b)
    return g0 <= c1 or g1 <= c0


def _holds(sld, adv: float) -> list:
    """Music across slides whose main-sequence play effect outlasts the slide's auto-advance. PowerPoint writes the file's
    length when it inserts a sound; soundtrack.py and stage.py write 1 ms (references/live.md section 8)."""
    names = {c.get("id"): c.get("name") for c in sld.iter(P + "cNvPr")}
    across = {m.find(".//" + P + "spTgt").get("spid"): int(m.get("numSld", "1"))
              for m in sld.iter(P + "cMediaNode") if m.getparent().tag == P + "audio"}
    main = next((c for c in sld.iter(P + "cTn") if c.get("nodeType") == "mainSeq"), None)
    out = []
    for cmd in (main.iter(P + "cmd") if main is not None else ()):
        t, c = cmd.find(f"{P}cBhvr/{P}tgtEl/{P}spTgt"), cmd.find(f"{P}cBhvr/{P}cTn")
        sid, dur = (t.get("spid") if t is not None else None), (c.get("dur", "") if c is not None else "")
        if cmd.get("cmd", "").startswith("playFrom") and across.get(sid, 1) != 1 and dur.isdigit() and int(dur) / 1000 > adv + 1:
            out.append(f"HOLD    sound {names.get(sid, sid)!r} plays across slides with a {int(dur) / 1000:.0f} s play effect: "
                       f"a slide show keeps this slide until it ends, not {adv:.1f} s (give it 1 ms, as soundtrack.py does)")
    return out


def lint(path: str) -> int:
    prs = Presentation(path)
    W, H = prs.slide_width, prs.slide_height
    problems = 0
    prev = None
    for i, s in enumerate(prs.slides, 1):
        if s._element.find(P.replace("}", "}cSld")) is not None and \
                s._element.find(P.replace("}", "}cSld")).get("name") == "reel bridge":
            print(f"slide {i:2d}: bridge     (motion only, not checked)")
            prev = s
            continue
        names = {sh.name: sh for sh in s.shapes}
        bar = names.get("!!lb_top")
        bar_h = bar.height if bar is not None else 0
        kind, dur = slide_transition(s)
        timing = s._element.find(P + "timing")
        n_fx = len([c for c in timing.iter(P + "cTn") if c.get("presetClass")]) if timing is not None else 0
        adv = next((t.get("advTm") for t in s._element.iter(P + "transition") if t.get("advTm")), None)
        msgs = _holds(s._element, int(adv) / 1000) if adv else []
        hidden = staged(s, W, H)
        fx = effects(s)
        presses = any(float(e[3] or 0) >= PRESS for f in fx.values() for e in f if (e[3] or "0").isdigit())
        texts = [sh for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip()
                 and sh._element not in hidden]
        for sh in texts:
            b = _box(sh)
            if _on_canvas(b, W, H) and not _inside(b, W, H):
                msgs.append(f"EDGE    {sh.name!r} straddles the slide edge")
            if bar_h and _on_canvas(b, W, H) and (b[1] < bar_h * 0.9 or b[3] > H - bar_h * 0.9):
                if not (b[3] <= 0 or b[1] >= H):
                    # the text box may be taller than its text; only flag if text starts/ends inside a bar
                    msgs.append(f"BARS    {sh.name!r} reaches into the letterbox bars")
            for p in (sh.text_frame.paragraphs if _on_canvas(b, W, H) else ()):   # staged copies wait off it
                for r in p.runs:
                    if r.font.size is not None and r.font.size.pt < 11:
                        msgs.append(f"TINY    {sh.name!r} uses {r.font.size.pt:.0f} pt")
                        break
        on = [sh for sh in texts if _on_canvas(_box(sh), W, H)]
        for a in range(len(on)):
            for b in range(a + 1, len(on)):
                A, B = _box(on[a]), _box(on[b])
                ix = min(A[2], B[2]) - max(A[0], B[0])
                iy = min(A[3], B[3]) - max(A[1], B[1])
                if "_card" in on[a].name and "_card" in on[b].name:
                    continue          # sequenced cards (prologue): shown one at a time, same place
                if A == B and on[a].text_frame.text == on[b].text_frame.text:
                    continue          # the same words in the same place, some of them lit (stage.light_words)
                if presses and _apart(on[a], on[b], fx):
                    continue
                if ix > 0 and iy > Emu(12700 * 6):
                    msgs.append(f"OVERLAP {on[a].name!r} and {on[b].name!r}")
        if kind == "morph" and prev is not None:
            prev_names = {sh.name for sh in prev.shapes}
            lone = [sh.name for sh in s.shapes
                    if sh.name.startswith("!!") and sh.name not in prev_names and _on_canvas(_box(sh), W, H)
                    and sh._element not in hidden and sh.name not in ("!!vignette", "!!grain", "!!lb_top", "!!lb_bot")]
            if len(lone) > 3:       # a reel deck: B's own content arrives after the Morph, by design
                msgs.append(f"PAIR    {len(lone)} '!!' shapes have no partner on the previous slide "
                            f"(they fade in or play their entrance after the Morph)")
            else:
                msgs += [f"PAIR    {n!r} has no partner on the previous slide (it will fade in)" for n in lone]
        head = f"slide {i:2d}: {kind or 'none':10s} fx={n_fx:<2d}" + (f" advance={int(adv) / 1000:.1f}s" if adv else "")
        print(head)
        for m in msgs:
            print("   ", m)
        problems += sum(1 for m in msgs if not m.startswith("PAIR"))
        prev = s
    print(f"\n{problems} problem(s)")
    return problems


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    sys.exit(1 if lint(sys.argv[1]) else 0)
