"""Prove that two decks show the same thing, slide by slide.

    python deckdiff.py before.pptx after.pptx [--json report.json]

For "change only the transitions" (reel.py) and any other edit that must leave the content alone.
Per slide it compares what the audience can see, matched by content rather than by shape name:
  - every visible shape (on the canvas and not fully transparent): its words, its picture (SHA-1 of
    the image bytes), its formatting (the shape XML without id, name and position), its geometry;
  - speaker notes, the slide background, embedded media (sound and video are listed apart, as SOUND:
    a deck's music may change on purpose, and the verdict says so instead of failing);
  - the slide's own animations per shape (class, preset, delay, duration);
  - the transition (reported, since that is usually the point of the edit).
Staged copies are invisible in the show and are listed apart: outside the canvas, with every colour
at 0% opacity, beneath an opaque picture that fills the canvas for the whole slide (no entrance
or exit on it, no transparent pixels), or gone the moment the slide's transition ends (an exit at
0 s lasting at most 0.1 s: reel.py's strips). Bridge slides (reel.py cards: they only carry motion)
are skipped, and slides are matched by content, so a slide added before or between them (a
prologue) is reported as added rather than shifting every comparison after it. A picture that only
rests where its Ken Burns ends (Deck._kb_to) shows up as "geometry scaled about its centre", with
the factor.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from collections import Counter, defaultdict

from lxml import etree
from pptx import Presentation

try:
    from PIL import Image
except ImportError:          # without Pillow nothing counts as an opaque cover
    Image = None
import io

W_NS = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
R_EMBED = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
COLOR_TAGS = ("srgbClr", "schemeClr", "prstClr", "sysClr", "scrgbClr", "hslClr")


def _local(tag):
    return tag.split("}")[1] if "}" in tag else tag


def transparent(el) -> bool:
    """Every colour and picture in the shape at 0% opacity (a staged copy)."""
    seen = False
    for e in el.iter():
        if not isinstance(e.tag, str):
            continue
        t = _local(e.tag)
        if t in COLOR_TAGS:
            seen = True
            a = e.find("a:alpha", W_NS)
            if a is None or int(a.get("val")) > 0:
                return False
        elif t == "blip":
            seen = True
            m = e.find("a:alphaModFix", W_NS)
            if m is None or int(m.get("amt")) > 0:
                return False
    return seen


def on_canvas(sh, W, H) -> bool:
    x, y, w, h = sh.left, sh.top, sh.width, sh.height
    if None in (x, y, w, h):
        return True
    return x < W and x + w > 0 and y < H and y + h > 0


def image_sha(slide, el):
    shas = []
    for b in el.iter("{%s}blip" % W_NS["a"]):
        rid = b.get(R_EMBED)
        if rid:
            shas.append(hashlib.sha1(slide.part.related_part(rid).blob).hexdigest()[:12])
    return ",".join(shas)


_OPAQUE = {}


def _opaque_image(blob) -> bool:
    k = hashlib.sha1(blob).hexdigest()
    if k not in _OPAQUE:
        ok = False
        if Image is not None:
            try:
                im = Image.open(io.BytesIO(blob))
                if im.mode in ("RGBA", "LA", "PA") or (im.mode == "P" and "transparency" in im.info):
                    ok = im.convert("RGBA").getchannel("A").getextrema()[0] == 255
                else:
                    ok = True
            except Exception:
                ok = False
        _OPAQUE[k] = ok
    return _OPAQUE[k]


INF = float("inf")


def cover_span(slide, sh, W, H, fx):
    """When a picture hides everything beneath it: it fills the canvas, unrotated, fully opaque. Returns
    (from_ms, to_ms): from the end of its entrance (0 without one) to the start of its exit (or the
    end), or None if it never hides anything."""
    el = sh._element
    if _local(el.tag) != "pic" or None in (sh.left, sh.top, sh.width, sh.height) or sh.rotation:
        return None
    if not (sh.left <= 0 and sh.top <= 0 and sh.left + sh.width >= W and sh.top + sh.height >= H):
        return None
    for m in el.iter("{%s}alphaModFix" % W_NS["a"]):
        if int(m.get("amt", "100000")) < 100000:
            return None
    blips = [b.get(R_EMBED) for b in el.iter("{%s}blip" % W_NS["a"])]
    if not blips or not all(r and _opaque_image(slide.part.related_part(r).blob) for r in blips):
        return None
    start, end = 0.0, INF
    for cls, _p, _s, delay, dur in fx.get(str(sh.shape_id), []):
        d = float(delay or 0)
        if cls == "entr":
            start = max(start, d + dur)
        elif cls == "exit":
            end = min(end, d)
    return (start, end) if start < end else None


def opaque_cover(slide, sh, W, H, fx) -> bool:
    """A picture that hides everything beneath it for the whole slide."""
    return cover_span(slide, sh, W, H, fx) == (0.0, INF)


def _covered(spans) -> bool:
    reach = 0.0
    for a, b in sorted(spans):
        if a > reach:
            return False
        reach = max(reach, b)
    return reach == INF


def hidden_shapes(slide, W, H, fx=None) -> set:
    """Shapes the audience never sees on this slide (besides those off the canvas): fully transparent,
    on screen only during the transition (an exit at 0 s lasting at most 0.1 s), or beneath opaque
    full-canvas pictures that, between them, cover every moment of the slide."""
    fx = effects(slide) if fx is None else fx
    shapes, hidden, spans = list(slide.shapes), set(), []
    for sh in shapes:
        f = fx.get(str(sh.shape_id), [])
        if transparent(sh._element) or (f and all(e[0] == "exit" and e[3] in ("0", None) and e[4] <= 100 for e in f)):
            hidden.add(sh._element)
    for sh in reversed(shapes):            # walking down from the top
        if _covered(spans):
            hidden.add(sh._element)
            continue
        c = cover_span(slide, sh, W, H, fx)
        if c is not None and sh._element not in hidden:
            spans.append(c)
    return hidden


def fingerprint(el) -> str:
    """The shape XML without what may legitimately differ: ids, names, position, relationship ids."""
    e = etree.fromstring(etree.tostring(el))
    for c in e.iter():
        if not isinstance(c.tag, str):
            continue
        t = _local(c.tag)
        if t == "cNvPr":
            c.attrib.pop("id", None)
            c.attrib.pop("name", None)
        if t in ("off", "ext", "chOff", "chExt") and c.getparent() is not None and _local(c.getparent().tag) == "xfrm":
            c.attrib.clear()
        for k in list(c.attrib):
            if k.startswith("{%s}" % W_NS["r"]):
                del c.attrib[k]
    return hashlib.sha1(etree.tostring(e, method="c14n")).hexdigest()[:12]


def shape_key(slide, sh):
    text = ""
    if sh.has_text_frame:
        text = sh.text_frame.text
    elif sh.has_table:
        text = " | ".join(c.text for r in sh.table.rows for c in r.cells)
    return (_local(sh._element.tag), re.sub(r"\s+", " ", text).strip(), image_sha(slide, sh._element))


PRESS = 10_000_000     # ms added per press on a click-driven slide (stage.py): whatever waits for a press comes after all before it


def effects(slide):
    """{spid: [(class, preset, subtype, delay_ms, dur_ms)]} from the slide's main sequence."""
    out, press = defaultdict(list), 0
    tm = slide._element.find("p:timing", W_NS)
    if tm is None:
        return out
    for ctn in tm.iter("{%s}cTn" % W_NS["p"]):
        cls = ctn.get("presetClass")
        if not cls:
            continue
        cond = ctn.find("p:stCondLst/p:cond", W_NS)
        delay = cond.get("delay") if cond is not None else "0"
        press += ctn.get("nodeType") == "clickEffect"
        if press:
            delay = str(press * PRESS + (int(delay) if (delay or "").isdigit() else 0))
        tgts = {t.get("spid") for t in ctn.iter("{%s}spTgt" % W_NS["p"])}
        durs = [int(c.get("dur")) for c in ctn.iter("{%s}cTn" % W_NS["p"]) if (c.get("dur") or "").isdigit()]
        for spid in tgts:
            out[spid].append((cls, ctn.get("presetID"), ctn.get("presetSubtype"), delay, max(durs, default=0)))
    return out


def _told(fx):
    """The same effects with a readable time: "press 2 +300" instead of 20000300."""
    out = []
    for c, p, s, d, u in sorted(fx):
        n, ms = divmod(int(d), PRESS) if (d or "").isdigit() else (0, d)
        out.append((c, p, s, f"press {n} +{ms}" if n else d, u))
    return out


def transition(slide):
    for t in slide._element.iter("{%s}transition" % W_NS["p"]):
        kids = [_local(c.tag) + (f":{c.get('prst')}" if c.get("prst") else "") for c in t]
        dur = next((v for k, v in t.attrib.items() if k.endswith("}dur")), t.get("spd"))
        return f"{kids[0] if kids else 'none'} {dur}"
    return "none"


def snapshot(path):
    prs = Presentation(path)
    W, H = prs.slide_width, prs.slide_height
    slides = []
    for s in prs.slides:
        if s._element.find("p:cSld", W_NS).get("name") == "reel bridge":
            continue
        fx = effects(s)
        vis, staged = [], []
        shapes = list(s.shapes)
        hidden = hidden_shapes(s, W, H, fx)
        for sh in shapes:
            el = sh._element
            if el.find(".//p:nvPr/a:videoFile", W_NS) is not None or el.find(".//p:nvPr/a:audioFile", W_NS) is not None:
                key = ("media", sh.name, image_sha(s, el))
                vis.append(dict(key=key, fp="media", geo=None, fx=sorted(fx.get(str(sh.shape_id), []))))
                continue
            if not on_canvas(sh, W, H) or transparent(el) or el in hidden:
                staged.append(shape_key(s, sh))
                continue
            vis.append(dict(key=shape_key(s, sh), fp=fingerprint(el), geo=(sh.left, sh.top, sh.width, sh.height),
                            fx=sorted(fx.get(str(sh.shape_id), [])), name=sh.name))
        bg = s._element.find("p:cSld/p:bg", W_NS)
        notes = s.notes_slide.notes_text_frame.text if s.has_notes_slide else ""
        slides.append(dict(vis=vis, staged=staged, notes=notes, transition=transition(s),
                           bg=hashlib.sha1(etree.tostring(bg)).hexdigest()[:12] if bg is not None else ""))
    return slides


def _geo_note(g0, g1):
    if g0 == g1 or g0 is None or g1 is None:
        return None
    x0, y0, w0, h0 = g0
    x1, y1, w1, h1 = g1
    sx, sy = w1 / w0 if w0 else 0, h1 / h0 if h0 else 0
    c0 = (x0 + w0 / 2, y0 + h0 / 2)
    c1 = (x1 + w1 / 2, y1 + h1 / 2)
    return f"geometry scaled x{sx:.3f}/{sy:.3f} about its centre, centre moved ({(c1[0] - c0[0]) / 12700:+.0f}, {(c1[1] - c0[1]) / 12700:+.0f}) pt"


def _match(A, B):
    """Pairs (i, j) of slides that show the same thing, in order; B's slides left out are new."""
    def keys(x):
        return {v["key"] for v in x["vis"]}
    pairs, j = [], 0
    for i, a in enumerate(A):
        ka = keys(a)
        for jj in range(j, len(B)):
            kb = keys(B[jj])
            if ka == kb or (ka and len(ka & kb) / len(ka | kb) >= 0.5):
                pairs.append((i, jj))
                j = jj + 1
                break
        else:
            pairs.append((i, None))
    return pairs


def compare(a_path, b_path):
    A, B = snapshot(a_path), snapshot(b_path)
    pairs = _match(A, B)
    used = {j for _, j in pairs if j is not None}
    rep = {"slides": [], "same_count": len(A) == len(B), "missing": [i + 1 for i, j in pairs if j is None],
           "added": [j + 1 for j in range(len(B)) if j not in used],
           "added_text": {j + 1: " / ".join(v["key"][1][:40] for v in B[j]["vis"] if v["key"][1])[:120]
                          for j in range(len(B)) if j not in used}}
    for i, j in pairs:
        if j is None:
            continue
        a, b = A[i], B[j]
        r = {"slide": i + 1, "after": j + 1, "transition": (a["transition"], b["transition"]), "content": [], "animation": [],
             "geometry": [], "sound": [], "staged_added": len(b["staged"]) - len(a["staged"])}
        if a["notes"] != b["notes"]:
            r["content"].append("speaker notes differ")
        if a["bg"] != b["bg"]:
            r["content"].append("background differs")
        ka = Counter(v["key"] for v in a["vis"])
        kb = Counter(v["key"] for v in b["vis"])
        for k in (ka - kb):     # sound and video files are listed apart: a deck's music can change on purpose
            r["sound" if k[0] == "media" else "content"].append(f"missing: {k[0]} {k[1][:50]!r} {k[2]}")
        for k in (kb - ka):
            r["sound" if k[0] == "media" else "content"].append(f"added: {k[0]} {k[1][:50]!r} {k[2]}")
        pool = defaultdict(list)
        for v in b["vis"]:
            pool[v["key"]].append(v)
        for v in a["vis"]:
            cands = pool.get(v["key"])
            if not cands:
                continue
            w = next((c for c in cands if c["fp"] == v["fp"]), cands[0])
            cands.remove(w)
            label = f"{v['key'][0]} {v['key'][1][:40]!r}" if v["key"][1] else f"{v['key'][0]} {v.get('name', '')}"
            if w["fp"] != v["fp"]:
                r["content"].append(f"formatting differs: {label}")
            g = _geo_note(v["geo"], w["geo"])
            if g:
                r["geometry"].append(f"{label}: {g}")
            if v["fx"] != w["fx"]:
                gone = Counter(v["fx"]) - Counter(w["fx"])
                new = Counter(w["fx"]) - Counter(v["fx"])
                r["animation"].append(f"{label}: -{_told(gone)} +{_told(new)}")
        rep["slides"].append(r)
    return rep


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("before")
    ap.add_argument("after")
    ap.add_argument("--json")
    a = ap.parse_args()
    rep = compare(a.before, a.after)
    same = not rep["missing"]
    sound = any(r["sound"] for r in rep["slides"])
    for i in rep["missing"]:
        print(f"! slide {i} of the first deck is not in the second")
    for j in rep["added"]:
        print(f"+ slide {j} is new in the second deck: {rep['added_text'][j]!r}")
    for r in rep["slides"]:
        t0, t1 = r["transition"]
        where = f"slide {r['slide']:2d}" + (f" (now {r['after']})" if r["after"] != r["slide"] else "")
        head = f"{where}: transition {t0} -> {t1}" if t0 != t1 else f"{where}: transition {t0}"
        print(head + (f"  (+{r['staged_added']} staged, invisible)" if r["staged_added"] else ""))
        for k in ("content", "sound", "geometry", "animation"):
            for line in r[k]:
                print(f"    {k.upper():9s} {line}")
        same &= not r["content"]
    if same:
        extra = [x for x, on in (("new slides added", rep["added"]), ("media changed", sound)) if on]
        print("\nvisible content identical on every slide" + (f" ({' and '.join(extra)}: listed above)" if extra else ""))
    else:
        print("\nCONTENT DIFFERS")
    if a.json:
        with open(a.json, "w", encoding="utf-8") as f:
            json.dump(rep, f, ensure_ascii=False, indent=1)
    sys.exit(0 if same else 1)


if __name__ == "__main__":
    main()
