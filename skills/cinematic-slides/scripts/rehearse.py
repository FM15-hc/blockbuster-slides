"""Press through a click-driven deck in a real PowerPoint slide show, silently, in a window behind the user's own,
and report what an audience would see and hear.

    python rehearse.py talk.pptx --out rehearsal            # every press, in order
    python rehearse.py talk.pptx --out rehearsal --early    # an impatient speaker: every press 0.3 s into the step before
    python rehearse.py talk.pptx --out rehearsal --jumps    # then back through the slides, as for a question
    python rehearse.py talk.pptx --out rehearsal --resave   # the same deck after somebody saves it in PowerPoint
    python rehearse.py talk.pptx --out part --slides 4-9    # only these slides
    python rehearse.py talk.pptx --timed film_copy.pptx     # presses become pauses, for render.py --film (no show)

Writes states.jpg (the finished picture of every press), lit_room.jpg (the same on a projector with the lights on: can
every word still be read?), changes_1.jpg ... (the way from each slide to the next, where most faults hide: something
dark in between, words that flash, an object that jumps) and report.txt. Look at all of them.
  presses   every press must lead to the next step; "nothing visible" marks a press the room would not notice
  motion    time between two new pictures after a press, and the hand-over where a slide moves on by itself
  sound     which sound is heard when, counted from the press
Compare two versions of a deck with these numbers; a busy computer moves them a little.

The show plays a copy: volume 0, and every sound replaced by a steady tone of its own level, silent where the original
is silent. Windows reports a program's level even at volume 0, so the level tells which sound plays. Nothing is audible.
Windows + PowerPoint; ffmpeg for sound, ffmpeg 8 or newer for pictures (its gfxcapture source).
"""
from __future__ import annotations

import argparse
import hashlib
import os
import posixpath
import re
import subprocess
import sys
import tempfile
import zipfile

import numpy as np
from lxml import etree
from PIL import Image, ImageDraw, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
P14 = "{http://schemas.microsoft.com/office/powerpoint/2010/main}"
SR = 48000


# ------------------------------------------------------------------ what the file says
class Deck:
    def __init__(self, path):
        self.zip = zipfile.ZipFile(path)
        rels = self.rels("ppt/presentation.xml")
        ids = etree.fromstring(self.zip.read("ppt/presentation.xml")).iter(P + "sldId")
        self.slides = [Slide(self, n, rels[i.get(R + "id")]) for n, i in enumerate(ids, 1)]
        self.shown = [s for s in self.slides if not s.hidden]

    def rels(self, part):
        d, f = posixpath.split(part)
        x = etree.fromstring(self.zip.read(f"{d}/_rels/{f}.rels"))
        return {r.get("Id"): posixpath.normpath(posixpath.join(d, r.get("Target"))) for r in x if r.get("TargetMode") != "External"}


class Slide:
    def __init__(self, deck, n, part):
        self.n, self.part, self.xml = n, part, etree.fromstring(deck.zip.read(part))
        self.hidden = self.xml.get("show") == "0"
        t = next(self.xml.iter(P + "transition"), None)
        own = next((v for k, v in t.attrib.items() if k.endswith("}dur")), None) if t is not None else None
        self.enter = 0.0 if t is None or not len(t) else (int(own) / 1000 if own else {"fast": .5, "med": .75}.get(t.get("spd"), 1.0))
        self.auto = int(t.get("advTm")) / 1000 if t is not None and t.get("advTm") else None
        self.names = {c.get("id"): c.get("name") for c in self.xml.iter(P + "cNvPr")}
        rels = deck.rels(part)
        self.media = {}                                            # shape id -> (part of the package, "audio" | "video")
        for pic in self.xml.iter(P + "pic"):
            f = next((e for e in pic.iter(A + "audioFile", A + "videoFile")), None)
            if f is not None and rels.get(f.get(R + "link")):
                self.media[pic.find(".//" + P + "cNvPr").get("id")] = rels[f.get(R + "link")], "audio" if f.tag == A + "audioFile" else "video"
        muted = {m.find(".//" + P + "spTgt").get("spid") for m in self.xml.iter(P + "cMediaNode") if m.get("mute") == "1"}
        self.heard = {i: v for i, v in self.media.items() if i not in muted}
        self.across = {m.find(".//" + P + "spTgt").get("spid"): int(m.get("numSld", "1")) for m in self.xml.iter(P + "cMediaNode")}
        main = next((c for c in self.xml.iter(P + "cTn") if c.get("nodeType") == "mainSeq"), None)
        self.steps = [[]]                                          # [(effect's cTn, starts, ends)] per step; step 0 plays by itself
        for par in main.find(P + "childTnLst") if main is not None else ():
            fx = [c for c in par.iter(P + "cTn") if c.get("presetClass") or c.get("presetID")]
            if fx and fx[0].get("nodeType") == "clickEffect":
                self.steps.append([])
            self.steps[-1] += [(c, *_span(c, par)) for c in fx]

    def length(self, k, seconds):
        """How long to look at step k: all of its entrances and clips, and the first 4 s of a camera that keeps moving.
        Music that plays on across slides does not count, however long its play effect: nobody waits for it."""
        end = 0.0
        for c, a, b in self.steps[k]:
            call = c.find(".//" + P + "cmd")
            sid = c.find(".//" + P + "spTgt").get("spid")
            kind = self.media.get(sid, ("", ""))[1]
            if call is not None and kind == "video" and call.get("cmd", "").startswith("play"):
                b = a + seconds.get(self.media[sid][0], 0)
            elif call is not None and kind == "audio" and self.across.get(sid, 1) != 1:
                b = a
            elif c.get("presetClass") in ("emph", "path"):
                b = min(b, 4.0)
            end = max(end, b)
        return end


def _num(v):
    return int(v) / 1000 if v and v.isdigit() else 0.0


def _delay(ctn):
    c = ctn.find(f"{P}stCondLst/{P}cond")
    return _num(c.get("delay")) if c is not None else 0.0


def _span(ctn, root):
    """Start and end of an effect in seconds after its step begins (delays add up on the way down)."""
    start, e = 0.0, ctn
    while e is not None and e is not root:
        if e.tag == P + "cTn":
            start += _delay(e)
        e = e.getparent()
    return start, start + max((_delay(c) + _num(c.get("dur")) for c in ctn.iter(P + "cTn") if c is not ctn), default=0.0)


# ------------------------------------------------------------------ the silent copy
def _ff(*args, **kw):
    return subprocess.run(["ffmpeg", "-hide_banner", "-v", "error", "-y", *args], check=True, **kw)


def _seconds(path):
    r = subprocess.run(["ffprobe", "-v", "error", "-show_entries", "format=duration", "-of", "csv=p=0", path], capture_output=True, text=True)
    return float(r.stdout.strip() or 0)


def twin(deck: Deck, out, tmp):
    """Returns ({level: name of the sound}, {part: seconds})."""
    parts = {}
    for s in deck.slides:
        for i, (part, kind) in s.media.items():
            o = parts.setdefault(part, dict(kind=kind, name=s.names.get(i, part), slide=s.n, heard=False))
            o["heard"] |= i in s.heard
    tracks, seconds, new, codes = [], {}, {}, {}
    for part, o in parts.items():
        src = os.path.join(tmp, hashlib.md5(part.encode()).hexdigest()[:8] + posixpath.splitext(part)[1])
        with open(src, "wb") as f:
            f.write(deck.zip.read(part))
        seconds[part] = _seconds(src)
        raw = subprocess.run(["ffmpeg", "-v", "error", "-i", src, "-vn", "-f", "f32le", "-ac", "1", "-ar", "8000", "-"], capture_output=True).stdout
        x = np.frombuffer(raw, np.float32)
        n = len(x) // 80                                           # 10 ms
        o.update(src=src, env=np.sqrt(np.convolve((x[:n * 80].reshape(n, 80) ** 2).mean(1), np.ones(5) / 5, "same")) > 10 ** (-60 / 20) if n else np.zeros(0, bool))
        if o["heard"] and o["env"].any():
            tracks.append(part)
    tracks.sort(key=lambda p: parts[p]["kind"] != "video")         # the meter shows only the loudest: clips lowest, so music under one is seen
    for k, part in enumerate(tracks[:7]):
        codes[0.01 * 2 ** k] = parts[part]["name"] + f" (slide {parts[part]['slide']})"
        parts[part]["level"] = 0.01 * 2 ** k
    if len(tracks) > 7:
        print("! more than seven sounds: only the first seven are told apart", file=sys.stderr)
    for part, o in parts.items():
        dst = os.path.join(tmp, "new_" + os.path.basename(o["src"]))
        ext = os.path.splitext(dst)[1].lower()
        gate = np.repeat(o["env"], SR // 100).astype(np.float32)
        tone = (o.get("level", 0) * np.sin(2 * np.pi * 440 * np.arange(len(gate)) / SR) * gate).astype(np.float32).tobytes()
        pcm = ["-f", "f32le", "-ar", str(SR), "-ac", "1", "-i", "-"]
        two = ["-ac", "2", "-af", "pan=stereo|c0=c0|c1=c0"]
        if o["kind"] == "video":
            _ff("-i", o["src"], *pcm, "-map", "0:v:0", "-map", "1:a", "-c:v", "copy", *two, "-c:a", "aac" if ext != ".wmv" else "wmav2", "-b:a", "96k", dst,
                input=tone) if len(gate) else _ff("-i", o["src"], "-an", "-c:v", "copy", dst)
        else:
            _ff(*pcm, *two, *({".mp3": ["-c:a", "libmp3lame", "-b:a", "96k"], ".wav": []}.get(ext, ["-c:a", "aac", "-b:a", "96k"])), dst, input=tone)
        with open(dst, "rb") as f:
            new[part] = f.read()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_STORED) as z:
        for i in deck.zip.infolist():
            data = new.get(i.filename) or deck.zip.read(i.filename)
            if re.fullmatch(r"ppt/slides/slide\d+\.xml", i.filename):   # no vol= means 50%: PowerPoint drops it when it saves
                data = re.sub(rb"<p:cMediaNode\b([^>]*)>", lambda m: b'<p:cMediaNode vol="0"' + re.sub(rb'\svol="\d+"', b"", m[1]) + b">", data)
                data = re.sub(rb"<p:sndAc>.*?</p:sndAc>", b"", data, flags=re.S)      # a transition's own sound cannot be muted
            z.writestr(i, data)
    return codes, seconds


def saved_by_powerpoint(path, out):
    ps = ("param($i,$o) $ErrorActionPreference='Stop'; "            # closed at the end only if no PowerPoint a person started ran
          "$bot=@(Get-CimInstance Win32_Process -Filter \"Name='POWERPNT.EXE'\" | Where-Object { $_.CommandLine -notmatch '/automation' }).Count -eq 0; "
          "$a=New-Object -ComObject PowerPoint.Application; "
          "$p=$a.Presentations.Open($i,$true,$false,$false); try{$p.SaveCopyAs($o)} finally{$p.Saved=-1;$p.Close(); "
          "if($bot -and $a.Presentations.Count -eq 0){$a.Quit()}}")
    _powershell(ps, [path, out])
    return out


def _powershell(script, args):
    with tempfile.NamedTemporaryFile("w", suffix=".ps1", delete=False, encoding="utf-8-sig") as f:
        f.write(script)
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", f.name, *args], capture_output=True, text=True, errors="replace")
        if r.returncode:
            raise RuntimeError((r.stderr or r.stdout).strip())
        return r.stdout
    finally:
        os.unlink(f.name)


# ------------------------------------------------------------------ the show
def plan(deck: Deck, seconds, early=False, jumps=False, first=1, last=0):
    """[(slide, step, action)]: what is pressed in which state, and the presses for show.ps1."""
    shown = [s for s in deck.shown if s.n >= first and (not last or s.n <= last)]
    todo, presses = [], []

    def press(s, k, wait, action):
        wait += 0.8 if action == "end" else 0                      # the recording runs a little behind the show
        if action == "end" and s.auto is not None:
            wait = min(wait, max(s.enter + s.auto - 0.4, 0.1))     # the last slide moves on by itself too: end before the show does
        todo.append((s.n, k, action))
        presses.append(f"{s.n}/{k}+{wait:.2f}:{action}")

    def look(s, k):
        arrive = s.enter if k == 0 else 0.0                        # a press during a transition only finishes the transition
        skip = any(q.get("nextAc") == "seek" for q in s.xml.iter(P + "seq"))      # there a press in mid-step finishes the step
        return arrive + (0.3 if early and not skip else s.length(k, seconds) + 0.6)

    for i, s in enumerate(shown):
        for k in range(len(s.steps)):
            if s.auto is not None and k == len(s.steps) - 1 and i < len(shown) - 1:
                break                                              # this one moves on by itself
            press(s, k, look(s, k), "next" if i < len(shown) - 1 or k < len(s.steps) - 1 else "end")
    if jumps:
        s, k, _ = todo.pop()
        s = next(x for x in shown if x.n == s)
        presses.pop()
        for to in [x for x in reversed(shown[:-1]) if x.auto is None]:
            press(s, k, look(s, k), f"goto={to.n}")
            s, k = to, 0
        press(s, k, look(s, k), "end")
    return todo, presses


def _encoder():
    r = subprocess.run(["ffmpeg", "-v", "error", "-f", "lavfi", "-i", "color=s=640x360:d=0.1", "-c:v", "h264_nvenc", "-f", "null", "-"], capture_output=True)
    return "h264_nvenc" if r.returncode == 0 else "libx264"


def run(path, presses, out, video=True, wait=30.0, part=None):
    log, csv, mkv = (os.path.join(out, f) for f in ("show.log", "sound.csv", "show.mkv"))
    for f in (log, csv, mkv):
        if os.path.exists(f):
            os.remove(f)
    cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", os.path.join(HERE, "show.ps1"), "-Deck", path, "-Presses", ";".join(presses),
           "-Log", log, "-Meter", csv, "-Wait", f"{wait:.0f}", *(["-First", str(part[0]), "-Last", str(part[1])] if part else [])]
    r = subprocess.run(cmd + (["-Video", mkv, "-Encoder", _encoder()] if video else []), capture_output=True, text=True, errors="replace")
    if r.returncode or not os.path.exists(log):
        raise RuntimeError((r.stderr or r.stdout).strip())
    for line in r.stdout.splitlines():
        if line.startswith(("ffmpeg", "the recorder")):
            print("!", line, file=sys.stderr)
    with open(log, encoding="utf-8-sig") as f:
        events = [(float(a), b) for a, b in (ln.rstrip("\n").split(" ", 1) for ln in f if " " in ln)]
    return events, csv, mkv if video and os.path.exists(mkv) and os.path.getsize(mkv) else None


# ------------------------------------------------------------------ pictures
class Film:
    """The recording of the show's window: the time of every new picture, and how much each differs from the one before."""
    W, H = 320, 180

    def __init__(self, mkv, events):
        self.path = mkv
        r = subprocess.run(["ffprobe", "-v", "error", "-select_streams", "v", "-show_entries", "packet=pts_time", "-of", "csv=p=0", mkv], capture_output=True, text=True)
        self.t = np.sort([float(x) for x in r.stdout.replace(",", " ").split() if x != "N/A"])
        p = subprocess.Popen(["ffmpeg", "-v", "fatal", "-i", mkv, "-vf", f"scale={self.W}:{self.H}:flags=area,format=gray", "-fps_mode", "passthrough",
                              "-f", "rawvideo", "-"], stdout=subprocess.PIPE)
        prev, d = None, []
        while True:
            b = p.stdout.read(self.W * self.H)
            if len(b) < self.W * self.H:
                break
            a = np.frombuffer(b, np.uint8).astype(np.int16)
            d.append(0.0 if prev is None else float(np.abs(a - prev).mean()))
            prev = a
        p.wait()
        n = min(len(d), len(self.t))
        self.t, self.d = self.t[:n], np.array(d[:n])
        self.moved = self.t[self.d > 0.02]
        rec = next(t for t, x in events if x.startswith("recording"))
        self.zero = rec + self._late([t - rec for t, x in events if x.startswith(">> ") and "end" not in x])

    def _late(self, presses):
        """The recorder starts a little after its log line. The shift that puts the first change ~30 ms after the presses."""
        best = None
        for off in np.arange(-0.2, 1.5, 0.01):
            lag = []
            for p in presses:
                t = p - off
                i = np.searchsorted(self.moved, t)
                if (i and self.moved[i - 1] > t - 0.4) or i == len(self.moved) or self.moved[i] > t + 1:
                    continue
                lag.append(self.moved[i] - t)
            if lag:
                s = len(lag), -abs(min(lag) - 0.03) - np.std(lag)
                if best is None or s > best[0]:
                    best = s, off
        return best[1] if best else 0.38

    def at(self, log_time):
        """Index of the picture on screen at a time of the log."""
        return max(0, int(np.searchsorted(self.t, log_time - self.zero, side="right")) - 1)

    def moves(self, a, b):
        """Did the picture move between two times of the log, as while a clip plays?"""
        return ((self.t > a - self.zero) & (self.t < b - self.zero) & (self.d > 0.15)).sum() > 8

    def grab(self, frames, w=640, h=360):
        want = sorted(set(frames))
        got = {}
        for i in range(0, len(want), 60):
            part = want[i:i + 60]
            pick = "+".join(f"eq(n\\,{n})" for n in part)
            raw = subprocess.run(["ffmpeg", "-v", "error", "-i", self.path, "-vf", f"select={pick},scale={w}:{h}:flags=area,format=rgb24", "-fps_mode", "passthrough",
                                  "-f", "rawvideo", "-"], capture_output=True).stdout
            a = np.frombuffer(raw, np.uint8).reshape(-1, h, w, 3)
            got.update(zip(part, a))
        return got


def sheet(pictures, path, cols=4):
    """pictures: [(label, array, warning)]"""
    h, w = pictures[0][1].shape[:2]
    rows, pad, top = (len(pictures) + cols - 1) // cols, 8, 24
    im = Image.new("RGB", (cols * (w + pad) + pad, rows * (h + top + pad) + pad), (38, 38, 40))
    d = ImageDraw.Draw(im)
    try:
        font = ImageFont.truetype("segoeui.ttf", 17)
    except OSError:
        font = ImageFont.load_default()
    for i, (label, a, warn) in enumerate(pictures):
        x, y = pad + i % cols * (w + pad), pad + i // cols * (h + top + pad)
        d.text((x, y - 2), label + ("   ! " + warn if warn else ""), fill=(255, 150, 110) if warn else (225, 225, 225), font=font)
        im.paste(Image.fromarray(a), (x, y + top))
    im.save(path, quality=88)


# ------------------------------------------------------------------ sound
def heard(csv, codes, t0):
    """[(from, to, name)] as PowerPoint played it."""
    if not os.path.getsize(csv):
        return []
    a = np.atleast_2d(np.loadtxt(csv, delimiter=","))
    levels = [0.0, *codes]
    code = [min(range(len(levels)), key=lambda i: abs(levels[i] - v)) for v in a[:, 1]]
    runs = []
    for t, c in zip(a[:, 0], code):
        if runs and runs[-1][2] == c:
            runs[-1][1] = t
        else:
            if runs:
                runs[-1][1] = t
            runs.append([t, t, c])
    runs = [r for r in runs if r[1] - r[0] >= 0.06]               # a tone's attack passes through other levels
    out = []
    for r in runs:
        if out and out[-1][2] == r[2]:
            out[-1][1] = r[1]
        else:
            out.append(r)
    return [(a, b, codes.get(levels[c], "silence")) for a, b, c in out if b > t0]


# ------------------------------------------------------------------ the report
def rehearse(path, out, early=False, jumps=False, resave=False, first=1, last=0, video=True, keep=False):
    os.makedirs(out, exist_ok=True)
    say, bad = [], 0
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
        if resave:
            before = Deck(path)
            path = saved_by_powerpoint(os.path.abspath(path), os.path.join(tmp, "saved.pptx"))
            say += _changes(before, Deck(path))
        deck = Deck(path)
        while last and last < len(deck.slides) and deck.slides[last - 1].auto is not None:
            last += 1                                              # it moves on by itself: what it hands over to belongs to it
        show = os.path.join(tmp, "show.pptx")
        codes, seconds = twin(deck, show, tmp)
        todo, presses = plan(deck, seconds, early, jumps, first, last)
        events, csv, mkv = run(show, presses, out, video, wait=20 + max([s.auto or 0 for s in deck.shown] + [0]),
                               part=(first, last or len(deck.slides)) if first > 1 or last else None)
        sounds = heard(csv, codes, events[0][0]) if codes else []
        deck.zip.close()
    # presses: the state each one found, the state it led to
    state, done, changes = None, [], []
    for t, x in events:
        m = re.fullmatch(r"slide (\d+) click (\d+)~?", x)
        if m:
            state = int(m[1]), int(m[2])
            changes.append((t, state))
        elif x.startswith(">> "):
            done.append((t, x[3:], state))
        elif not x.startswith(("recording", "start")):
            say.append("! " + x)
            bad += 1
            stuck = re.search(r"the show is at (\d+)/", x)
            say += _held(deck, int(stuck[1])) if stuck else []
    say.append(f"presses: {len(done)} of {len(todo)} planned, {'0.3 s into each step' if early else 'each after its step has finished'}")
    if len(done) < len(todo):
        say.append(f"! the show stopped following the deck at slide {todo[len(done)][0]}, step {todo[len(done)][1]}")
        bad += 1
    film = Film(mkv, events) if mkv else None
    if film:
        last_look = [film.at(t - 0.04) for t, _, _ in done]
        pics = film.grab(last_look)
        shots, first_seen = [], {}
        for i, (t, action, st) in enumerate(done):
            a, warn = pics[last_look[i]], ""
            by = done[i - 1][1] if i else ""
            stepped = i and not any(s.auto is not None for s in deck.slides if s.n == done[i - 1][2][0])
            if by == "next" and stepped and not early and _same(pics[last_look[i - 1]], a) and not film.moves(done[i - 1][0], t):
                warn = "nothing visible happened"                  # --early cuts a step off before that can be told
            if by.startswith("goto=") and st in first_seen and not early:
                away = np.abs(first_seen[st].astype(int) - a).mean()
                if away > 4:
                    warn = f"not the picture of the first visit ({away:.0f})"
            first_seen.setdefault(st, a)
            if warn:
                say.append(f"! slide {st[0]}, step {st[1]}: {warn}")
                bad += 1
            shots.append((f"slide {st[0]}" + (f" · press {st[1]}" if st[1] > 0 else "") + (" · by number" if by.startswith("goto") else ""), a, warn))
        for f in ("states.jpg", "lit_room.jpg"):                   # none from an earlier run may stay
            if os.path.exists(os.path.join(out, f)):
                os.remove(os.path.join(out, f))
        if shots:                                                  # none if the show stopped before the first press
            sheet(shots, os.path.join(out, "states.jpg"))
            sheet([(label, _lit_room(a), "") for label, a, _ in shots], os.path.join(out, "lit_room.jpg"))
        _ways(film, events, deck, out)
        lines = _motion(film, events, deck)
        bad += sum(x.startswith("!") for x in lines)
        say += lines
    if codes:
        say.append("sound (silent copy; times from the press or the new slide before it):")
        for a, b, name in sounds:
            t, what = max(((t, w) for t, w in _moments(events) if t <= a + 0.02), default=(a, ""))
            say.append(f"  {name:34s} {b - a:6.1f} s   " + (f"starts {a - t:5.2f} s after {what}" if what else "from the first slide on"))
        lines = _over_clips(changes, done[-1][0] if done else 0, deck, seconds, sounds)
        bad += len(lines)
        say += lines
    if mkv and not keep:
        os.remove(mkv)
    say.append("result: " + ("no problem found by the numbers; now look at states.jpg, lit_room.jpg and changes_*.jpg" if not bad else f"{bad} to look at, marked with !"))
    with open(os.path.join(out, "report.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(say) + "\n")
    print("\n".join(say))
    return bad


def _ways(film, events, deck, out, per=6, rows=8):
    """Six pictures across every change of slide, from the press to just after the transition."""
    for f in os.listdir(out):
        if re.fullmatch(r"changes_\d+\.jpg", f):
            os.remove(os.path.join(out, f))
    enter, want, now, press = {s.n: s.enter for s in deck.slides}, [], None, None
    for t, x in events:
        m = re.fullmatch(r"slide (\d+) click (\d+)~?", x)
        if m and now not in (None, m[1]) and int(m[1]) in enter:
            t0 = press if press and t - press < 0.5 else t
            long = enter[int(m[1])] + 0.35
            want += [(f"{now} > {m[1]}   {i * long / (per - 1):.2f} s", film.at(t0 + i * long / (per - 1))) for i in range(per)]
        now = m[1] if m else now
        press = t if x.startswith(">> ") else press
    got = film.grab([i for _, i in want], 420, 236)
    for k in range(0, len(want), per * rows):
        sheet([(label, got[i], "") for label, i in want[k:k + per * rows]], os.path.join(out, f"changes_{k // (per * rows) + 1}.jpg"), per)


def _moments(events):
    state = None
    for t, x in events:
        m = re.fullmatch(r"slide (\d+) click (\d+)~?", x)
        if m:
            if state is None or state[0] != m[1]:
                yield t, f"slide {m[1]} came"
            state = m[1], m[2]
        elif x.startswith(">> "):
            yield t, f"the press on slide {state[0]} (step {state[1]})" if x == ">> next" and state else x[3:]


def _lit_room(a, contrast=12):
    """A picture as a projector shows it with the lights on: the room adds 1/contrast of full white to everything."""
    x = (a / 255.0) ** 2.2
    return (((x + 1 / contrast) / (1 + 1 / contrast)) ** (1 / 2.2) * 255 + 0.5).astype(np.uint8)


def _same(a, b):
    """Would anybody in the room see a difference?"""
    d = np.abs(a.astype(np.int16) - b).max(axis=2)
    return (d > 14).sum() < 40


def _over_clips(changes, end, deck, seconds, sounds):
    """A clip that talks must be heard alone. Music that begins in the same automatic step as the clip is meant to go with it."""
    out = []
    for i, (t, (n, k)) in enumerate(changes):
        s = next(x for x in deck.slides if x.n == n)
        plays = [(start, s.names[j], *s.heard.get(j, ("", ""))) for c, start, _ in (s.steps[k] if k < len(s.steps) else ())
                 if c.find(".//" + P + "cmd") is not None for j in [c.find(".//" + P + "spTgt").get("spid")]]
        for start, name, part, kind in plays:
            if kind == "video":
                a = t + (s.enter if k == 0 else 0) + start
                b = min(a + seconds[part] - 1.5, changes[i + 1][0] if i + 1 < len(changes) else end)
                ours = (name, *(x for _, x, _, what in plays if k == 0 and what == "audio"))
                under = {m for x, y, m in sounds if m != "silence" and not m.startswith(ours) and min(y, b) - max(x, a + 0.5) > 0.4}
                if under:
                    out.append(f"! slide {n}: {', '.join(sorted(under))} plays over the clip")
    return list(dict.fromkeys(out))


def _held(deck, n):
    """Why a slide that moves on by itself stayed: PowerPoint waits for every effect of its timeline, play effects too."""
    s = next((x for x in deck.slides if x.n == n), None)
    if s is None or s.auto is None:
        return []
    c, end = max(((c, b) for fx in s.steps for c, _, b in fx), key=lambda e: e[1], default=(None, 0.0))
    if c is None or end <= s.auto + 1:
        return []
    t = c.find(".//" + P + "spTgt")
    sid = t.get("spid") if t is not None else ""
    kind = s.media.get(sid, ("", "effect"))[1]
    tip = " Music that plays across slides needs a 1 ms play effect (soundtrack.py writes one)." if kind == "audio" and s.across.get(sid, 1) != 1 else ""
    return [f"! slide {n} should move on after {s.auto:.1f} s, but PowerPoint waits for its timeline: {kind} {s.names.get(sid, sid)!r} runs {end:.1f} s there.{tip}"]


def _motion(film, events, deck):
    out, every, worst = [], [], []
    marks = [(t, x) for t, x in events if x.startswith(">> ")]
    for i, (t, x) in enumerate(marks[:-1]):
        a = t - film.zero
        q = film.t[(film.t >= a) & (film.t < min(marks[i + 1][0] - film.zero, a + 6)) & (film.d > 0.02)]
        g = np.diff(q) * 1000
        g = g[g < 400]
        if len(g) > 5:
            every.append(g)
            worst.append((g.max(), next((y for tt, y in events if tt > t and y.startswith("slide")), "")))
    if every:
        g = np.concatenate(every)
        w = max(worst)
        out.append(f"motion: {len(g)} pictures, typically {np.median(g):.0f} ms apart, {100 * (g > 50).mean():.1f}% over 50 ms; longest {w[0]:.0f} ms, going to {w[1]}")
    autos = {s.n for s in deck.slides if s.auto is not None}
    prev = None
    for t, x in events:
        m = re.fullmatch(r"slide (\d+) click (\d+)~?", x)
        if not m:
            continue
        n = int(m[1])
        if prev in autos and n != prev:
            a = t - film.zero
            near = (film.t > a - 0.3) & (film.t < a + 0.35) & (film.d > 0.02)
            if near.sum() > 2:
                # how much the picture changes within 100 ms, at the cut and around it: what a stall delays is no jump, and a
                # clip of 30 pictures a second, shown 60 times, is no series of jumps either
                total = np.concatenate([[0.0], np.cumsum(film.d)])
                pace = lambda t1, t2: np.array([total[np.searchsorted(film.t, t, "right")] - total[np.searchsorted(film.t, t - 0.1, "right")]
                                                for t in np.arange(t1, t2, 0.01)])
                step = pace(a - 0.2, a + 0.3).max() / max(np.median(pace(a - 0.9, a - 0.25)), np.median(pace(a + 0.35, a + 0.9)), 0.3)
                pause = np.diff(film.t[near]).max() * 1000
                out.append(f"{'! visible:' if pause > 160 or step > 2 else ' '} slide {prev} hands over to {n}: longest pause {pause:.0f} ms, "
                           f"fastest change {step:.1f}x that of the moments around it")
        prev = n
    return out


def _changes(a: Deck, b: Deck):
    out = ["saved by PowerPoint:"]
    for x, y in zip(a.slides, b.slides):
        d = []
        if [len(s) for s in x.steps] != [len(s) for s in y.steps]:
            d.append(f"effects per step {[len(s) for s in x.steps]} -> {[len(s) for s in y.steps]}")
        for what, f in (("nextAc", lambda s: [q.get("nextAc") for q in s.xml.iter(P + "seq")]), ("auto-advance", lambda s: s.auto),
                        ("sounds", lambda s: sorted((m.get("vol", "50000"), m.get("numSld", "1"), m.get("mute", "0")) for m in s.xml.iter(P + "cMediaNode"))),
                        ("jumps", lambda s: [c.get("cmd") for c in s.xml.iter(P + "cmd")])):
            if f(x) != f(y):
                d.append(f"{what} {f(x)} -> {f(y)}")
        out += [f"! slide {x.n}: {t}" for t in d]
    return out + (["  every step, sound and advance time is as it was"] if len(out) == 1 else [])


# ------------------------------------------------------------------ presses into pauses, for a film of the deck
def _cut(ctn, left):
    """A camera move that would outlast its slide: the same speed, stopped with the slide (PowerPoint waits for running effects)."""
    for b in ctn.iter(P + "cBhvr"):
        c, move = b.find(P + "cTn"), b.getparent()
        d = _num(c.get("dur"))
        if d <= left:
            continue
        k = max(left, 0.05) / d
        c.set("dur", str(round(d * k * 1000)))
        if move.tag == P + "animScale" and move.find(P + "by") is not None:
            by = move.find(P + "by")
            for a in "xy":
                by.set(a, str(round(100000 + (int(by.get(a)) - 100000) * k)))
        elif move.tag == P + "animMotion":
            n = [float(v) for v in re.findall(r"-?[\d.]+(?:[eE]-?\d+)?", move.get("path", ""))]
            if len(n) == 4:
                move.set("path", f"M {n[0]} {n[1]} L {n[0] + (n[2] - n[0]) * k:.6f} {n[1] + (n[3] - n[1]) * k:.6f} E")


def timed(path, out, read=3.3, least=1.2, most=7.0):
    """A copy that plays by itself: after each step it waits for its new words to be read (`read` words a second)."""
    deck = Deck(path)
    with tempfile.TemporaryDirectory() as tmp:
        seconds = {}
        for part in {p for s in deck.slides for p, _ in s.media.values()}:
            f = os.path.join(tmp, hashlib.md5(part.encode()).hexdigest()[:8] + posixpath.splitext(part)[1])
            with open(f, "wb") as h:
                h.write(deck.zip.read(part))
            seconds[part] = _seconds(f)
    new = {}
    for s in deck.shown:
        if s.auto is not None:
            continue
        words = {sp.find(".//" + P + "cNvPr").get("id"): len("".join(t.text or "" for t in sp.iter(A + "t")).split()) for sp in s.xml.iter(P + "sp")
                 if sp.find(".//" + A + "alpha[@val='0']") is None}
        waits = [{c.find(".//" + P + "spTgt").get("spid") for c, _, _ in fx if c.get("presetClass") == "entr"} for fx in s.steps]
        first = sum(n for i, n in words.items() if not any(i in w for w in waits))
        main = next((c for c in s.xml.iter(P + "cTn") if c.get("nodeType") == "mainSeq"), None)
        t, begins = 0.0, []
        pars = list(main.find(P + "childTnLst")) if main is not None else []
        if len(pars) < len(s.steps):
            pars.insert(0, None)                                   # no automatic step: the first press comes after a look at the slide
        for k in range(len(s.steps)):
            begins.append(t)
            if pars[k] is not None and k:
                for c, _, _ in s.steps[k]:
                    cond = c.find(f"{P}stCondLst/{P}cond")
                    cond.set("delay", str(int(cond.get("delay") or 0) + round(t * 1000)))
                    c.set("nodeType", "withEffect")
            n = sum(words.get(i, 0) for i in waits[k]) + (first if k == 0 else 0)
            t += s.length(k, seconds) + min(most, max(least, n / read))
        for begin, fx in zip(begins, s.steps):
            for c, a, _ in fx:
                if c.get("presetClass") in ("emph", "path"):
                    _cut(c, t - begin - a - 0.05)
        if len(pars) > 1:
            real = [p for p in pars if p is not None]
            head = real[0]
            ctn = head.find(P + "cTn")
            start = ctn.find(P + "stCondLst")
            if len(start) < 2:                                     # it used to wait for a press
                start.append(etree.fromstring(f'<p:cond xmlns:p="{P[1:-1]}" evt="onBegin" delay="0"><p:tn val="{main.get("id")}"/></p:cond>'))
            into = next(c for c in ctn.iter(P + "cTn") if c is not ctn and not c.get("presetClass")).find(P + "childTnLst")
            for p in real[1:]:
                for inner in p.find(f"{P}cTn/{P}childTnLst"):
                    into.extend(list(inner.find(f"{P}cTn/{P}childTnLst")))
                p.getparent().remove(p)
        tr = list(s.xml.iter(P + "transition"))
        if not tr:
            tr = [etree.Element(P + "transition")]
            after = s.xml.find(P + "clrMapOvr")
            (after if after is not None else s.xml.find(P + "cSld")).addnext(tr[0])
        for e in tr:
            e.set("advTm", str(round(t * 1000)))
        new[s.part] = etree.tostring(s.xml, xml_declaration=True, encoding="UTF-8", standalone=True)
        print(f"slide {s.n}: {len(s.steps) - 1} presses become {t:.1f} s")
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for i in deck.zip.infolist():
            z.writestr(i, new.get(i.filename) or deck.zip.read(i.filename))
    print(f"{out}: export it with  render.py {os.path.basename(out)} --film preview.mp4")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx")
    ap.add_argument("--out", default="rehearsal")
    ap.add_argument("--early", action="store_true")
    ap.add_argument("--jumps", action="store_true")
    ap.add_argument("--resave", action="store_true")
    ap.add_argument("--slides", default="", help="only these, e.g. 4-9 (music that starts on an earlier slide is not heard then)")
    ap.add_argument("--no-video", action="store_true", help="presses and sound only")
    ap.add_argument("--keep", action="store_true", help="keep the recording (show.mkv)")
    ap.add_argument("--timed", metavar="PPTX", help="write a self-playing copy for a video export, and stop")
    a = ap.parse_args()
    if a.timed:
        return timed(a.pptx, a.timed)
    m = re.fullmatch(r"(\d+)(-(\d*))?", a.slides or "1-")
    if not m:
        ap.error("--slides wants 4-9, 4- or 4")
    lo, hi = int(m[1]), int(m[3] or 0) if m[2] else int(m[1])
    sys.exit(1 if rehearse(a.pptx, os.path.abspath(a.out), a.early, a.jumps, a.resave, lo, hi, not a.no_video, a.keep) else 0)


if __name__ == "__main__":
    main()
