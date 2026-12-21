"""Music for a talk: present while nobody speaks, then a quiet, even bed that stays under the voice.

    python score.py dips  theme.mp3                                        # where its phrases end
    python score.py talk  theme.mp3 --out music_talk.m4a --minutes 12      # slide 1 up to the clip
    python score.py voice theme.mp3 --out music_voice.m4a --clip speech.mp4 --stop 150 [--back 147]

The music can be several pieces, joined with a crossfade: theme.mp3@0-178 finale.mp3@60-

talk    the first --loud seconds at full presence (the cover, before the first word), then low and even. The music is
        repeated until --minutes are covered, because a loop would bring the loud opening back under the speaker.
voice   for a clip that talks. The file holds: --lead seconds of music (what plays while the slide waits for its press),
        a silence as long as the clip, the music again from --back, and repeats of it for --minutes.
        PowerPoint cannot stop music that started on an earlier slide, but it can send a sound of the SAME slide to
        another second of its own file: the press that starts the clip jumps to the silence, and the music comes back
        by itself. LiveDeck.score(talk, voice, video=slide, lead=70) wires both files (stage.py).

Levels are loudness as the ear hears it (LUFS, ITU-R BS.1770). --level is what comes out of PowerPoint with the
speaker icon's volume at --volume percent, so the presenter can still turn it up as well as down.
Needs ffmpeg and numpy. Only music the user owns, had generated for them, or has a licence for.
"""
from __future__ import annotations

import argparse
import math
import os
import re
import subprocess

import numpy as np

SR = 48000


def load(path) -> np.ndarray:
    raw = subprocess.run(["ffmpeg", "-v", "error", "-i", path, "-vn", "-f", "f32le", "-ac", "2", "-ar", str(SR), "-"],
                         capture_output=True, check=True).stdout
    return np.frombuffer(raw, np.float32).reshape(-1, 2).astype(np.float64)


def pieces(specs, cross=8.0, end_fade=6.0) -> np.ndarray:
    """"a.mp3@0-178", "b.mp3@60-" ... joined with equal-power crossfades; the end fades out."""
    out = np.zeros((0, 2))
    for spec in [specs] if isinstance(specs, str) else specs:
        m = re.fullmatch(r"(.+)@([\d.]*)-([\d.]*)", spec)
        path, a, b = m.groups() if m else (spec, "", "")
        x = load(path)
        x = x[int(float(a or 0) * SR):int(float(b) * SR) if b else len(x)]
        n = min(int(cross * SR), len(out), len(x))
        if n:
            u = np.linspace(0, np.pi / 2, n)[:, None]
            x = np.concatenate([out[-n:] * np.cos(u) + x[:n] * np.sin(u), x[n:]])
            out = out[:-n]
        out = np.concatenate([out, x])
    return fade(out, 0.0, end_fade)


def loudness(x, step=0.1, win=3.0) -> np.ndarray:
    """LUFS in a sliding window, one value every `step` seconds."""
    f = np.fft.rfftfreq(len(x), 1 / SR)
    z = np.exp(-2j * np.pi * f / SR)
    h = ((1.53512485958697 - 2.69169618940638 * z + 1.19839281085285 * z ** 2) / (1 - 1.69065929318241 * z + 0.73248077421585 * z ** 2)
         * (1 - 2 * z + z ** 2) / (1 - 1.99004745483398 * z + 0.99007225036621 * z ** 2))
    e = sum(np.fft.irfft(np.fft.rfft(x[:, c]) * h, len(x)) ** 2 for c in (0, 1))
    s = np.concatenate([[0], np.cumsum(e)])
    c = (np.arange(0, len(x) / SR, step) * SR).astype(int)
    a, b = np.clip(c - int(win / 2 * SR), 0, len(x)), np.clip(c + int(win / 2 * SR), 0, len(x))
    return -0.691 + 10 * np.log10(np.maximum(s[b] - s[a], 0) / np.maximum(b - a, 1) + 1e-12)


def overall(curve) -> float:
    """One figure for a loudness curve: the mean of what is really playing (gated 10 LU under the first mean)."""
    p = 10 ** (curve[curve > -70] / 10)
    return float(10 * np.log10(p[p > p.mean() / 10].mean())) if len(p) else -70.0


def ride(x, level=-28.0, front=(), volume=50, keep=0.35) -> np.ndarray:
    """A hand on the fader: the music keeps `keep` of its own rises and falls and stays around `level`.
    front: [(from, to, level, seconds to come down)] where nobody speaks. Fades in the music stay fades."""
    curve = loudness(x)
    ref, t = overall(curve), np.arange(len(curve)) * 0.1
    want = level + keep * (np.clip(curve, ref - 14, ref + 5) - ref)
    for a, b, lv, ease in front:
        k = np.clip((t - a) / 0.01, 0, 1) * np.clip(1 - (t - b) / ease, 0, 1)
        k = k * k * (3 - 2 * k)
        want = want * (1 - k) + np.maximum(want, lv) * k
    gain = np.minimum(want - curve, level - ref + (15 if len(front) else 11))
    k = np.exp(-0.5 * (np.arange(-40, 41) / 12.0) ** 2)
    gain = np.convolve(np.pad(gain, 40, mode="edge"), k / k.sum(), "valid")
    gain = np.interp(np.arange(len(x)) / SR, t, gain)
    return x * (10 ** ((gain - 20 * np.log10(volume / 100)) / 20))[:, None]


def fade(x, fin=0.0, fout=0.0) -> np.ndarray:
    e = np.ones(len(x))
    a, b = min(int(fin * SR), len(x)), min(int(fout * SR), len(x))
    if a:
        e[:a] = np.sin(np.linspace(0, np.pi / 2, a)) ** 2
    if b:
        e[len(x) - b:] *= np.cos(np.linspace(0, np.pi / 2, b)) ** 2
    return x * e[:, None]


def write(x, path):
    peak = 20 * math.log10(np.abs(x).max() + 1e-9)
    if peak > -1:
        raise ValueError(f"the peaks would clip ({peak:+.1f} dB): use a lower --level / --front, or a higher --volume")
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    subprocess.run(["ffmpeg", "-v", "error", "-y", "-f", "f32le", "-ar", str(SR), "-ac", "2", "-i", "-", "-c:a", "aac", "-b:a", "160k",
                    "-map_metadata", "-1", "-movflags", "+faststart", path], input=x.astype(np.float32).tobytes(), check=True)
    print(f"{path}: {len(x) / SR:.1f} s, {os.path.getsize(path) / 1e6:.1f} MB, peak {peak:.1f} dB")
    return path


def talk(music, out, minutes=10.0, loud=10.0, level=-28.0, front=-22.5, volume=50):
    x = pieces(music)
    first = ride(x, level, [(0, loud, front, 8)] if loud else (), volume)
    more = max(0, math.ceil(minutes * 60 * SR / len(x)) - 1)
    y = np.concatenate([first, *([ride(x, level, (), volume)] * more)])
    write(y, out)
    _say(y, volume, [("opening", 0, loud), ("under the voice", loud + 8, len(y) / SR)])
    return out


def voice(music, out, silence, stop, back=None, lead=70.0, minutes=4.0, level=-28.0, front=-24.0, volume=50):
    """silence: the clip's length less 0.8 s, so the music enters under its last breath. stop / back: where in the music it
    stops and goes on (the same place, or a little earlier when that is where a phrase begins)."""
    x = pieces(music)
    back = stop if back is None else back
    if stop < lead:
        raise ValueError(f"--stop {stop} is inside the first {lead} s: use a later phrase, or a shorter --lead (and give it to LiveDeck.score)")
    quiet = ride(x, level, (), volume)
    before = fade(quiet[int((stop - lead) * SR):int(stop * SR)], 1.2, 2.0)
    after = fade(ride(x[int(back * SR):], level, [(0, 5, front, 6)], volume), 3.3)
    parts, have = [before, np.zeros((int(silence * SR), 2)), after], len(after) / SR
    while have < minutes * 60:
        again = quiet[:int((minutes * 60 - have) * SR)]
        parts += [np.zeros((SR, 2)), again]
        have += 1 + len(again) / SR
    y = fade(np.concatenate(parts), 0, 6.0)
    write(y, out)
    print(f"jump to {lead:g} s when the clip starts; silent for {silence:.1f} s; then {have / 60:.1f} more minutes of music")
    _say(y, volume, [("before the clip", 2, lead - 2), ("just after it", lead + silence + 3, lead + silence + 8),
                     ("later", lead + silence + 14, len(y) / SR - 6)])
    return out


def _say(y, volume, parts):
    curve = loudness(y) + 20 * np.log10(volume / 100)
    for name, a, b in parts:
        c = curve[int(a * 10):max(int(b * 10), int(a * 10) + 1)]
        print(f"  {name:16s} {overall(c):6.1f} LUFS  ({np.percentile(c, 5):.0f} to {np.percentile(c, 95):.0f})")


def dips(path, count=12):
    """Places where a phrase ends: quiet moments with louder music on both sides. Good for --stop and --back."""
    c = loudness(load(path), step=0.1, win=0.5)
    w, found = 40, []
    for i in range(w, len(c) - w):
        if c[i] == c[i - 8:i + 9].min():
            rise = min(np.percentile(c[i - w:i], 80), np.percentile(c[i:i + w], 80)) - c[i]
            if rise > 3 and (not found or i - found[-1][0] > 20):
                found.append((i, rise))
    for i, rise in sorted(sorted(found, key=lambda f: -f[1])[:count]):
        print(f"{i / 10:7.1f} s   {c[i]:6.1f} LUFS, {rise:.0f} dB under its surroundings")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("what", choices=["dips", "talk", "voice"])
    ap.add_argument("music", nargs="+", help="file, or file@from-to (seconds); several are joined")
    ap.add_argument("--out")
    ap.add_argument("--minutes", type=float, help="talk: how long the talk may last (10). voice: music after the clip (4)")
    ap.add_argument("--loud", type=float, default=10.0, help="seconds at the start with nobody speaking; 0 = none")
    ap.add_argument("--level", type=float, default=-28.0, help="under the voice, LUFS")
    ap.add_argument("--volume", type=int, default=50, help="the volume PowerPoint will play it at, percent")
    ap.add_argument("--clip", help="the talking clip: the silence is as long as it, less 0.8 s")
    ap.add_argument("--silence", type=float, help="or say how long, in seconds")
    ap.add_argument("--stop", type=float, help="where the music stops for the clip")
    ap.add_argument("--back", type=float, help="where it goes on from (default: --stop)")
    ap.add_argument("--lead", type=float, default=70.0)
    a = ap.parse_args()
    if a.what == "dips":
        return dips(a.music[0])
    if not a.out:
        ap.error("--out is missing")
    if a.what == "talk":
        return talk(a.music, a.out, a.minutes or 10.0, a.loud, a.level, volume=a.volume)
    if a.clip and a.silence is None:
        d = float(subprocess.run(["ffprobe", "-v", "error", "-show_entries", "format=duration", "-of", "csv=p=0", a.clip],
                                 capture_output=True, check=True, text=True).stdout)
        a.silence = d - 0.8
        print(f"the clip: {d:.1f} s, speaks at {overall(loudness(load(a.clip))):.1f} LUFS")
    if a.silence is None or a.stop is None:
        ap.error("voice needs --clip (or --silence) and --stop")
    voice(a.music, a.out, a.silence, a.stop, a.back, a.lead, a.minutes or 4.0, a.level, volume=a.volume)


if __name__ == "__main__":
    main()
