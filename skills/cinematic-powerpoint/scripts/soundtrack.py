"""Add music to a deck: a score that runs across the whole deck, or a cue on one slide.

    python soundtrack.py deck.pptx music.mp3 [--out deck_scored.pptx] [--volume 0.5] [--fade 3]
    python soundtrack.py deck.pptx intro.mp3 --slide 1 --slides 2 --no-loop --name intro
    python soundtrack.py deck.pptx music.mp3 --slide 13 --slides 1 --start 148 --no-loop --name outro

Defaults (no options) are the classic score: starts with slide 1, plays across every slide, loops.
  --slide N      the slide the audio starts on (1-based)
  --slides K     how many slides it keeps playing across (numSld; 0 = all of them)
  --no-loop      play once (a cue) instead of looping (a bed)
  --start/--end  trim the file, in seconds (PowerPoint's Trim Audio)
  --fade-in/--fade-out  seconds; --fade sets both. Fades apply to the trimmed clip.
  --name         shape name; a run replaces an earlier audio with the same name on that slide,
                 so several cues (an intro, an outro) can live in one deck.

For cues with exact fades it is often easier to cut the clip first with ffmpeg
(-ss/-t, afade) and insert it with --fade 0. A self-playing deck exports to MP4 with the audio.

PowerPoint itself inserts the audio (Windows + PowerPoint, via COM), so the file is exactly what
Insert > Audio would make: embedded, hidden icon, starts automatically. One change: a sound that
plays across slides gets a 1 ms play effect, as PowerPoint's own background sound has. With the
file's length, a slide show keeps a slide that moves on by itself until the music has ended.
Use music the user owns, generated for them (e.g. their own Gemini/Lyria tracks) or licensed
for reuse; never download music unasked.
"""
from __future__ import annotations

import argparse
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

PS = r"""
param($pptx, $music, $out, $volume, $fadein, $fadeout, $slide, $name, $start, $end)
$ErrorActionPreference = 'Stop'
# PowerPoint is closed at the end only if no PowerPoint that a person started was running: theirs stays, even empty.
$bot = @(Get-CimInstance Win32_Process -Filter "Name='POWERPNT.EXE'" | Where-Object { $_.CommandLine -notmatch '/automation' }).Count -eq 0
$app = New-Object -ComObject PowerPoint.Application
$pres = $app.Presentations.Open($pptx, $false, $false, $false)
try {
  $s = $pres.Slides.Item([int]$slide)
  foreach ($sh in @($s.Shapes)) { if ($sh.Name -eq $name) { $sh.Delete() } }
  $m = $s.Shapes.AddMediaObject2($music, $false, $true, 0, 0, 48, 48)
  $m.Name = $name
  # PowerPoint centres the icon whatever position AddMediaObject2 is given: park it on the
  # pasteboard right of the slide, where the editor shows it and no export or slide show does.
  $m.Left = [single]($pres.PageSetup.SlideWidth + 24)
  $m.Top = [single](24 + 60 * (@($s.Shapes | Where-Object { $_.Type -eq 16 }).Count - 1))
  $m.MediaFormat.Volume = [single]$volume
  if ([double]$start -gt 0) { $m.MediaFormat.StartPoint = [int]([double]$start * 1000) }
  if ([double]$end -gt 0) { $m.MediaFormat.EndPoint = [int]([double]$end * 1000) }
  $m.MediaFormat.FadeInDuration = [int]([double]$fadein * 1000)
  $m.MediaFormat.FadeOutDuration = [int]([double]$fadeout * 1000)
  # Modern timeline API only: the legacy AnimationSettings interface rebuilds (and degrades)
  # every other animation on the slide.
  $seq = $s.TimeLine.MainSequence
  $e = $seq.AddEffect($m, 83, 0, 2)      # msoAnimEffectMediaPlay, With Previous
  $e.MoveTo(1)
  $e.Timing.TriggerDelayTime = 0
  # NOT EffectInformation.PlaySettings: that legacy object also rebuilds the slide's other
  # animations. "Play across slides" and the loop are set in the XML afterwards instead.
  $pres.SaveAs($out)
  'ok ' + $seq.Count + ' effects on slide ' + $slide
} finally {
  $pres.Close()
  if ($bot -and $app.Presentations.Count -eq 0) { $app.Quit() }
}
"""


def _slide_parts(z):
    """Slide part names in presentation order (from sldIdLst, not from the file names)."""
    pres = z.read("ppt/presentation.xml").decode("utf-8")
    rels = z.read("ppt/_rels/presentation.xml.rels").decode("utf-8")
    target = {}
    for rel in re.findall(r"<Relationship\b[^>]*>", rels):
        i, t = re.search(r'\bId="([^"]+)"', rel), re.search(r'\bTarget="([^"]+)"', rel)
        if i and t:
            target[i.group(1)] = t.group(1)
    m = re.search(r"<p:sldIdLst>(.*?)</p:sldIdLst>", pres, re.S)
    ids = re.findall(r'<p:sldId\b[^>]*\br:id="([^"]+)"', m.group(1) if m else "")
    return [("ppt/" + target[i]).replace("ppt//ppt/", "ppt/").replace("ppt/ppt/", "ppt/") for i in ids]


def _set_media(x, name, volume, num, loop):
    """Rewrite the <p:cMediaNode> of the media shape called `name` (every one on the slide if no
    shape has that name). PowerPoint leaves out attributes at their defaults (vol 50%, numSld 1,
    showWhenStopped on), so the start tag is replaced whatever it holds."""
    cnv = re.search(rf'<p:cNvPr\b[^>]*\bname="{re.escape(name)}"[^>]*>', x)
    sid = re.search(r'\bid="(\d+)"', cnv.group(0)) if cnv else None

    def fix(m):
        block = m.group(0)
        if sid and f'<p:spTgt spid="{sid.group(1)}"/>' not in block:
            return block
        block = re.sub(r'^<p:cMediaNode\b[^>]*>',
                       f'<p:cMediaNode vol="{int(round(volume * 100000))}" numSld="{num}" showWhenStopped="0">', block)
        if loop and "repeatCount=" not in block:
            block = re.sub(r'(<p:cTn id="\d+")', r'\1 repeatCount="indefinite"', block, count=1)
        return block

    return re.sub(r"<p:cMediaNode\b[^>]*>.*?</p:cMediaNode>", fix, x, flags=re.S)


def _quick_play(x, name):
    """The main-sequence play effect of the sound `name` lasts 1 ms, as PowerPoint's own background sound's does.
    AddEffect gives it the file's length, and a slide show keeps a slide that moves on by itself until its effects
    have ended: a 5-minute score held slide 1 for 5 minutes, then the rest of the deck played in silence (measured;
    the video export never waits). The sound plays on regardless, and a save in PowerPoint keeps the 1 ms."""
    cnv = re.search(rf'<p:cNvPr\b[^>]*\bname="{re.escape(name)}"[^>]*>', x)
    sid = re.search(r'\bid="(\d+)"', cnv.group(0)) if cnv else None
    a = x.find('nodeType="mainSeq"')
    if not sid or a < 0:
        return x
    b = x.find("</p:seq>", a)                                     # sequences do not nest: the main one ends here
    main = re.sub(rf'(<p:cmd type="call" cmd="playFrom\([^"]*\)"><p:cBhvr><p:cTn id="\d+" dur=")\d+'
                  rf'("[^>]*/><p:tgtEl><p:spTgt spid="{sid.group(1)}"/>)', r"\g<1>1\g<2>", x[a:b])
    return x[:a] + main + x[b:]


def _finish_xml(path, volume, slide=1, slides=0, loop=True, name="soundtrack"):
    """After PowerPoint saves: (1) the audio `name` on `slide` plays across `slides` slides
    (0 = all), loops or not, and hides its icon; across slides, its play effect lasts 1 ms
    (_quick_play), while a sound of one slide keeps its length, so a slide that moves on by
    itself waits for it; (2) nextAc="none" again everywhere (PowerPoint writes "seek"), so a
    click during a long camera move goes to the next slide instead of fast-forwarding the move."""
    tmp = path + ".tmp"
    with zipfile.ZipFile(path) as z, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as o:
        part = _slide_parts(z)[slide - 1]
        for info in z.infolist():
            data = z.read(info.filename)
            if info.filename.startswith("ppt/slides/slide") and info.filename.endswith(".xml"):
                x = data.decode("utf-8").replace('nextAc="seek"', 'nextAc="none"')
                if info.filename == part:
                    num = 999 if slides <= 0 else slides
                    x = _set_media(x, name, volume, num, loop)
                    if num != 1:
                        x = _quick_play(x, name)
                data = x.encode("utf-8")
            o.writestr(info, data)
    shutil.move(tmp, path)


def add_audio(pptx, music, out=None, *, volume=0.5, fade_in=3.0, fade_out=3.0, slide=1, slides=0,
              loop=True, name="soundtrack", start=0.0, end=0.0):
    """Insert `music` on `slide` (1-based) of `pptx` and save to `out` (default: in place).
    slides=0 plays across the rest of the deck; loop=False plays it once. Returns `out`."""
    if sys.platform != "win32":
        raise RuntimeError("soundtrack needs Windows + PowerPoint. Elsewhere: Insert > Audio > Play in Background.")
    src = os.path.abspath(pptx)
    out = os.path.abspath(out or src)
    with tempfile.NamedTemporaryFile("w", suffix=".ps1", delete=False, encoding="utf-8-sig") as f:
        f.write(PS)
        ps1 = f.name
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1, src,
                            os.path.abspath(music), out, str(volume), str(fade_in), str(fade_out), str(slide),
                            name, str(start), str(end)],
                           capture_output=True, text=True, timeout=600)
    finally:
        os.unlink(ps1)
    if r.returncode != 0 or not r.stdout.strip().startswith("ok"):
        raise RuntimeError(r.stderr.strip() or r.stdout.strip())
    _finish_xml(out, volume, slide, slides, loop, name)
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx")
    ap.add_argument("music")
    ap.add_argument("--out")
    ap.add_argument("--volume", type=float, default=0.5)
    ap.add_argument("--fade", type=float, default=3.0, help="fade in and out, seconds")
    ap.add_argument("--fade-in", type=float)
    ap.add_argument("--fade-out", type=float)
    ap.add_argument("--slide", type=int, default=1)
    ap.add_argument("--slides", type=int, default=0, help="slides to play across (0 = all)")
    ap.add_argument("--no-loop", action="store_true")
    ap.add_argument("--name", default="soundtrack")
    ap.add_argument("--start", type=float, default=0.0)
    ap.add_argument("--end", type=float, default=0.0)
    a = ap.parse_args()
    out = a.out or os.path.splitext(os.path.abspath(a.pptx))[0] + "_scored.pptx"
    try:
        add_audio(a.pptx, a.music, out, volume=a.volume,
                  fade_in=a.fade if a.fade_in is None else a.fade_in,
                  fade_out=a.fade if a.fade_out is None else a.fade_out,
                  slide=a.slide, slides=a.slides, loop=not a.no_loop, name=a.name, start=a.start, end=a.end)
    except RuntimeError as e:
        sys.exit(str(e))
    print(out)


if __name__ == "__main__":
    main()
