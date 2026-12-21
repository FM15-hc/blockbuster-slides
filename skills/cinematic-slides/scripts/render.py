"""Render a .pptx for visual QA.

    python render.py deck.pptx --out preview/            # slide PNGs + contact.jpg
    python render.py deck.pptx --out preview/ --video    # also an MP4 with the real transitions,
                                                         # plus frames sampled mid-transition

Windows + PowerPoint: drives PowerPoint through COM (exact rendering, Morph included in video).
Elsewhere: falls back to LibreOffice (`soffice`) for stills only -- LibreOffice does not render
Morph, so judge motion only from the PowerPoint video.
"""
from __future__ import annotations

import argparse
import glob
import os
import shutil
import subprocess
import sys
import tempfile

from PIL import Image, ImageDraw

PS_SCRIPT = r"""
param($pptx, $outdir, $video, $w, $h, $seconds, $vres)
$ErrorActionPreference = 'Stop'
# PowerPoint is closed at the end only if no PowerPoint that a person started was running: theirs stays, even empty.
$bot = @(Get-CimInstance Win32_Process -Filter "Name='POWERPNT.EXE'" | Where-Object { $_.CommandLine -notmatch '/automation' }).Count -eq 0
$app = New-Object -ComObject PowerPoint.Application
$pres = $app.Presentations.Open($pptx, $true, $false, $false)
try {
  $report = @()
  foreach ($s in $pres.Slides) {
    $s.Export((Join-Path $outdir ("slide_{0:D2}.png" -f $s.SlideIndex)), 'PNG', [int]$w, [int]$h)
    $seq = $s.TimeLine.MainSequence
    $fx = @()
    for ($i = 1; $i -le $seq.Count; $i++) {
      $e = $seq.Item($i)
      $fx += ('{0}:{1}@{2:N1}s/{3:N1}s' -f $e.EffectType, $e.Shape.Name, $e.Timing.TriggerDelayTime, $e.Timing.Duration)
    }
    $t = $s.SlideShowTransition
    $report += [pscustomobject]@{ slide = $s.SlideIndex; effects = $seq.Count; entry = $t.EntryEffect;
      advance = $(if ($t.AdvanceOnTime) { $t.AdvanceTime } else { $null }); detail = $fx }
  }
  $report | ConvertTo-Json -Depth 4 | Out-File -Encoding utf8 (Join-Path $outdir 'timing.json')
  if ($video -ne '') {
    # CreateVideo(file, useTimings, defaultSlideSeconds, vertRes, fps, quality): slides with their own
    # auto-advance time keep it; the others last $seconds, long enough for their animations to play.
    $pres.CreateVideo($video, $true, [int]$seconds, [int]$vres, 30, 90)
    $t = 0
    while ($pres.CreateVideoStatus -eq 1 -or $pres.CreateVideoStatus -eq 2) {
      Start-Sleep -Milliseconds 500; $t += 0.5
      if ($t -gt 900) { throw 'video export timed out' }
    }
    if ($pres.CreateVideoStatus -ne 3) { throw ('video export failed, status ' + $pres.CreateVideoStatus) }
  }
} finally {
  $pres.Close()
  if ($bot -and $app.Presentations.Count -eq 0) { $app.Quit() }
}
"""


def _powerpoint(pptx, outdir, video, w, h, seconds=6, vres=720):
    with tempfile.NamedTemporaryFile("w", suffix=".ps1", delete=False, encoding="utf-8-sig") as f:
        f.write(PS_SCRIPT)
        ps1 = f.name
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1,
                            pptx, outdir, video or "", str(w), str(h), str(seconds), str(vres)],
                           capture_output=True, text=True, timeout=3600)
        if r.returncode != 0:
            raise RuntimeError(r.stderr.strip() or r.stdout.strip())
    finally:
        os.unlink(ps1)


def _libreoffice(pptx, outdir):
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        raise RuntimeError("Neither PowerPoint (Windows) nor LibreOffice is available for rendering.")
    subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", outdir, pptx], check=True,
                   capture_output=True, timeout=600)
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(pptx))[0] + ".pdf")
    if shutil.which("pdftoppm"):
        subprocess.run(["pdftoppm", "-png", "-r", "110", pdf, os.path.join(outdir, "slide")], check=True)
        for p in glob.glob(os.path.join(outdir, "slide-*.png")):
            n = int(p.rsplit("-", 1)[1].split(".")[0])
            os.replace(p, os.path.join(outdir, f"slide_{n:02d}.png"))
    else:
        print(f"PDF written to {pdf} (install poppler's pdftoppm for PNGs)")


def contact_sheet(outdir, cols=3, tile_w=640):
    files = sorted(glob.glob(os.path.join(outdir, "slide_*.png")))
    if not files:
        return None
    tiles = []
    for p in files:
        im = Image.open(p).convert("RGB")
        im.thumbnail((tile_w, tile_w))
        tiles.append((os.path.basename(p), im))
    th = max(t[1].height for t in tiles) + 26
    rows = (len(tiles) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * (tile_w + 10) + 10, rows * th + 10), (40, 40, 40))
    d = ImageDraw.Draw(sheet)
    for i, (name, im) in enumerate(tiles):
        x, y = 10 + (i % cols) * (tile_w + 10), 10 + (i // cols) * th
        sheet.paste(im, (x, y + 22))
        d.text((x, y + 4), name, fill=(220, 220, 220))
    out = os.path.join(outdir, "contact.jpg")
    sheet.save(out, quality=88)
    return out


def transition_frames(video, outdir, samples=40):
    """Sample frames evenly through the video so motion (Morph) can be checked as stills."""
    ff = shutil.which("ffmpeg")
    if not ff:
        return []
    # ffmpeg writes UTF-8 (non-Latin paths included); the Windows code page would fail to decode it
    probe = subprocess.run([ff, "-i", video], capture_output=True, encoding="utf-8", errors="replace")
    total = None
    for line in (probe.stderr or "").splitlines():
        if "Duration:" in line:
            hh, mm, ss = line.split("Duration:")[1].split(",")[0].strip().split(":")
            total = int(hh) * 3600 + int(mm) * 60 + float(ss)
    if not total:
        return []
    step = total / samples
    frames = []
    for i in range(samples):
        t = i * step
        p = os.path.join(outdir, f"video_{i:02d}_{t:05.1f}s.jpg")
        subprocess.run([ff, "-y", "-loglevel", "error", "-ss", f"{t:.2f}", "-i", video, "-frames:v", "1",
                        "-vf", "scale=480:-1", p], check=False)
        if os.path.exists(p):
            frames.append(p)
    # filmstrip of all samples
    ims = [Image.open(p) for p in frames]
    if ims:
        cols = 8
        w, h = ims[0].size
        strip = Image.new("RGB", (cols * w, ((len(ims) + cols - 1) // cols) * h))
        for i, im in enumerate(ims):
            strip.paste(im, ((i % cols) * w, (i // cols) * h))
        strip.save(os.path.join(outdir, "video_strip.jpg"), quality=85)
    return frames


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx")
    ap.add_argument("--out", default="preview")
    ap.add_argument("--video", action="store_true", help="export MP4 with transitions + animations (PowerPoint only)")
    ap.add_argument("--film", metavar="MP4", help="export the deck as a full-HD film to this path (implies --video)")
    ap.add_argument("--seconds", type=int, default=6, help="video length of slides with no auto-advance time")
    ap.add_argument("--samples", type=int, default=48, help="frames sampled into video_strip.jpg")
    ap.add_argument("--width", type=int, default=1600)
    a = ap.parse_args()
    pptx = os.path.abspath(a.pptx)
    out = os.path.abspath(a.out)
    os.makedirs(out, exist_ok=True)
    for old in glob.glob(os.path.join(out, "slide_*.png")) + glob.glob(os.path.join(out, "video_*.jpg")):
        os.remove(old)
    video = os.path.abspath(a.film) if a.film else (os.path.join(out, "deck.mp4") if a.video else None)
    if sys.platform == "win32":
        try:
            _powerpoint(pptx, out, video, a.width, int(a.width * 9 / 16), a.seconds, 1080 if a.film else 720)
            tj = os.path.join(out, "timing.json")
            if os.path.exists(tj):
                import json
                with open(tj, encoding="utf-8-sig") as f:
                    rows = json.load(f)
                rows = rows if isinstance(rows, list) else [rows]
                print("PowerPoint parsed: " + ", ".join(
                    f"{r['slide']}:{r['effects']}fx" + (f"/{r['advance']:.0f}s" if r.get("advance") else "")
                    for r in rows))
        except Exception as e:  # noqa: BLE001
            print(f"PowerPoint render failed ({e}); trying LibreOffice", file=sys.stderr)
            video = None
            _libreoffice(pptx, out)
    else:
        video = None
        _libreoffice(pptx, out)
    sheet = contact_sheet(out)
    print("slides:", len(glob.glob(os.path.join(out, "slide_*.png"))))
    print("contact sheet:", sheet)
    if video and os.path.exists(video):
        transition_frames(video, out, a.samples)
        print("video:", video)
        print("video strip:", os.path.join(out, "video_strip.jpg"))


if __name__ == "__main__":
    main()
