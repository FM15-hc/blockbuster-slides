"""Example build: a short live talk where every press gives one result. It uses each tool of stage.py once, and it is
the deck the tools are tested on.

    python live_talk.py OUT_DIR
    python ../scripts/rehearse.py OUT_DIR/walls.pptx --out OUT_DIR/rehearsal

  1 cover      music starts; the recipe's reveal plays by itself
  2 words      a sentence, then one part of it lights up
  3 gate       a wall with an opening; the same picture fills slide 4 (Morph)
  4 city       a fact, then a correction: one line leaves, another takes its place
  5 passage    a camera move as a clip; it runs and moves on by itself
  6 rows       one row per press, over the passage's last frame
  7 the clip   the press starts it and the music steps aside; its words come when it ends
  8 closing    the camera pulls back to rest

The pictures, the two clips and the music are drawn by stand_ins() so that this runs anywhere. In a real deck they are
photos, a filmed or rendered move, a person talking and real music; the code above stays the same.
"""
import os
import subprocess
import sys
import wave

import numpy as np
from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "scripts"))

import score  # noqa: E402
from backdrop import fbm, scene  # noqa: E402
from cinematic import IN, H, W, add_picture, add_rule, add_text  # noqa: E402
from stage import LiveDeck, add_video, leave, light_words, passage, preload, shade, still, window, zoomed  # noqa: E402

GOLD = "E9B872"


def say(slide, text, x, y, w, size=32, **kw):
    """Text of the talk: positions in inches, always from the left."""
    return add_text(slide, text, x * IN, y * IN, w * IN, font=kw.pop("font", "Garamond"), size=size, align="left", **kw)


def build(out, a):
    deck = LiveDeck(style="epic", assets_dir=os.path.join(out, "assets"))

    # 1 -- a recipe: its own reveal is the step that plays by itself
    deck.chapter(a["dusk"], None, "THE WALLS\nOF ROME", kicker="AD 271", notes="Ten seconds of music before the first word.")

    # 2 -- the second press lights words that are already there
    s = deck.new_slide("The old wall was useless by then.", transition="fade")
    add_picture(s, a["dusk"], 0, 0, W, H, opacity=0.30)
    line = say(s, "Rome's last wall was six centuries old.\nAurelian's new one ran for 19 kilometres.", 1.1, 1.2, 11, size=38)
    st = deck.stage(s)
    st.fade(line, at=0.2, dur=0.8)
    st.click("the length in the light").fade(light_words(s, line, ["19 kilometres"], color=GOLD, underline=True))

    # 3 -- the opening shows, at its real size, the part of the next picture that lies behind it
    s = deck.new_slide("Pause before the question.", transition="fade")
    add_picture(s, a["wall"], 0, 0, W, H, name="!!Wall")
    window(s, a["city_first"], 8.3 * IN, 1.5 * IN, 2.9 * IN, 5.0 * IN, name="!!Gate")
    q = say(s, "Who was inside?", 1.1, 3.2, 6.5, size=44)
    deck.stage(s).click("the question").fade(q)

    # 4 -- Morph opens it. The wall comes along, closer, or it would fade to black on the way
    city = s = deck.new_slide("Say the number, wait, then the second one.", transition="morph", duration=1.2)
    add_picture(s, a["wall"], *zoomed(s, 2.4, 9.75 * IN, 4.0 * IN), name="!!Wall")
    window(s, a["city_first"], 0, 0, W, H, name="!!Gate")
    old = say(s, "A million people, once", 1.1, 6.1, 9, size=40)
    new = say(s, "Half of them by the time of the wall", 1.1, 6.1, 11, size=40)
    st = deck.stage(s)
    st.click("a million").wipe(old)
    st.click("half").wipe_out(old, dur=0.3, direction="right").wipe(new, at=0.3)

    # 5 -- no press on this slide: the next one belongs to slide 6
    s = deck.new_slide("Nothing to press here.")
    st = deck.stage(s)
    last = passage(st, a["push"])
    leave(st, [new])

    # 6 -- the passage's last frame, so the cut cannot be seen; whatever the clip did not have fades in. One row per press
    rows = s = deck.new_slide("One row, one sentence.", transition="none")
    add_picture(s, last, 0, 0, W, H, name="Last frame of the passage")
    st = deck.stage(s).fade(shade(s, opacity=0.8), dur=0.8)
    for i, (n, what) in enumerate((("383", "towers"), ("18", "main gates"), ("116", "latrines"))):
        y = 1.9 + 1.3 * i
        rule = add_rule(s, 1.1 * IN, (y + 1.05) * IN, 5.2 * IN, 1.0, GOLD, 0.7)
        st.click(what).wipe(rule, dur=0.4).fade(say(s, n, 1.1, y, 2.2, size=48, color=GOLD), at=0.1)
        st.fade(say(s, what, 3.3, y + 0.16, 4, size=34), at=0.2)
    preload(city, rows)                                            # decoded early: slide 6 cannot stall behind the passage

    # 7 -- the press starts the clip. skip=True: a nervous second press shows its ending, it does not lose the slide
    clip = s = deck.new_slide("Press once. Say nothing until it ends.", transition="fade")
    v = add_video(s, a["speaker"], 0, 0, W, H, name="The speaker")
    end = add_picture(s, still(a["speaker"], -1), 0, 0, W, H, name="Last frame of the clip")
    words = say(s, "What he said, for those who missed a word", 1.1, 6.2, 11, size=32)
    st = deck.stage(s, skip=True)
    st.click("the clip").video(v).appear(end, at=v.seconds - 0.05).fade(words, at=v.seconds, dur=0.6)

    # 8 -- the camera ends at rest, so nothing jumps if somebody goes back and returns
    s = deck.new_slide("Leave it on screen for the questions.", transition="fade_black", duration=1.4)
    back = add_picture(s, a["dusk"], 0, 0, W, H, opacity=0.5)
    deck.stage(s).dolly_from([back], 1.12, about=(0.66, 0.6), dur=9)
    deck.stage(s).fade(say(s, "What do we build walls against?", 1.1, 1.4, 11, size=46), at=1.0, dur=1.2)

    # the music knows the slides, so it comes last
    deck.score(a["music_talk"], a["music_voice"], video=clip, lead=30)
    deck.save(os.path.join(out, "walls.pptx"))
    for n, (slide, brings, seconds) in enumerate(deck.cues(), 1):  # the raw material of the presenter's cue sheet
        print(f"press {n:2d}  slide {slide}: {brings}" + (f"  (wait {seconds:.0f} s)" if seconds >= 2 else ""))
    return os.path.join(out, "walls.pptx")


# ------------------------------------------------------------------ stand-ins for real material
def stand_ins(out):
    os.makedirs(out, exist_ok=True)
    a = {k: os.path.join(out, f) for k, f in dict(dusk="dusk.jpg", city="city.jpg", wall="wall.jpg", push="push.mp4", speaker="speaker.mp4",
                                                  music="music.wav", music_talk="music_talk.m4a", music_voice="music_voice.m4a").items()}
    if not os.path.exists(a["music_voice"]):
        scene(a["dusk"], palette="dusk", motif="castle", seed=12)
        scene(a["city"], palette="night", motif="city", seed=7)
        n = fbm(1080, 1920, 3, octaves=6, base=4)
        yy, xx = np.mgrid[0:1080, 0:1920]
        joint = (yy % 108 < 4) | ((xx + (yy // 108 % 2) * 120) % 240 < 4)
        stone = (26 + 34 * n) * np.where(joint, 0.45, 1.0)
        Image.fromarray(np.clip(stone[..., None] * (1.0, 0.94, 0.86), 0, 255).astype(np.uint8)).save(a["wall"], quality=92)
        big = Image.open(a["city"]).convert("RGB")
        _clip(a["push"], (_zoom(big, 1 + 0.9 * _ease(i / 74), (0.6, 0.62)) for i in range(75)))
        t = np.arange(int(5 * score.SR)) / score.SR
        talk = 0.5 * np.tanh(3 * np.sin(2 * np.pi * 140 * t + 2 * np.sin(2 * np.pi * 3 * t))) * np.clip(np.sin(2 * np.pi * 2.1 * t) + 0.3, 0, 1)
        _clip(a["speaker"], (_zoom(big, 1.5, (0.3 + 0.1 * np.sin(i / 25), 0.6)) for i in range(150)), _wav(os.path.join(out, "voice.wav"), talk))
        t = np.arange(120 * score.SR) / score.SR
        pad = sum(np.sin(2 * np.pi * f * t + k) * (0.6 + 0.4 * np.sin(2 * np.pi * t / (11 + 3 * k))) for k, f in enumerate((110, 164.8, 220, 261.6, 329.6)))
        _wav(a["music"], 0.14 * pad * np.clip(1.2 - np.cos(2 * np.pi * t / 30), 0, 1))
        score.talk(a["music"], a["music_talk"], minutes=2)
        score.voice(a["music"], a["music_voice"], silence=5 - 0.8, stop=90, back=88, lead=30, minutes=1)
    a["city_first"] = still(a["push"], 0)                          # what the clip shows first, in the clip's own colours
    return a


def _ease(u):
    return u * u * (3 - 2 * u)


def _zoom(im, k, at):
    w, h = im.width / k, im.height / k
    x, y = min(max(at[0] * im.width - w / 2, 0), im.width - w), min(max(at[1] * im.height - h / 2, 0), im.height - h)
    return im.resize((1280, 720), Image.Resampling.BICUBIC, box=(x, y, x + w, y + h))


def _clip(path, frames, sound=None):
    p = subprocess.Popen(["ffmpeg", "-v", "error", "-y", "-f", "rawvideo", "-pix_fmt", "rgb24", "-s", "1280x720", "-r", "30", "-i", "-",
                          *(["-i", sound, "-c:a", "aac", "-b:a", "128k"] if sound else []), "-vf", "scale=out_color_matrix=bt709:out_range=tv,format=yuv420p",
                          "-c:v", "libx264", "-crf", "16", "-g", "10", "-colorspace", "bt709", "-color_primaries", "bt709", "-color_trc", "bt709",
                          "-movflags", "+faststart", path], stdin=subprocess.PIPE)
    for f in frames:
        p.stdin.write(f.tobytes())
    p.stdin.close()
    if p.wait():
        raise RuntimeError("ffmpeg could not write " + path)


def _wav(path, x):
    with wave.open(path, "wb") as f:
        f.setnchannels(1), f.setsampwidth(2), f.setframerate(score.SR)
        f.writeframes((np.clip(x, -1, 1) * 32000).astype(np.int16).tobytes())
    return path


if __name__ == "__main__":
    folder = os.path.abspath(sys.argv[1] if len(sys.argv) > 1 else "walls_out")
    print("saved", build(folder, stand_ins(os.path.join(folder, "img"))))
