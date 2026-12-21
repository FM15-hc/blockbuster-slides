# Reel transitions: every slide is born from the one before it

Studied from a Mix Slides reel ("pov: you were asked to make the powerpoint", Instagram, 22 s).
A plain default slide turns into a high-end deck about German reunification. No slide ever just
fades in. Each one grows out of something on the slide before it, and the camera never cuts.
`scripts/reel.py` does this with Morph and nothing else. Use it to make a deck transform the same
way. It can also go onto a finished deck without changing a single thing the audience reads or
sees on a slide.

## 1. The reel, shot by shot

| Time | What happens | The idea underneath |
|---|---|---|
| 0:00-0:04 | A cheesy default slide: clip-art squares, title in a box | The "before" |
| 0:04-0:05.5 | The squares grow and recolour into the flag bands of the next background. Cut-out photos rise from the bottom edge and the title zooms in | **Shapes on slide A become the background of slide B** |
| 0:06.75-0:08.75 | The whole slide tilts back in 3D and falls into darkness. A map, a star and a figure slide in from the edges | A leaves as **one object**, and B's pieces arrive from outside the frame |
| 0:10-0:11.5 | The slide shrinks into the screen of a retro TV that stands in the next scene | **Pull-back**: A becomes a thing inside B |
| 0:13.75-0:15.25 | Red frame panels sweep in and the scene becomes a TIME magazine cover, with older covers fanned behind it | A frame element of A **becomes** B's layout |
| 0:16.5-0:17.75 | The camera pans across a kraft-paper desk from one object to the next | **One world**: the slides are places on one table, and the camera travels between them |
| 0:19.5-0:20.75 | The cover swings open like a book onto a "BERLIN WALL" spread | **The page turns**: for documents and sources |
| 0:21-0:22 | The camera tilts down the desk to "TEN-POINT PLAN" | A tilt between stacked places |

What all of it has in common:
1. **Continuity of objects.** Something you saw a moment ago is still on screen. It changed
   size, place or colour, but it never popped.
2. **Continuity of camera.** Pans and tilts cover the distance between slides as if they sat
   side by side in one space. Pull-backs put A inside B.
3. **Motion has direction and weight.** The far layers (photos) move slower than the near
   ones (words), which gives parallax. Nothing spins or bounces.
4. **Pacing.** Every move takes 1.5-2 s, then the slide holds still so it can be read. The
   reel cuts on the beat. A talk can go slower.

## 2. The moves in reel.py

```python
from reel import connect
connect(deck, a, b, "pan_left",  incoming=b_soft)        # A leaves left, B's picture slides in edge to edge
connect(deck, a, b, "tilt_down", incoming=b_soft, hold=[(a_rule, b_rule)])
connect(deck, a, b, "recede",    incoming=b_soft)        # A shrinks into the distance over B
connect(deck, a, b, "emerge",    incoming=b_soft)        # B's picture grows out of a card in A's middle
connect(deck, a, b, "page")                              # double page curl (no Morph)

# compound moves: several things happen at once, as in the reel
connect(deck, prologue, cover, "pullback", incoming=cover_soft, focus=(0.74, 0.34))
connect(deck, a, b, "fall",       incoming=b_soft)        # A tilts and drops into the dark
connect(deck, a, b, "cards",      incoming=b_soft)        # 3 Morphs: A becomes a card on a table...
connect(deck, a, b, "strips",     incoming=b_soft, title=True)        # B drops in as 7 strips
connect(deck, a, b, "dive",       incoming=b_soft, focus=(0.66, 0.42))
connect(deck, a, b, "sweep_left", incoming=b_soft, title=True)        # colour panels wipe
```

| Move | Reel shot | Use it for | Duration |
|---|---|---|---|
| `pan_left` / `pan_right` | the desk pan | slides of one chapter, one idea after the next | 1.6 s |
| `tilt_down` / `tilt_up` | the desk tilt | going deeper: cover to intro, a section to its table | 1.7 s |
| `recede` | slide into the TV | a change of scene: chapter 39 to 40, a table to a video | 1.9 s |
| `emerge` | (the reverse) | out of a video, a black card or a quote | 1.9 s |
| `page` | the cover opening | sources, bibliography, letters, a book | 1.5 s |

**The compound moves.** The simple moves above carry one idea each. Users asked for more:
"these are too simple, I want more complex ones". The reel's own shots layer two or three
motions at once, and these moves do the same:

| Move | What happens, all at once | Use it for | Duration |
|---|---|---|---|
| `pullback` | B's photo starts 2.7× close on `focus` (a face) and pulls back while it sharpens; A's words stay and dissolve | out of a black prologue onto the cover | 2.6 s |
| `fall` | A, as one object, turns −8°, shrinks to 56 % and drops out of the bottom; B is already behind it | leaving the cover, closing a section | 2.0 s |
| `cards` | **three Morphs over two bridge slides**: A shrinks onto a dark table as a gold-edged card while B's card slides in beside it; the camera glides to B's card, which straightens; it fills the frame | from an intro to the first chapter, between sections | 1.3 + 1.15 + 1.35 s |
| `strips` | B's photo drops in as 7 vertical strips from above and below in turn, over A as it settles back; B's shade fades in over them | inside a chapter, a new example | 1.8 s |
| `dive` | the camera plunges into `focus` on A (3.4×) while B's photo opens out of that point | from a detail to the next idea | 1.9 s |
| `sweep_left` / `sweep_right` | three panels (terracotta, a gold band, dark) sweep across and carry the pan | a change of mood or topic | 1.9 s |
| any + `title=True` | A's title stays where it is and its words cross-fade into B's title | slides of one series | |

How to choose: use pan inside a chapter, tilt into depth, recede when the scene changes, and
page for documents. Mix the compound moves in; one deck should use most of them. Don't use
the same move twice in a row, or three simple moves in a row. One finished deck goes:
**pullback** (prologue to cover), **fall**, **cards**, **strips**+title, **dive**,
**sweep**+title, **strips**+title, **cards**, **dive**, **sweep**+title, **fall**, recede
(into the video), emerge, page.

**Cards in detail.** `cards(deck, a, b)` inserts two bridge slides after A, marked `reel bridge`
(the `p:cSld` name) and set to advance after 0 s, so the three Morphs play as one move even
in a deck run by clicks. Each card is a copy of what the slide shows, scaled 0.44 and turned a
few degrees, on a board: a dark fill under it and a gold edge over it. B's card also shows B's
words, which on B itself are still to come: on the cards they have names of their own, so they
glide with the card and fade as it fills the frame, and B's words then arrive with their own
animation. Two things keep the photos inside the cards, because Morph does not clip:
- every copied picture is cropped to the canvas (`_canvas_part`, `_add_crop`), so a Ken Burns
  frame or a shade bigger than the slide shows only its slide-sized part;
- table-coloured curtains close round B's card (just inside its gold edge) and open past the
  slide as it fills the frame, and four bands that turn with A's card frame it as it shrinks.
They lie over B's card and under A's, so A stays in view while it leaves.

**What travels, what is held, what arrives**
- **Travels:** everything the audience sees on A at the click. That means shapes on the
  canvas that no exit has hidden and that are not atmosphere, grain or media. Full-canvas
  pictures move as the *far* layer: the main photo leaves the frame exactly as B's photo
  arrives. Other shapes are the *near* layer and move `parallax`× farther (1.3), so words
  leave faster than the photo.
- **Held in place** (Morph pairs them and they don't move):
  - kickers (`*_kicker`): a changed word cross-fades in place, e.g. «Κεφάλαιο 39» to «Κεφάλαιο 40»;
  - lens layers (`_shade`, `_vig`) that are the same picture at the same place on both slides;
  - any `hold=[(a_shape, b_shape)]` pair. B's shape takes A's name, so a rule can travel and
    become the next title's underline.
- **Arrives:** `incoming`, B's picture, staged on A where the move begins it. B's lens layers that
  are not held arrive with it, in the same place and order, so the photo is never unshaded
  for a moment. Without this a recede or a tilt between differently shaded slides flashes the
  bright photo for ~1 s before the shade fades in.
- **Never travels:** light that crosses a slide mid-way (a lens flare, a beam, a glow, sparks,
  a glint on a quote) and ends off the canvas or with an exit. It is gone by the click, so the
  moves need nothing for it. Verified with a gold light on every chapter slide of one deck.

**Nothing on either slide changes in the show.** connect() only adds staged copies and renames
shapes so that Morph pairs them. A staged copy is hidden in one of three ways: it sits off the
canvas, it is fully transparent, or it sits beneath A's opaque photo. It then sets Morph on B.
`scripts/deckdiff.py` proves this (section 5).

**On slides that wait for presses** (`LiveDeck`, `references/live.md`): stage all presses first, then
`connect()`, then `score()`. Only what is on screen at the last press of A travels, and B's card
shows only what comes by itself. Pass `duration=` about 1.4 s, because a press during a transition only
finishes it. All 14 moves were verified in slide shows with presses.
Shapes without a `!!` name get one of their own, so PowerPoint never pairs two text boxes by accident.

## 3. PowerPoint Morph behaviour this relies on (verified in video exports)

These were measured with lab decks rendered through `CreateVideo`. They hold for the PowerPoint
in Microsoft 365, December 2026.

1. **Unmatched shapes on A fade out** during the first half of the Morph, starting from their
   *current animated* state. A shape an exit already hid stays hidden, and a Ken Burns size is
   kept with no snap.
2. **Unmatched shapes on B:**
   - with an entrance effect, they stay hidden during the Morph and then play their entrance;
   - without one, they fade in during the second half. That second-half fade causes the
     shade "flash" that arrivals avoid.
3. **If nothing is paired**, the Morph dips to the slide background colour at mid-transition.
4. **Paired shapes tween from their static geometry**, not from where an animation left them.
   A forward Ken Burns ("grow by 7%") therefore snaps back to 100% when the Morph starts.
   The fix is `Deck._kb_to`, which uses `Motion.ken_burns_to`:
   - it places the picture at its *end* geometry;
   - it animates `ppt_w/ppt_h/ppt_x/ppt_y` from `#ppt_w/s`, `#ppt_x-dx` to static;
   - the camera still pushes in, and the Morph starts where the push ended. Verified: no snap.
   - Live, if the presenter clicks *before* the push ends, the photo nudges forward to its end
     size as the Morph begins: (1 - progress) × (scale - 1), e.g. 1.75% at 75% of a 7% push.
     The video export always waits for the push. For a speaker who clicks early, use a
     shorter `dur`.
5. **Staged copies must be entirely off the canvas** (their whole bounding box), or that strip
   shows on the slide. To shift by the lead edge, use `pos + size` (or `W - pos`), plus 1 EMU.
6. **Size, position, rotation and transparency tween.** Paired text with different words
   cross-fades its letters while it moves. Fonts do not scale with the box, so reel.py
   scales `sz`, spacing, insets, line widths and table rows itself.
7. **Flat to 3D rotation does not tween cleanly.** Morph rotates the 3D version and cross-fades
   in a flat ghost of it. Avoid 3D: recede, a shrink plus a dissolve, reads better.
8. **A shape hidden by a trigger entrance that never fires** is not used as a Morph start. It just
   fades in at the destination.
9. **`p15:prstTrans prst="pageCurlDouble"`** (and peelOff, curtains, fallOver, drape, wind,
   prestige) renders in the export. `set_transition(slide, "page")` writes it with a fade fallback.
11. **Morph does not clip.** A picture bigger than the slide (a Ken Burns frame at 112 %, a shade
    at 114 %) shows past the edge of anything that shrinks it into a card. Crop the copies to
    the canvas and cover the rest with shapes in the background colour (see Cards).
12. **Crop tweens.** A cropped copy on one slide and the uncropped picture on the next morph
    into each other smoothly.
13. **A fill that grows over content darkens it.** If a board's fill fades from opaque to clear
    while lying over B, B shows dimmed through the whole Morph. Put fills under the content
    and outlines over it, in the same order on every slide.
14. **A slide with `advTm="0"` (and no clicks) advances the moment its Morph ends**, in the show
    and in the export. That is how a move spans several Morphs (bridge slides).
15. **An exit at 0 s lasting 50 ms** removes a shape the instant the slide's own timeline starts,
    after the Morph. `strips` uses it: B's strips are on B only for the Morph to land on.
10. **The video export waits for running animations.** A deck of 20 s camera moves exports for
    ~12 minutes. For QA, cap every camera move at 3 s in a throwaway build (section 6).

## 4. Applying it to a deck that is already finished, without changing its content

This is what the user means by "change only how it transforms".
1. **Back up** the .pptx, the build script and anything else you will touch, into a folder
   named for the version. Check that the backup's SHA-256 matches the original.
2. **Rebuild unchanged first** and run `deckdiff.py original.pptx rebuilt.pptx`. It must say
   *visible content identical on every slide*. If it does not, the build script has drifted
   from the deck: fix that before you add anything.
3. **Prepare each slide** in the build script (no visual change):
   - a picture that a pan, tilt or recede carries away: `deck._kb_to` instead of `deck._kb`;
   - keep B's soft twin (focus pull), or a picture without a fade-in, as `incoming`, e.g.
     `s._reel_in = focus_in(...)`;
   - keep each slide object in a dict by number, so the plan can name them.
4. **Write the plan** as data, and call `connect` in slide order after every slide is built and
   before `deck.save()`:
   ```python
   REEL_PLAN = [(0, 1, "pullback", dict(focus=(0.74, 0.34))), (1, 2, "fall", {}), (2, 3, "cards", {}),
                (3, 4, "strips", dict(title=True)), ..., (11, "video", "recede", {}),
                ("video", 12, "emerge", {}), (12, 13, "page", {})]
   for a, b, move, opts in REEL_PLAN:
       sa, sb = slides[a], slides[b]
       connect(deck, sa, sb, move, incoming=getattr(sb, "_reel_in", None), **opts)
   ```
5. **Keep the film separate.** A self-playing film version has its own timing and its own
   music. Leave it alone unless the user asks: a change to transitions changes slide lengths,
   and with them the music sync. (A build script can keep the two apart: `REEL = not film`.)
6. **Prove it** (section 5) and **look at it** (section 6).

## 5. Proof: deckdiff.py

```
python scripts/deckdiff.py backup/deck.pptx deck.pptx
```
Per slide it compares what the audience can see, matched by content (tag, words, image
SHA-1) rather than by shape name:
- formatting (the shape XML without id, name and position);
- geometry;
- each shape's own effects;
- speaker notes, background and media.

It reports the transition change and counts the invisible staged copies. Exit code 0 means
"visible content identical on every slide". It also:
- skips bridge slides (they only carry motion);
- matches slides by content, so a slide added in front (a prologue) is listed as new instead
  of shifting every comparison after it;
- lists sound and video files apart, as SOUND: when the user asked for different music, the
  verdict reads "visible content identical on every slide (media changed: listed above)";
- counts as staged what the audience never sees: off the canvas, fully transparent, beneath
  opaque full-canvas pictures that between them cover the whole slide, or gone in the first
  0.1 s of the slide (strips).

Differences that are expected after reel transitions, and how it reports them:
- `transition fade 1400 -> morph 1600` (or `prstTrans:pageCurlDouble`): this is the point
  of the change.
- `GEOMETRY ... scaled x1.07 about its centre`: a picture that rests where its Ken Burns ends
  (`_kb_to`). The audience sees the same push-in.
- `ANIMATION ... -[entr ...]`: entrances dropped on held shapes. The kicker or the travelled
  rule is carried in by Morph instead of fading in.
- `ANIMATION <photo>: -[('path', ...)] +[]`: the Ken Burns drift is no longer a separate motion
  path. `ken_burns_to` does the scale and the drift in one emph node of four `p:anim`.
- `(+n staged, invisible)`: the copies.

Anything under `CONTENT` is a real change. Fix it.

## 6. Looking at it

- Fast QA build: monkeypatch `motion.Motion.add` so every effect in `motion.CAMERA` lasts at
  most 3 s, build to a scratch path without music, then `render.py qa.pptx --out pv --video`.
  It takes ~3 minutes instead of ~12.
- One move only: keep the slides around it (`prs.part.drop_rel(sldId.rId)` and remove the
  `sldId` for every other slide) and render that. Four slides export in a minute.
- Find the transitions: take the mean absolute frame difference at 10 fps (96×54 grey) and
  look for runs above ~8. Then make an 8-frame strip every 0.3 s from each start:
  `ffmpeg -ss T -i deck.mp4 -vf "fps=1/0.3,scale=400:225,drawtext=fontfile='C\:/Windows/Fonts/arial.ttf':text='%{pts\:hms}':x=8:y=6:fontsize=18:fontcolor=yellow,tile=4x2" -frames:v 1 t.jpg`
  On Windows, drawtext needs an explicit `fontfile`, or Fontconfig crashes ffmpeg.
- What to look for in each strip:
  - **pan/tilt:** the two photos stay edge to edge, with no band of background between them;
    both stay shaded the whole way; words leave faster than the photo.
  - **recede:** A shrinks toward the centre and dissolves; B behind it is already shaded and
    settles from 118%.
  - **emerge:** a small card grows to full frame, with its shade growing with it.
  - **cards:** A's card is never darker than A was; no photo shows past a gold edge; B's card
    shows B's title; the last frame before B is B, not a dimmed B.
  - **strips:** strips alternate from above and below; B is shaded by the time it settles.
  - **dive / pullback:** the focus point stays put on screen while the scale changes.
  - **every move:** no pop at the start (that would be a Ken Burns snap: use `_kb_to`), and no
    strip of a staged copy on the edge while the slide plays.

## 7. Troubleshooting

| Symptom | Cause | Fix |
|---|---|---|
| The photo jumps smaller when the Morph starts | forward Ken Burns on a carried picture | `deck._kb_to` |
| A navy/black band between the leaving and arriving photo | the move distance came from a bigger layer (rays) | pass `outgoing=` the main photo; reel.py uses the largest covering picture |
| The arriving photo is bright, then darkens | B's shade is not held and arrived late | keep `lens=True` (arrivals); give `incoming` |
| A's photos look unshaded while they leave | their copies sit above B's shade | copies go right above B's `incoming`; pass it |
| A thin strip of a picture at the edge during the slide | staged copy not fully off-canvas | shift by the lead edge + 1 EMU |
| The kicker fades out and in again | kickers not paired | name them `*_kicker` on both slides |
| A text copy is huge or tiny mid-recede | text not scaled with the box | copy_shape(..., font_scale=k) (recede does this) |
| A held shape blinks | it still has an entrance on B | `Deck.save()` drops entrances on shapes whose name is on the previous Morph slide; check names |
| "CONTENT DIFFERS: added …" in deckdiff | a staged copy is visible | check that the photo above it is opaque, unrotated, full-canvas and has no entrance |
| lint warns OVERLAP/TINY on a slide | it measured the invisible staged copies | expected; they never show |
| A photo shows past a card's gold edge | Morph does not clip | crop copies to the canvas, add curtains/bands (cards does both) |
| A card darkens as it fills the frame | its board's fill lies over B | fill under the content, edge over it |
| The second Morph of a card move waits for a click | the bridge has no `advTm` | `set_advance(bridge, 0.0)` and `deck.hold(bridge, 0.0)` |

## 8. A self-playing reel deck with one score that pauses for a video

When the deck plays by itself (`Deck(autoplay=True)`), one score can run under all of it, as in
the film. If a slide plays a video with its own sound, the music stops for it and goes on from
where it stopped. A build script does it in this order:
1. Build the deck (with the reel moves) and let `save()` time every slide.
2. Render it with PowerPoint (`CreateVideo`, 1080p). The video export is silent except for the
   video slide.
3. Find where the video's sound sits in the render (cross-correlation), the frame where the
   slide before it starts to leave, and the frame where the card after it starts to leave.
4. Compose a score as long as the render minus the scene, then open a gap in it at the
   scene: it fades out as the slide before starts to leave and fades back in, from the same
   bar, as the scene's card holds.
5. Embed it on the first slide with `add_audio(pptx, score, slide=1, slides=0, loop=False)`,
   so it plays across every slide. Keep the render as a preview MP4.

Because the score is measured on this deck's own render, it fits this deck exactly. Never
reuse the film's score for the deck, or the other way round: their transitions differ, so their
lengths differ.
