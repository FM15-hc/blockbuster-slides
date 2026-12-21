---
name: cinematic-powerpoint
description: Build cinematic, movie-like PowerPoint decks (.pptx) that play like a film's opening titles: dimmed full-bleed photos under a slow Ken Burns camera, huge tracked serif titles, flares, god rays, mist, letterbox bars, grain, Morph camera moves, word-by-word quotes, rolling credits, music and a self-playing MP4 movie mode. Also live talks where each click brings the next result and music pauses for a video, and reel-style transitions where every slide grows out of the one before, for new decks or added to a finished one, content unchanged. Use this whenever the user wants a presentation, PowerPoint or slides that should look impressive, epic, cinematic, dramatic or animated, "like a movie/trailer/documentary" or "like that reel", for school projects, talks, timelines, pitches or a video made from slides, and whenever they mention Morph, Ken Burns, click-by-click reveals, slides that transform into each other, or "make it look like that video". Prefer it over the generic pptx skill when visual impact matters.
license: MIT
---

# Cinematic PowerPoint

Decks that feel like a film. Two layers make that happen:

- **The look** comes from a tutorial (Luis Urrutia, "Cinematic presentations in PowerPoint"):
  a black slide, one dimmed photo, a tracked serif title, cloud PNGs and the Morph transition.
- **The motion** (v2) is a native PowerPoint animation engine (`scripts/motion.py`). It gives
  every recipe a choreographed shot: the camera drifts over the photo, the title settles, a
  flare crosses, rules draw, and quotes appear word by word. It plays by itself, renders in
  PowerPoint's video export, and stays editable in the Animation Pane.

## Why it works (keep these, whatever the topic)

1. **Black is the canvas.** Photos sit on black at ~25-35% opacity. Dimming keeps text
   readable, gives every photo one mood, and dissolves the edges into darkness.
2. **One atmospheric image per scene, full-bleed.** Wide, moody establishing shots. Never
   clip-art or collages.
3. **Typography carries the drama.** Display serif caps, letter-spaced ~10 pt, with a tiny
   kicker above. Text is warm off-white (#EFE4CC), never pure white.
4. **Depth through layers.** Photo, then text, then tinted cloud, mist and dust overlays
   bleeding off the edges. Layers moving at different speeds read as parallax.
5. **The camera never stops.** Every photo has a slow Ken Burns push or drift (12-25 s,
   linear). Between slides, Morph moves the camera: tilt down a tall image, pan along a
   timeline, dolly in to a detail. Content for the next beat waits off-canvas.
6. **One orchestrated reveal per slide.** The background is already moving, then the kicker
   fades, the title settles, a rule draws, and the text rises. Entrances run 1.2-3 s and ease
   out. Nothing bounces, spins, flies across the screen or flashes.
7. **Transition hierarchy.** Morph inside a scene, Zoom or fade-through-black between
   sections, and Push as the plain timeline fallback. Or the reel way: no fades at all, each
   slide grows out of the last (`reel.py`).
8. **Very little text.** Titles are 1-3 words a line. A paragraph runs 40-70 words in small
   tracked caps. Detail goes in the speaker notes.

`references/motion.md` translates film grammar into these tools (shot, dolly, title card,
letterbox, credits, score). It also lists the PowerPoint behaviours the engine works around.

## Workflow

1. **Shape the story.** Plan the beats: title reveal, chapters, then timelines, statements,
   splits, push-ins and big numbers, then the closing and credits. 10-20 slides is typical.
   Write the words yourself, tight and evocative. Decide with the user how it will be shown:
   by itself (movie mode), with one press per slide, or as a live talk with several presses per
   slide (`LiveDeck`, below).
2. **Get images.** In order of preference:
   - Photos the user supplies (ask once).
   - **Gemini:** write an `images.py` spec (STYLE plus IMAGES with prompt, aspect and a fallback
     scene). Run `scripts/gemini_images.py --spec images.py --out img/`.
     - Ask before generating. It costs about 4-5 US cents per image, and image models need
       billing enabled on the key's Google Cloud project; the free tier has 0 quota.
     - The key comes from `GEMINI_API_KEY` or `~/.config/gemini/.env`. Never print it or put it
       in a command.
     - Prompt for "cinematic wide establishing shot, matte painting, volumetric light, no text".
     - For photorealism, prompt "A photorealistic still from a high-budget historical film, wide
       16:9 frame. <scene>. Full-frame cinema camera, natural light, real textures, soft film
       grain…" and name concrete period details (place, year, materials, light).
   - **Gemini app instead of the API** (user's own Pro subscription, no billing), driven in
     their Chrome: + menu > image creation, pick the aspect ratio, one image per message.
     - Keep each prompt short. Long negative lists ("no watermark, no logos…") get refused.
     - Images carry a small visible Gemini sparkle in one corner; tell the user.
     - Chrome may stall or silently drop later downloads (a Save As prompt, or the automatic
       downloads block). If so, don't loop on the download button: wrap `fetch` in the page to
       keep the blob the page's own download button fetches (the full-size original, e.g.
       2720×1530 for 16:9), turn it into base64 with a FileReader, and on a real click write it
       with `navigator.clipboard.writeText`; PowerShell `Get-Clipboard -Raw` +
       `[Convert]::FromBase64String` then saves the original JPEG byte for byte. (Canvas → PNG →
       `Clipboard.GetImage()` also works but re-encodes.) Previews in the chat are only 1376 px.
       Check sizes and run a contact sheet of name → image.
     - Two or three tabs can generate at once, but Gemini fails more often then ("I encountered
       an error", "I'm having a hard time…"): resend, or reword.
   - **Music from the Gemini app** (Pro): + > Create music; options
     Duration, Vocals = instrumental, Genre = cinematic. Describe the mood, instruments and arc
     ("opens solemn with lyre over low strings, then builds with frame drums and horns…"). A
     track is ~3 min; hover its card for the download icon > Audio only (MP3). A second cue in
     the same chat ("same instrumentation and key feeling as <first title>") gives a finale.
   - Another image tool if connected, or public-domain art the user approves downloading.
   - **Fallback:** `backdrop.scene()` procedural matte paintings. At deck opacity they work as
     moody plates. Have the build script use the real image when it exists and the scene
     otherwise, so the user can drop photos in later and rebuild.

   Grade real photos with `backdrop.grade()` so the deck shares one colour grade. The title
   reveal tilts down its image, so use a 4:3 image or `scene(tall=True)`.
3. **Write a build script** in the user's folder (`build_deck.py`). It is a deliverable:
   re-running it rebuilds the deck.
4. **Check and look.**
   - `python scripts/lint.py deck.pptx` lists text off the slide or under the letterbox bars,
     tiny text, overlaps, music that would hold a timed slide (HOLD), and each slide's
     transition, effect count and advance time.
   - `python scripts/render.py deck.pptx --out preview --video` renders through PowerPoint
     itself. Read `preview/contact.jpg` (stills) and `preview/video_strip.jpg` (frames from the
     MP4: proof that Morph and the animations move).
   - `preview/timing.json` lists every effect PowerPoint loaded.
   - Fix overlaps, cramped titles and hard image edges, then rebuild. Do at least one pass.
   - For animation details, pull single frames with ffmpeg (motion.md section 5).
   - A live deck also goes through `scripts/rehearse.py` (below).
5. **Music and movie mode.**
   - A deck someone presents aloud gets music only where nobody speaks: an opening cue on the
     cover (cut it with ffmpeg so the orchestra enters as the title settles, then fades out by
     ~30 s; play it across 2 slides so an early click doesn't cut it) and a closing cue on the
     last slide. `soundtrack.add_audio(pptx, cue, slide=1, slides=2, loop=False, fade_in=0,
     fade_out=0)`; find entry points with a loudness curve (ffmpeg → numpy RMS per 0.5 s): a
     dip right before a loud passage is where a phrase starts.
   - Music under a whole talk, if the user asks for it: `score.py` cuts it to stay low under the
     voice and silent for a clip, `LiveDeck.score()` places it (references/live.md section 5).
   - Movie mode: build a second copy with `Deck(..., autoplay=True)`, render it silent with
     `render.py film.pptx --film silent.mp4`, measure it, compose one score exactly that long
     (theme, then a second cue crossfaded in during the theme's quiet coda so the film ends on
     its last chords), mux it into the MP4 with ffmpeg and embed it with `add_audio(...,
     slides=0, loop=False)`. `add_audio` gives music across slides a 1 ms play effect: one as
     long as the file, as PowerPoint's `AddEffect` writes it, makes an F5 show hold slide 1
     until the music ends and play the rest in silence (the video export is not affected).
     `lint.py` flags that as HOLD.
   - Use only music the user owns, generated for them, or licensed; never download it unasked.
6. **Deliver** the .pptx (and the film), with short notes: how it plays (see below), where to
   swap images, and the caveats.

## Building with the library

```python
import sys; sys.path.insert(0, r"<this skill's folder>/scripts")
from cinematic import Deck
deck = Deck(style="epic", assets_dir="build/assets",   # epic | noir | ember | frost
            letterbox=True, grain=0.07)                # cinema bars + film grain; motion=True is default
deck.prologue(["Rome, 753 BC.", "A village of shepherds on seven hills."])  # cold open: cards on black
deck.title_reveal("img/hero_tall.jpg", "ROMAN\nEMPIRE", kicker="THE",
                  body="It emerged from the Roman Republic ...")          # 2 slides: settle + flare, then Morph tilt
deck.chapter("img/forum.jpg", "I", "THE REPUBLIC", subtitle="509 - 27 BC")  # Zoom in, title settles, rule draws
deck.timeline([dict(date="753 BC", title="Rome is founded", text="...", image="img/a.jpg"),
               dict(date="509 BC", title="Rome becomes a republic", text="...", image="img/b.jpg")],
              mode="pan")                                                # line draws, camera pans per event
deck.statement("Veni, vidi, vici.", kicker="47 BC", attribution="Julius Caesar", image="img/c.jpg")  # word by word
deck.split("img/d.jpg", "The Golden Age", body="...", kicker="27 BC - AD 180")
deck.push_in("img/forum.jpg", focus=(0.62, 0.55), zoom=1.9, title="The Forum", text="...",
             detail_title="The Curia", detail_text="...")                # Morph dolly into a detail
deck.big_number("1,000,000", "people lived in Rome", image="img/e.jpg")  # number settles from 118%
deck.closing("FINIS", subtitle="Thank you", image="img/hero.jpg")         # rays, letter-by-letter title, flare
deck.credits([("Sources", ["Livy, Ab Urbe Condita", "Suetonius"]),
              ("Presented by", ["Name, class, year"])], title="ROMA")  # rolling end credits
deck.save("Rome.pptx")
```

**Deck options:**

| Option | Effect |
|---|---|
| `motion=True` | The choreography. `False` gives static slides, like v1. |
| `letterbox=False` | 2.39:1 bars on every slide; they slide in on slide 1. Keep text inside the bars (lint checks). |
| `grain=0.0` | Film-grain overlay opacity; 0.05-0.1 is subtle. |
| `autoplay=False` | Movie mode. Each slide advances by itself after its animation plus a reading pause (`pace` scales the pause), and camera moves are fitted to the slide's length. |
| `image_opacity=0.30`, `event_image_opacity=0.28` | Style overrides for photo brightness. With strong photorealistic images use about 0.45-0.5, together with `scrim`. |
| `scrim=0.0` | A soft black pool behind every text block (0.5-0.6), so bright photos stay readable. |
| `focus_pull=False` | Full-bleed shots (chapter, statement, big number, closing) open soft and pull into focus. It is skipped automatically before a Morph slide. |

**Per-shot direction.** Most recipes take:
- `camera=(scale, dx, dy)`: the shot's move. For example, `(1.12, -0.03, 0)` pushes in 12% while
  panning to follow ships, and `(1.18, 0, 0.07)` tilts up a statue. `+dy` moves the photo down,
  so the camera tilts up. Drift is clamped so no edge shows.
- `atmosphere="smoke" | "embers" | "dust" | "mist" | "haze"`, or a list: moving air between
  the photo and the words. Match it to the picture: smoke and embers for battles and torches,
  dust in shafts of light, haze over sea and plains, mist at dusk.

Timeline events take the same keys. `statement(align="left")` sets a quote beside a subject on
the right. Chapters look most like film with `transition="fade_black", duration=1.6`.

`examples/ancient_greece.py` is a complete, tested 16-slide build that uses every recipe in
movie mode; copy its structure. Each recipe returns its slides.

**Low-level helpers and custom shots.**
- Helpers: `add_picture` (opacity, soft_edge, cover crop, focus), `add_text` (tracking, caps,
  opacity), `add_dot`, `add_rule`, `set_transition(slide, "morph"|"zoom"|"push"|"fade"|"fade_black")`
  and `set_notes`.
- To animate a custom shot, use `m = deck.anim(slide)`, then `m.fade / rise / settle / wipe /
  fly_in / path / drift / fade_out(shape, at=seconds, dur=...)`. Use `deck._kb(slide, pic)` for
  a clamped Ken Burns.
- Effects are written at `save()`. Read `references/motion.md` before writing your own
  choreography, and `references/recipes.md` before designing a custom Morph sequence (off-canvas
  staging, `!!name` pairing, recipe geometry).

**Things the library handles so you don't have to:**
- **Morph and animation together.** Morph starts from static positions, not animation end
  states. `save()` drops the effects that would fight a Morph: a camera move on a shape the
  next Morph slide carries on, and an entrance on a shape the previous slide hands over. So
  the middle slides of a pan timeline have no effects, by design.
- **Clicks.** One click always goes to the next slide, even mid-reveal; it never fast-forwards
  a camera move to a visible snap.
- **Fonts and non-Latin text.** Felix Titling and Gill Sans have no Greek or Cyrillic.
  `add_text` swaps in a covering font (Garamond, Palatino, Segoe UI).
- **Capitals.** `caps=True` writes real capitals via `caps_text()`. Greek drops its accents
  (Αθήνα -> ΑΘΗΝΑ, Μάιος -> ΜΑΪΟΣ), so write Greek normally. For Greek decks pass
  `kicker="Κεφάλαιο Αʹ"` to `chapter()`.
- **Descenders.** Avoid descenders (μ, ρ, φ, g, y) in `big_number` values: they collide with
  the label below.
- **Overlays.** `overlays.py` generates clouds, mist, smoke, embers, dust, vignette, the text
  scrim, anamorphic flare, god rays and grain once per style, alpha-correct and tinted. Don't download clouds: web "PNGs"
  often have a checkerboard baked in.
- **Image weight.** Photos are downscaled to 2400 px and cached.

**Text that fits, in custom layouts** (the recipes already do this):
- **Line height is 1.2 x size x spacing in PowerPoint, whatever the font.** Measured in renders
  for Palatino Linotype and Segoe UI alike. A font's own ascent + descent (PIL `getmetrics`)
  says 1.02 for Palatino, so a 3-line block planned that way runs ~18% long and lands on the
  text below. `text_height()` uses 1.2; do the same in any layout code of your own.
- **Balance short display lines.** A greedy wrap can leave one word alone on the last line
  («ἔργου μᾶλλον καιρῷ ἢ λόγου / κόμπῳ»). Find the narrowest width that keeps the same number
  of lines and break there: `balance(text, font, size_pt, width_pt)` returns the text with `\n`
  at those breaks (` · ` stays with the word before it). `add_text` turns `\n` into paragraphs;
  in your own runs write `<a:br/>`, since a `\n` in python-pptx run text is not a break. The
  box keeps its full width, so PowerPoint cannot re-wrap it differently.
- **A tight cell or line is a coin toss.** If measured text is within ~3% of its box, PowerPoint
  may or may not wrap it: change the size or the box rather than trust the measurement.
- **Look at a 3-line case.** Errors grow with the line count, so 1-2 line slides can look right
  while the densest one overlaps. Read the densest slide at full size, not only the contact sheet.

## Reel transitions: every slide grows out of the one before

Learned from a Mix Slides reel, where nothing ever just fades. Slide A's photo leaves the frame
exactly as B's arrives, as if the camera were panning across one desk. A slide shrinks into
the distance over the next scene. A cover opens like a book. `scripts/reel.py` builds these
with Morph. **Read `references/reel.md` first**: it has the shot-by-shot study, the Morph
behaviour this relies on (verified in video exports), the QA routine and troubleshooting.

```python
from reel import connect      # after all slides exist, before deck.save(), in slide order
connect(deck, s0, s1, "pullback", incoming=s1_soft, focus=(0.74, 0.34))  # out of a black prologue
connect(deck, s1, s2, "fall", incoming=s2_soft)        # the slide tilts and drops into the dark
connect(deck, s2, s3, "cards", incoming=s3_soft)       # cards on a table, glide, dive in (2 bridges)
connect(deck, s3, s4, "strips", incoming=s4_soft, title=True)
connect(deck, s4, s5, "dive", incoming=s5_soft, focus=(0.66, 0.42))
connect(deck, s5, s6, "sweep_left", incoming=s6_soft, title=True)
connect(deck, s6, s7, "pan_left", incoming=s7_soft, hold=[(s6_rule, s7_rule)])  # simple moves too:
connect(deck, s11, s12, "recede", incoming=s12_soft)   # tilt_down|tilt_up|pan_*|recede|emerge|page
connect(deck, s12, s13, "page")                        # sources, letters, a book
```
- **Make it rich.** The simple moves (pan, tilt, recede, emerge, page) alone read as plain;
  a user called them "too simple". Lead with the compound moves, which layer two or three
  motions as the reel does: pullback, fall, cards, strips, dive, sweep, `title=True`.
- **Choose by meaning.** Pullback out of a prologue, fall when leaving a cover or a section,
  cards between sections, strips/dive/sweep inside a chapter, recede into a video, emerge
  out of one, page for documents. Never the same move twice in a row.
- **What moves.**
  - Everything visible on A travels: photos as the far layer, words 1.3× faster.
  - Kickers, identical shade and vignette layers, and any `hold=` pairs stay put, and a
    changed kicker word cross-fades.
  - B's picture (`incoming`) and its own shading arrive together.
- **A picture that a Morph carries away needs `deck._kb_to`**, not `_kb`. Morph starts paired
  shapes from their static geometry, so a forward Ken Burns would snap back.
- `incoming` is a picture visible when B starts: the focus-pull soft twin, or a photo with no
  fade-in. B's entrances still play after the Morph.
- **On a finished deck, change only the transitions** (references/reel.md section 4):
  1. back up;
  2. rebuild it unchanged and prove that with `deckdiff.py`;
  3. add `connect()` calls;
  4. run `python scripts/deckdiff.py backup.pptx deck.pptx`. It must end with "visible
     content identical on every slide".
- **Look at it.** Render a fast QA copy with camera moves capped at 3 s and read 8-frame strips
  of every transition (one move alone: render just its slides). Leave a self-playing film
  version alone unless asked: new transition lengths change its music sync.
- **Self-playing, with one score.** For "music all the way through, pausing for the video":
  `Deck(autoplay=True)`, render the deck, fit the score to that render, open a gap at the video
  so the music resumes where it stopped, and embed it with `add_audio(..., slides=0)`
  (references/reel.md section 8).

## Live talks: every press gives one finished result

For somebody who talks, presses, and wants the slide to answer at once: several results on a
slide, a clip in the middle, music under the voice. **Read `references/live.md` first**: patterns
with code (one word lit, a table row by row, a window that opens into the next slide, a match cut,
a camera move across slides, a talking clip), the music, the rehearsal, the cue sheet, and what
PowerPoint does with each press (measured).

```python
from cinematic import IN, add_text
from stage import LiveDeck, light_words
deck = LiveDeck(style="epic", assets_dir="build/assets")     # every recipe and option above works
[s] = deck.chapter("img/forum.jpg", "I", "THE REPUBLIC")     # its reveal plays by itself
law = add_text(s, "No one stands above the law", 1.1 * IN, 6.2 * IN, 11 * IN,
               font="Garamond", size=34, align="left")
st = deck.stage(s)
st.click("the law").fade(law)                                # press 1
st.click("one word").fade(light_words(s, law, ["above"]))    # press 2
deck.save("talk.pptx")
```
- **Nobody waits for the slide.** Entrances 0.3-0.6 s, a whole step and a transition at most ~1.2 s.
- **Rehearse every live deck.** `python scripts/rehearse.py talk.pptx --out rehearsal` presses
  through a real, silent slide show. It reports presses that do nothing, stalls and music over a
  talking clip, and writes the pictures to look at: every state, every change of slide, and the
  states as a projector shows them with the lights on.
- **Give the presenter a printed cue sheet**; `deck.cues()` lists every press.

## Writing for this style

- **Titles:** 1-3 words a line, made ALL CAPS by the recipe. Put "THE" or "A" in the kicker.
- **Title reveal body:** one paragraph of 40-70 words.
- **Timeline:** a date, a 2-5 word title and one sentence (max ~20 words) per event, 3-7
  events. For more, split into eras or use `mode="push"`.
- **Statements:** one sentence. It plays word by word, so shorter hits harder.
- **Push-in:** the wide caption names the place; the detail caption names the one thing in it.
- **Credits:** sources, image credits and the presenter's name. Real sources only.
- **Speaker notes** (`notes=`) hold the detail.

## Delivering: tell the user

- **How it plays.**
  - Presenting: each slide plays its reveal by itself; one click goes to the next slide. A click
    while a transition is still running only finishes it: click again.
  - Live deck: each press brings one result; the cue sheet says which. A slide's number and Enter
    jumps to it.
  - Movie mode: press F5 and watch; the film MP4 plays anywhere.
- **Morph** needs PowerPoint 2019, 2021 or Microsoft 365 (Windows/Mac), or PowerPoint for the
  web. Older versions, Keynote and Google Slides show a fade, and some effects may be
  simplified.
- **Reel transitions, presented live.** A photo's slow push is still running when the
  presenter clicks early. Morph then starts it from where the push ends, so it nudges
  forward a few percent at the click. The video export waits for the push and shows no
  nudge. If the speaker always clicks early, give `_kb_to` a shorter `dur`.
- **Fonts.** Felix Titling, Garamond and Gill Sans MT ship with Office. Present from a PC with
  Office, or pass `title_font=` / `body_font=`.
- **Swapping a picture.** Better: put the new file in `img/` under the same name and re-run
  the build script. By hand: Change Picture keeps size, position and animations, but
  re-apply transparency (70-75%) and use the same picture on both slides of a Morph pair.
- **Editing animations.** They are standard effects ("With Previous" plus delays), so the
  Animation Pane shows and edits them.
- **Saving in PowerPoint** keeps the animations and what a click does (measured). Only where
  PowerPoint builds a slide's timeline anew does the first click during a long camera move finish
  the move, so that a second one is needed.

## Files

- `scripts/cinematic.py`: Deck, recipes (prologue, title_reveal, chapter, timeline, statement,
  split, big_number, push_in, closing, credits), atmosphere() and OOXML helpers (python-pptx, Pillow, lxml).
- `scripts/motion.py`: the animation engine; native `p:timing` XML for fade, rise, settle,
  wipe, fly_in, motion paths, Ken Burns, word and letter iteration and auto-advance.
- `scripts/overlays.py`: clouds, mist, vignette, dust, flare, rays and grain generator.
- `scripts/backdrop.py`: `grade()` for real photos; `scene()` procedural matte paintings.
- `scripts/gemini_images.py`: image generation from an `images.py` spec (Gemini REST, stdlib only).
- `scripts/render.py`: stills, contact sheet, MP4 with transitions and animations, timing.json
  and `--film` export (PowerPoint COM on Windows; LibreOffice stills elsewhere).
- `scripts/lint.py`: layout and timing checks (skips invisible staged copies).
- `scripts/reel.py`: reel transitions, `connect(deck, a, b, move)`. Slides grow out of each other.
- `scripts/deckdiff.py`: proves two decks show the same content slide by slide; use it after
  any "change only X" edit.
- `scripts/stage.py`: `LiveDeck` and `Stage`: steps that wait for a press, clips, sound, table rows,
  windows, match cuts, passages across slides.
- `scripts/score.py`: cuts music for a talk: low under a voice, silent for a clip.
- `scripts/rehearse.py`, `scripts/show.ps1`: press through a deck in a real slide show and report
  what the room sees and hears (Windows, PowerPoint, ffmpeg 8 or newer).
- `scripts/soundtrack.py`: adds a music bed across all slides, or a cue on any slide for N
  slides (once or looped, trimmed, faded), without breaking the animations; `add_audio()` for
  build scripts. The icon is parked off the slide, hidden in the show.
- `references/motion.md`: film grammar, the Motion API, verified PowerPoint behaviour,
  effect XML, debugging.
- `references/recipes.md`: Morph mechanics, recipe geometry, custom sequences, the source
  video's manual steps, troubleshooting.
- `references/reel.md`: the reel study, verified Morph behaviour, applying it to a finished
  deck, proof, QA and troubleshooting.
- `references/live.md`: live talks: steps, patterns, music, rehearsal, cue sheet, measured
  PowerPoint behaviour.
- `examples/ancient_greece.py`: full reference build (movie mode, every recipe).
- `examples/live_talk.py`: an 8-slide live talk with a clip and music.

## Credits and inspiration

v2 studied these open-source projects and took ideas from them, not code.
- [Presentation-Skill](https://github.com/Designer-Mohamed-Abbas/Presentation-Skill):
  native `p:timing` writing and a validation and QA checklist.
- [frontend-slides](https://github.com/zarazhangrui/frontend-slides): the "cinematic" motion
  vocabulary of slow fades, a 0.9 to 1 scale, parallax and one orchestrated reveal, and its
  warning against generic "AI slop".
- [ppt-master](https://github.com/hugohe3/ppt-master): transitions, animation and narration as
  part of the deck.
- [PPTAgent](https://github.com/icip-cas/PPTAgent): render the deck and review it visually.
- [MiniMax skills](https://github.com/MiniMax-AI/skills): skill structure.
- Ken Burns practice: camera speed and scale ranges.
