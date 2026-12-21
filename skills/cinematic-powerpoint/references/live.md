# Live talks: every press gives one finished result

For a deck that somebody presents: they talk, they press, and the slide answers at once. Read this
before you build or change one.

| Tool | What it is for |
|---|---|
| `scripts/stage.py` | `LiveDeck` and `Stage`: steps that wait for a press, clips, sound, the helpers of section 4 |
| `scripts/score.py` | cuts music so that it stays under a voice and steps aside for a clip |
| `scripts/rehearse.py` | presses through the deck in a real slide show, silently, and reports what the room sees and hears |
| `scripts/show.ps1` | the slide show driver below it, for a single question about PowerPoint |
| `examples/live_talk.py` | 8 slides that use each tool once. Run it, then copy from it |

"Measured" means measured in real slide shows, in PowerPoint 16.0 for Windows, December 2026. PowerPoint
for Mac, for the web and other programs were not tried.

## 1. Which kind of deck

| The user wants | Build |
|---|---|
| a film, or a deck that plays by itself | `Deck(autoplay=True)` (SKILL.md) |
| to talk over slides that each play one reveal | `Deck()`: one press per slide (SKILL.md) |
| to stop, talk and go on with a press: several results on a slide, a clip in the middle, music under the voice | `LiveDeck()`: this guide |

## 2. What the presenter needs

1. **One press, one finished result.** The words, the picture and the light that belong together come
   with the same press, and then stand still.
2. **No waiting.** Entrances take 0.3-0.6 s, a whole step at most about 1.2 s, transitions at most 1.2 s. The
   1.2-3 s entrances of a film feel broken when somebody is waiting for them. Longer motion belongs
   where the presenter is silent on purpose: the opening, a clip, a passage.
3. **No dead presses.** The last row sees every press change something.
4. **Nothing is lost by mistake.** An early press, a second press, Previous, a jump to another slide for a
   question: each leaves a correct picture.
5. **The talk decides the steps.** Read their notes and mark where the eye should go next. Those places are
   the presses. A slide with one thought needs none.

## 3. Steps

```python
import sys; sys.path.insert(0, r"<this skill's folder>/scripts")
from cinematic import H, IN, W, add_picture, add_text
from stage import (LiveDeck, add_video, dimmed, disc, leave, light_words, passage, preload, shade, split_clip, still,
                   table_rows, window, zoomed)


def say(slide, words, x, y, w, size=34):
    return add_text(slide, words, x * IN, y * IN, w * IN, font="Garamond", size=size, align="left")


deck = LiveDeck(style="epic", assets_dir="build/assets")        # every recipe and option of Deck works
[s] = deck.chapter("img/forum.jpg", "I", "THE REPUBLIC")        # a recipe returns a list; its reveal plays by itself
law = say(s, "No one stands above the law", 1.1, 6.2, 11)
st = deck.stage(s)
st.click("the law").fade(law)                                   # press 1
st.click("the word above").fade(light_words(s, law, ["above"], underline=True))     # press 2
```

- What comes before the first `click()` plays by itself when the slide arrives (step 0). Everything after a
  `click()` belongs to that press. Inside a step all effects start together; `at=` delays one, in seconds.
- The label is for people: `deck.cues()` lists every press of the talk with what it brings.
- `light_words` lays a second copy over the text, with only those words visible. PowerPoint cannot recolour part
  of a text box. `underline=True` keeps the meaning for those who do not see the colour.
- On a slide made without Deck: `st = Stage(slide)`, then `st.write()` at the end.
- `LiveDeck(motion=False)` keeps the presses and drops the recipes' own choreography.

| Effects | Where they leave the shape | Use |
|---|---|---|
| `appear`, `fade`, `wipe`; `rise`, `settle`, `fly_in` of motion.py | on the slide | words, rows, pictures. `wipe(direction=)`: left, right, up, down, doors, shut, lids |
| `vanish`, `fade_out`, `wipe_out` | gone | something that makes room |
| `dolly_from`, `settle_from`, `move_from` | at rest, where it lies on the slide | camera moves, and always before a Morph or a cut |
| `dolly`, `grow`, `move` | away from where it lies | camera moves that nothing continues |
| `video`, `audio`, `jump`, `stop` | | clips and sound |

The build stops when a press would do nothing, when a word to light is not in the text, or when a shape's entrance
is not its first effect (PowerPoint would show the shape from the start). It warns about a move that the next
Morph would undo.

## 4. Patterns

**A line makes room for the next one.** Both lie in the same place; `lint.py` knows that they never meet.

```python
s = deck.new_slide("Say the number, wait, then the second one.", transition="fade", duration=0.8)
add_picture(s, "img/city.jpg", 0, 0, W, H)
old, new = say(s, "A million people, once", 1.1, 6.1, 11), say(s, "Half of them by the time of the wall", 1.1, 6.1, 11)
st = deck.stage(s)
st.click("a million").wipe(old)
st.click("half of them").wipe_out(old, dur=0.3, direction="right").wipe(new, at=0.3)
```

**Rows of a table.** PowerPoint animates a table only as a whole. `table_rows` makes a real, editable table and lays a
crop of the picture behind it over every row except the header; each press takes one cover away. Two or three rows can
also be plain text boxes with a rule under each (example, slide 6).

```python
s = deck.new_slide("One row, one sentence.", transition="fade", duration=0.8)
photo = dimmed("img/city.jpg", 0.5)                             # opaque: a see-through cover would hide nothing
add_picture(s, photo, 0, 0, W, H)
st = deck.stage(s)
covers = table_rows(st, photo, [("Who", "How many"), ("citizens", "30,000"), ("metics", "25,000")],
                    1.1 * IN, 1.4 * IN, widths=[3 * IN, 2.4 * IN], heights=0.8 * IN)
for i, cover in enumerate(covers, 1):
    st.click(f"row {i}").wipe_out(cover)
```

**Into the next picture.** An opening in slide A shows, at its real size, the part of the next picture that lies
behind it. Morph opens it. What surrounds the opening goes along, closer to the camera; whatever has no partner on
the next slide fades to the background colour on the way. With `circle=True` and a frame larger than the slide
on B it is an iris. Photos of any shape fit: `window`, `disc` and `table_rows` crop them as `add_picture` does, so
give both the same `focus=`.

```python
a = deck.new_slide("Ask, and wait.", transition="fade", duration=0.8)
add_picture(a, "img/wall.jpg", 0, 0, W, H, name="!!Wall")
window(a, "img/city.jpg", 8.3 * IN, 1.5 * IN, 2.9 * IN, 5 * IN, name="!!Gate")
deck.stage(a).click("the question").fade(say(a, "Who was inside?", 1.1, 3.2, 6.5, 44))
b = deck.new_slide(transition="morph", duration=1.2)
add_picture(b, "img/wall.jpg", *zoomed(b, 2.4, 9.75 * IN, 4 * IN), name="!!Wall")
window(b, "img/city.jpg", 0, 0, W, H, name="!!Gate")
```

**A match cut.** One round object turns into another, across two eras or two ideas: a shield, then a coin. Each
disc lies exactly on its own picture, so nobody sees it until it moves.

```python
a = deck.new_slide(transition="fade", duration=0.8)
full = add_picture(a, "img/shield.jpg", 0, 0, W, H)
disc(a, "img/shield.jpg", 3.9 * IN, 3.9 * IN, 1.5 * IN, cut_from=full)    # centre and radius of the object in the picture
b = deck.new_slide(transition="morph", duration=1.1)
full = add_picture(b, "img/coin.jpg", 0, 0, W, H)
d = disc(b, "img/coin.jpg", 9 * IN, 3.3 * IN, 2.1 * IN)
deck.stage(b).fade(full, dur=0.5).vanish(d, at=0.5)             # it lands first, then its surroundings light up
```

**A camera move across slides.** For a change of place that is itself the point. The move is a clip (a 3D render, a
film, a zoom) that plays by itself, so the next press already belongs to the next thought.

```python
a = deck.new_slide("The last words before the gate.", transition="fade", duration=0.8)
add_picture(a, still("img/walk.mp4"), 0, 0, W, H)               # slide A rests on the clip's first frame
title = say(a, "Through the gate", 1.1, 6.2, 9)
deck.stage(a).click("the title").fade(title)

st = deck.stage(deck.new_slide("Nothing to press here."))
last = passage(st, "img/walk.mp4")                              # fills the slide, then the show moves on by itself
leave(st, [title])                                              # A's words fade out instead of vanishing at the cut

b = deck.new_slide("Thirty thousand, then the question.", transition="none")
add_picture(b, last, 0, 0, W, H)                                # slide B begins on its last frame
st = deck.stage(b).fade(shade(b), dur=0.8)                      # whatever the clip did not have fades in
st.click("the number").fade(say(b, "Thirty thousand citizens", 1.1, 2, 6))
preload(a, b)                                                   # B's pictures are decoded while A is being explained
```
`still()` gives a frame in the colours PowerPoint shows, so clip and picture swap unseen. For one move over several
slides, cut it with `split_clip(clip, [40, 90], "build/clips")` and give every piece its own `passage()`.

**A clip that talks.** The press starts it. A picture of its last frame takes over at the end, under the words.
These are timed, so they come even if the clip fails on a strange computer. `skip=True`: a nervous second press
shows the ending and stays on the slide.

```python
clip = s = deck.new_slide("Press once. Say nothing until it ends.", transition="fade", duration=0.8)
v = add_video(s, "img/speech.mp4", 0, 0, W, H)
end = add_picture(s, still("img/speech.mp4", -1), 0, 0, W, H)
words = say(s, "What he said, for those who missed a word", 1.1, 6.2, 11)
st = deck.stage(s, skip=True)
st.click("the clip").video(v).appear(end, at=v.seconds - 0.05).fade(words, at=v.seconds, dur=0.6)
```

**The camera ends at rest.** Put the picture where the camera stops and come from farther away or closer. Then a
Morph, a cut, Previous and a jump by number all find the right picture.

```python
s = deck.new_slide("Leave it on for the questions.", transition="fade_black", duration=1.2)
far = add_picture(s, "img/forum.jpg", 0, 0, W, H, opacity=0.6)
st = deck.stage(s).dolly_from([far], 1.12, about=(0.6, 0.5), dur=8)       # several layers stay aligned
st.fade(say(s, "What would you have voted for?", 1.1, 1.4, 11), at=0.8, dur=0.8)
```

**Reel transitions** (`reel.py`) work between slides with presses. Order: all slides and presses, then
`connect()`, then `score()`. Lines that wait for a press stay hidden during the move, and lines that have left stay
away. The photos must be opaque (`dimmed`). Pass `duration=` about 1.4 s, and keep the long
ones (cards, pullback) for a change of chapter.

```python
from reel import connect

photos = []
for picture, line in ((dimmed("img/city.jpg", 0.5), "They voted by hand"), (dimmed("img/wall.jpg"), "Then they built")):
    s = deck.new_slide(transition="fade", duration=0.8)
    photos.append((s, add_picture(s, picture, 0, 0, W, H)))
    deck.stage(s).click(line).fade(say(s, line, 1.1, 3, 9))
(a, _), (b, photo) = photos
connect(deck, a, b, "dive", incoming=photo, focus=(0.6, 0.5), duration=1.4)
```

## 5. Music under a talk

```
python score.py dips  theme.mp3                                                  # where its phrases end
python score.py talk  theme.mp3 --out img/music_talk.m4a --minutes 12             # from slide 1 to the clip
python score.py voice theme.mp3 --out img/music_voice.m4a --clip img/speech.mp4 --stop 150 --back 147
```
`--stop` is the second where the theme pauses for the clip, `--back` the one where it picks up again: choose dips. The
tool prints what it has cut.

```python
deck.score("img/music_talk.m4a", "img/music_voice.m4a", video=clip)      # last of all: it counts the slides
deck.save("talk.pptx")
for slide, brings, seconds in deck.cues():
    print(slide, brings, round(seconds, 1))
```

Without a clip: `deck.score("img/music_talk.m4a")`. Only music the user owns, had made for them or has a licence for.

What the room hears (measured):
- The first 10 s stand at -22.5 LUFS, for the cover; then the music stays at -28, about 10 dB under recorded speech.
  The presenter changes it with the speaker icon to the right of the slide: Playback > Volume (50% = as cut).
- The press that starts the clip silences the music within 0.2 s. It comes back by itself as the clip ends.
- About one second of silence when the clip's slide comes in. There one file ends and the other begins, because
  PowerPoint cannot stop, from a later slide, a sound that started on an earlier one.
- After going back from the clip to an earlier slide there is no music, until slide 1 is shown again.

Tell the user about the last two. They are PowerPoint's limits, not faults.

## 6. Rehearse

Nothing in the file shows how a press feels. Rehearse every live deck, and again after every change (needs
Windows, PowerPoint and ffmpeg 8 or newer):

```
python lint.py talk.pptx                                       # text off the slide, tiny text, overlaps, HOLD
python rehearse.py talk.pptx --out rehearsal                   # every press in order
python rehearse.py talk.pptx --out rehearsal_early --early     # a press 0.3 s into every step
python rehearse.py talk.pptx --out rehearsal_jumps --jumps     # back through the slides, as for a question
python rehearse.py talk.pptx --out rehearsal_saved --resave    # after somebody saves it in PowerPoint
python rehearse.py talk.pptx --out part --slides 4-9           # only the slides you are working on
```

The show plays silently in a window behind the user's own, so they can go on working. It exits with 1 and marks
with `!` what the numbers show: a press that changes nothing, a different picture after a jump, a hand-over that
stalls or jumps, music over a talking clip, a show that lost its way. A deck that moves on by itself plays the
same way, pressed only on its last slide; a slide that stays past its time is named, with what holds it. Then look,
because the numbers miss most design faults:
- `states.jpg`: the finished picture of every press. Is it complete? Did something come too early?
- `lit_room.jpg`: the same on a projector with the lights on. Can every word be read?
- `changes_*.jpg`: the way from each slide to the next. Black in between, words that flash, an object that jumps?

The stills of `render.py` show every shape of a slide at once, lines that replace each other included. Use
`states.jpg` for a live deck.

`show.ps1` answers one question at a time, here a second press one second into the clip of slide 7. It plays the
deck as it is, sound included, and refuses `-FullScreen` while somebody uses the computer:
```
powershell -NoProfile -ExecutionPolicy Bypass -File show.ps1 -Deck C:\x\talk.pptx -Presses "7/0+1:next;7/1+1:next;7/1+3:end" -First 7 -Last 8 -Video C:\x\out.mkv
```

## 7. What the user gets

- **The .pptx.**
- **A cue sheet**, one printed page. One row per press: time and slide, *the last words I say*, what appears, how long
  to wait. Take the rows from `deck.cues()` and the phrases from their own notes, and let the script check that each
  phrase is in the notes, in this order, and that the rows are as many as the presses. Print on it: how many presses,
  which slides run by themselves, how to go back, what a second press does during the clip, what to do if the
  clip or the speakers fail.
- **A preview film**, if they want to watch it on a phone: `rehearse.py talk.pptx --timed copy.pptx` turns presses into
  reading pauses, `render.py copy.pptx --film preview.mp4` exports it.
- **Proof, if the deck existed before:** `deckdiff.py old.pptx new.pptx` compares words, pictures, notes and presses.

Tell them:
- A remote's forward key, Space, the right arrow or a mouse click is a press, also on top of a clip.
- A press while a transition is still running only finishes it. Press again.
- For a question: type the slide's number and Enter. Previous works too, with one more press on slides that build
  themselves.
- What was not tested: their projector, their speakers, their remote, their own pace. Try the clip's sound in the room.

## 8. What PowerPoint does (measured)

| Subject | Behaviour |
|---|---|
| A press during a running step | `nextAc="none"` (the default here): the next step begins at once, the running one goes on beside it. The later step wins: a cover or a line it removes does not come back, even if its entrance was still to come. `"seek"` (`skip=True`): finishes this step first |
| A press during a transition | only finishes the transition; the next press counts |
| A slide's timeline | begins when its transition has ended, its music too |
| Saving in PowerPoint | keeps nextAc, jumps, ranges and loops. Drops `vol` when it is 50% (the default). Gives every video's play effect the clip's real length |
| Auto-advance | waits for running effects, camera moves and play effects included. `passage()` ends them 0.2 s earlier and leaves the clip one spare frame: the hand-over then takes 50-100 ms |
| A sound across slides | stops by itself within 0.1 s when the show leaves its range. No later slide can stop it sooner. It starts again only when its first slide is entered again |
| A sound's play effect | `AddEffect` (PowerPoint's Play effect) makes it as long as the file, and auto-advance waits for it: a 40 s sound across slides kept a 3 s slide for 40 s, then the deck went on in silence (looped: one pass, then on with the music). With 1 ms the slides move on in time and the sound plays on across them; a save keeps the 1 ms, and PowerPoint's legacy "play on entry" sound (`PlaySettings`) has it too. The video export waits for neither. `stage.py` and `soundtrack.py` give music across slides 1 ms and leave a sound of one slide its length, so that slide waits for it; `lint.py` flags the long kind as HOLD |
| A sound of the same slide | can be stopped, or sent to another second of its own file (`jump`), within 0.1 s |
| Volume | linear: 50% is -6 dB, 30% is -10.5 dB, 10% is -20 dB |
| Morph | starts and ends where shapes rest on the slide, not where an effect left them. Dissolves two pictures of the same `!!` name. Shows no shape whose entrance is still to come. The crop of a picture slides across it on the way, so cut a match-cut object out of the file (`disc`) |
| Mouse | a click on a playing clip is a normal press. A show in a window ignores the mouse |
| Previous | first rewinds what the slide did by itself, so it takes one more press there. The slide before then comes with its last step on it (a script reads step 0 all the same) |
| A show run by a script | `GetClickIndex` can answer -1 for a step that begins with a clip or a sound, and always does on a slide that comes at a cut: `show.ps1` then counts its own presses and writes `~` behind the number. `GotoSlide` counts from the first slide of a partial show: `goto=` in `show.ps1` takes the number in the deck |

## 9. When something looks wrong

| You see | Cause | Remedy |
|---|---|---|
| A word is there before its press | its entrance is not its first effect, or it is in step 0 | build errors name it; move it behind the `click()` |
| The room goes dark in the middle of a Morph | the surroundings have no partner on the next slide | same `!!` name on both, `zoomed()` |
| The picture jumps as a Morph begins | a camera move that ended away from rest | `dolly_from`, `settle_from` |
| A line flies in from a strange place | two shapes of the same name on neighbouring slides | names of their own; only shapes that should travel share a `!!` name |
| The first frame after a passage stalls | its pictures are decoded at the cut | `preload()` |
| The brightness steps between clip and picture | another colour matrix | take the picture with `still()` |
| A press seems lost | it fell into a transition | shorter transition; tell the presenter |
| The music does not stop for the clip | it started on an earlier slide | `score.py voice` and `deck.score(..., video=)` |
| Dead seconds after a passage | its play effect is as long as the clip, with many spare frames | one spare frame, as `passage()` does |
