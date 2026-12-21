# Motion: making a deck move like a film

Read this before writing a custom sequence with `Motion`, changing a recipe's choreography,
or debugging animation. Everything below marked **verified** was tested by exporting decks
through PowerPoint's own video renderer (`render.py --video`) and reading the effects back
through COM (`preview/timing.json`).

## 1. Film grammar, translated to PowerPoint

| Film idea | In the deck | Tool |
|---|---|---|
| Establishing shot | full-bleed dim photo, one per scene | `add_picture(opacity≈0.3)` |
| The camera never stops | slow push/drift on every photo (Ken Burns) | `Motion.ken_burns` (recipes do it) |
| Camera move between shots | Morph between near-identical slides | `set_transition("morph")` + `!!` names |
| Dolly in to a detail | same photo, scaled up around a point, Morph | `Deck.push_in` |
| Cut / dissolve | fade, fade through black between sections | `"fade"`, `"fade_black"` |
| Title card | small kicker, huge tracked title that *settles* (shrinks 7-10% into place) | `Motion.settle` |
| Lens flare / light | anamorphic streak sweeping behind the title; god rays from a corner | `Deck._flare`, `Deck._rays` |
| Aspect ratio | 2.39:1 letterbox bars that slide in on the first shot | `Deck(letterbox=True)` |
| Film stock | faint grain over everything | `Deck(grain=0.07)` |
| Voice-over pacing | quotes appear word by word; end title letter by letter | `fade(iterate="word"/"letter")` |
| End credits | text block rolling up from below the frame | `Deck.credits` |
| Score | music that starts on slide 1 and runs across all slides | `soundtrack.py` |
| Runtime | slides advance by themselves after their animation + a reading pause | `Deck(autoplay=True)`, `render.py --film` |

Rules of taste (from frontend-slides' "dramatic/cinematic" row and film practice):
- One orchestrated reveal per slide beats many small effects. Order: background is already
  moving -> kicker (fade) -> title (settle) -> rule (wipe) -> supporting text (rise/fade).
- Durations: entrances 1.2-3 s, never the 0.5 s PowerPoint default; camera moves 12-25 s.
- Ease out (decel) on everything that arrives; linear on camera moves and credits.
- Nothing bounces, spins, flies across the screen or flashes. No sound effects.
- Stagger 0.2-0.6 s between elements; text that matters finishes by ~4 s.

## 2. The Motion API

```python
from motion import Motion
m = deck.anim(slide)                       # the slide's effect list; written at deck.save()
m.ken_burns(pic, dur=18, scale=1.07, drift=(0.01, 0))   # use deck._kb(): it clamps drift
m.ken_burns_to(pic, dur=18, scale=1.07, drift=(0.01, 0))  # same move, picture rests at its end (deck._kb_to; before a Morph)
m.fade(shape, at=0.3, dur=1.2)                          # also iterate="word"|"letter", gap=0.15
m.rise(shape, at=0.6, dur=1.4, dist=0.025)              # fade + float up 2.5% of slide height
m.settle(shape, at=0.6, dur=2.6, scale=1.08)            # fade + shrink from 108% to 100%
m.fly_in(shape, at=0, dur=2.2, side="top")              # from off-slide (letterbox bars)
m.wipe(shape, at=1.6, dur=1.0, direction="center")      # left|right|up|down|center (rules, lines)
m.path(shape, dx=2.75, dy=0, at=1.5, dur=4.6, ease=False)  # move by slide fractions
m.drift(shape, dx=-0.05, dur=24)                        # slow linear move (clouds, mist)
m.fade_out(shape, at=5, dur=1)
```
All effects start on one clock: seconds after the slide's transition ends. They are written
as "With Previous" with delays, so they stay editable in PowerPoint's Animation Pane.

## 3. PowerPoint behaviour that shapes the design (verified)

1. **Morph ignores animation end states.** Morph moves each shape from its *static* position
   on the slide. A Ken Burns or drift on a shape the next Morph slide carries on would snap
   back at the cut; an entrance on a shape the previous Morph slide hands over would hide it
   and pop it in again. `Deck.save()` drops exactly these effects (see the per-slide counts in
   `timing.json`: middle slides of a pan timeline have 0 effects, by design).
   Corollary: something that must be invisible after its animation on a Morph-source slide
   (the flare) is parked off-canvas and swept *through* the slide to off-canvas.
   A photo that must keep its push-in *and* be carried by Morph uses `m.ken_burns_to` /
   `deck._kb_to`. The picture rests at the end of the move and animates in from the start, so
   the Morph begins where the camera stopped. More verified Morph behaviour (unmatched shapes,
   dip to background, text cross-fade, 3D, page curl) is in `references/reel.md` section 3.
2. **Clicks fast-forward running animations by default.** PowerPoint writes
   `nextAc="seek"`: one click during an 18 s camera move jumps it to its end (a visible snap)
   and a second click is needed to advance. `motion.py` writes `nextAc="none"`: one click goes
   straight to the next slide. Verified with a COM slideshow: seek -> still on slide 1 after
   one click; none -> on slide 2. A click while a *transition* runs only finishes it, either way.
3. **Auto-advance waits for running animations.** A slide with `advTm=8000` and a 22 s Ken
   Burns lasts 22 s. In autoplay, `Deck.save()` shortens camera moves to end with the slide (and
   scales their amplitude down so short shots move gently).
4. **Text animations need a build entry.** Effects on text shapes get `<p:bldP animBg="1">`
   (animate as one object); iterate by word/letter still works on top of it.
5. **A plain open + save in PowerPoint keeps every effect** (types, durations, delays).
6. **The legacy COM objects destroy custom timing.** `Shape.AnimationSettings` and
   `Effect.EffectInformation.PlaySettings` make PowerPoint rebuild the slide's timeline from
   legacy settings: Ken Burns disappears, every effect becomes a 0.5 s "Appear". Use only
   `TimeLine.MainSequence.AddEffect/MoveTo` and patch media XML afterwards (what
   `soundtrack.py` does). A timeline that PowerPoint builds anew gets `nextAc="seek"`, so patch it
   back; one that exists keeps its value through a save, a moved shape or an added effect.
7. **Video export renders everything**: transitions, Morph, entrances, iterate-by-word,
   motion paths, scale, embedded audio. `CreateVideo(useTimings=true)` honours `advTm`; slides
   without one last the default seconds (render.py `--seconds`).
8. **Several presses on a slide, clips and sound in a live show** behave by rules of their own,
   measured in `references/live.md` section 8.

## 4. Effect XML (what motion.py writes)

```xml
<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>
 <p:seq concurrent="1" nextAc="none"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>
  <p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>
     <p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst>   <!-- auto-start -->
   <p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
     <p:par><p:cTn id="5" presetID="53" presetClass="entr" presetSubtype="16" decel="100000"
                   fill="hold" grpId="0" nodeType="withEffect">
       <p:stCondLst><p:cond delay="900"/></p:stCondLst>
       <p:childTnLst>  <!-- settle = set visible + fade + ppt_w/ppt_h from #ppt_w*1.08 -->
```
Presets used: fade 10, rise 42, settle 53/16, fly 2, wipe 22, split(center) 16/42,
grow/shrink (Ken Burns) 6 emph, custom path 0 path, fade exit 10 exit. PowerPoint reports them
via COM as EffectType 10, 39, 48, 2, 22, 16, 59, 0.

## 5. Debugging motion

- `python render.py deck.pptx --out pv --video` prints `PowerPoint parsed: 1:6fx/7s, ...` and
  writes `pv/timing.json` with every effect PowerPoint loaded (type, shape, delay, duration).
  Fewer effects than you wrote = dropped by the Morph guard (check) or malformed XML.
- `python lint.py deck.pptx`: effect counts, advance times, text in letterbox bars, overlaps.
- Look at frames: `ffmpeg -ss 3.2 -i pv/deck.mp4 -frames:v 1 f.png` at the moments that matter
  (title settle ~2-4 s into slide 1, flare ~4-6 s).
- PowerPoint refuses the file ("corrupted")? A timing id is duplicated, a spid points at no
  shape, or an attribute is malformed. Rebuild with `motion=False` to confirm, then bisect.
