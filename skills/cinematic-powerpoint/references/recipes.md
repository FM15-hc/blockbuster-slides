# Recipes, Morph mechanics and the source tutorial

Contents
1. How Morph actually works (read before custom sequences)
2. Recipe geometry
3. Designing a custom cinematic sequence
4. The source video, step by step (for doing it by hand in PowerPoint)
5. OOXML reference
6. Troubleshooting

For animation (Ken Burns, settle, flare, autoplay, how effects interact with Morph and
clicks), see `motion.md`.

---

## 1. How Morph works

Morph is set on the **second** slide of a pair. When that slide is entered, PowerPoint
finds objects that exist on both slides and tweens their position, size, rotation,
crop, colour and transparency. Unmatched objects fade out or in.

- **Pairing.** PowerPoint matches by type and content, but a name beginning with `!!` forces
  a pairing: a shape named `!!title` on slide A pairs with `!!title` on slide B even
  if its text changed. The recipes name every shape this way. Use unique names per slide.
- **Off-canvas staging.** Anything parked outside the slide is invisible in the show but
  still exists for Morph. Park the next beat *outside*, and on the following slide move
  it in. This is the whole trick of the tutorial:
  - title reveal: the paragraph waits below the slide on A, centred on B;
  - timeline: event k+1 waits one slide-width to the right; on the next slide every
    element shifts left by exactly one slide-width.
- **Camera illusion.** Move *everything* in the same direction by different amounts:
  far things (background photo) move least, text more, foreground overlays most. That
  parallax reads as a camera move, not as objects sliding.
- **Duration.** 1.6-2.0 s for camera moves and 1.0 s for Zoom/Push. Shorter feels like a
  PowerPoint effect; longer drags.
- Text paired by `!!name` morphs as a block. If the wording differs, PowerPoint cross-fades
  the characters inside the moving block, which looks fine.

## 2. Recipe geometry (EMU; W = 12192000, H = 6858000)

**title_reveal** (2 slides)
| object | slide A | slide B (Morph 2 s) |
|---|---|---|
| `!!bg` photo, W x 4/3 H, opacity 0.30 | top-aligned: y = 0 (bottom quarter hidden) | bottom-aligned: y = -H/3 |
| `!!kicker` "THE", ~0.3 x title size | above title | off the top, 0.22 H above the title |
| `!!title`, fit to 0.70 W, <= 118 pt, tracking 10 pt, line spacing 0.86 | centred at 0.49 H | just above the top edge |
| `!!cloud_a` (0.50 W) | top-right, y = -0.08 H | y = -1.05 H |
| `!!cloud_b` (0.58 W) | bottom-left, y = 0.62 H | y = -0.62 H (sweeps across the frame) |
| `!!title_body`, 0.62 W, tracked caps 16 pt, line spacing 1.45 | y = 1.12 H (below the slide) | vertically centred |
| `!!vignette` | full-bleed | same |
Movement: bg 0.33 H < title ~0.9 H < clouds 1.0-1.25 H, which gives the parallax.

**chapter**: dim photo, mist band across the bottom (0.45 opacity), vignette,
"CHAPTER I" kicker (body font 14 pt, tracking 8, muted), title (display, <= 96 pt),
1.2-inch hairline, subtitle caps. Entered with Zoom (1 s).

**timeline, mode="pan"**: line at 0.36 H from the first dot to the last; each event at
cx = W/2 + (i - k)·W on slide k (only events k-1..k+1 are placed). Per event: photo
0.78 W x H at opacity 0.28 with 100 pt soft edges, behind everything; date (heading font
26 pt) above the line; 0.16-inch dot on the line; title (heading font <= 54 pt) below;
one-sentence text (body font 16 pt, 0.38 W). Slide 1 is entered with Zoom (or the
given `entry`), the rest Morph 1.6 s.

**timeline, mode="push"**: one event per slide, centred; line from the dot to the right edge on
the first slide, edge to edge in the middle, left edge to the dot on the last.
Push from the right (`<p:push dir="l"/>`, verified: the new slide enters from the right).

**statement**: heading font italic <= 44 pt in 0.70 W, kicker above, "-- attribution" below.
**split**: photo 0.58 W, full height, soft edge 90 pt, opacity ~0.7, melting into black;
text column 0.35 W on the other side (kicker, heading <= 46 pt, hairline, body 16 pt).
**big_number**: display font <= 180 pt, tracked label, one muted line.
**closing**: like title A with clouds, fade through black.

## 3. Designing a custom sequence

Plan a Morph sequence as a storyboard of "camera positions":
1. Draw the full scene larger than the slide (a strip for a pan, a tall column for a tilt).
2. Each slide is a window onto that scene; shift every element by the window offset.
3. Assign depth: background x0.3, midground (text) x1, foreground overlays x1.3 of the offset.
4. Keep one `!!name` per element across all slides of the sequence.
5. Leave entry/exit elements just outside the frame (0.05-0.2 H/W beyond the edge),
   not far away, or Morph speeds them through the frame too fast.

Ideas that stay in style:
- **Zoom-in reveal:** slide A shows the whole photo; slide B scales the same `!!bg` photo
  to 160% centred on a detail, and a caption fades in. A slow push-in.
- **Fog parting:** two mist overlays meet in the centre on A and move apart left/right on B,
  revealing the title behind them.
- **Map journey:** a large map image moves under a fixed marker; each slide re-centres it.
- **Portrait gallery:** like timeline pan, but portraits with soft edges and names.
Build these with `new_slide`, `add_picture`, `add_text`, `set_transition(s, "morph")`.

## 4. The source video, step by step

Luis Urrutia, "Cinematic presentations in POWERPOINT", PowerPoint for Microsoft 365.

Title reveal
- 0:11 Right-click slide > Format Background > Solid fill **black**.
- 0:19 Paste a wide atmospheric image (the example is an AI-style painting of ancient Rome at golden hour).
- 0:31 Picture Format > Crop: make the picture larger so ~3/4 shows and the bottom quarter is hidden.
- 0:50 Format Picture > Picture > **Transparency 70%**.
- 1:01 Insert text box, centred, white, font **Felix Titling**, large; 1:23 Character
  Spacing > **Expanded by 10 pt**. Ctrl+drag to duplicate for "THE" / "ROMAN" / "EMPIRE".
- 1:48 Search "cloud png"; a real PNG shows a checkerboard when opened. Paste, shrink, place
  at a corner; 2:18 Transparency **40%**; Picture Color: raise **temperature** (brownish)
  and saturation slightly; Ctrl+drag a second cloud to the opposite corner.
- 2:48 Recolour the title to a light **sand** colour so it blends.
- 3:01 **Ctrl+D** duplicate. On the copy: select clouds + title, Shift+drag them **up off the
  slide**, spreading the lines apart; 3:51 re-crop the photo to show the hidden bottom
  quarter.
- 4:02 Add the paragraph on slide 2; copy it to slide 1 and park it **below** the slide.
- 4:20 Slide 2 > Transitions > **Morph**.

Timeline (pro version)
- 4:41 Black slide; text boxes for date, event title, short description.
- 5:00 Shift-select them, Ctrl+drag a copy **to the right, outside the slide** = event 2.
- 5:33 Circle (Shift for perfect), no outline, white fill, under the date; 5:49 Shift+line from
  the circle to the far right, white; copy the circle under event 2's date.
- 6:15 Paste an image for event 1: Transparency **~75%**, Format > Effects > **Soft Edges**
  (40 pt); send to back. 6:51 Duplicate it to the right for event 2; Change Picture >
  From Clipboard, re-apply transparency. 7:03 Align centre everything per event.
- 7:48 Group title + description per event.
- 8:00 Move event 2 left... 8:09 Ctrl+D; on the copy shift both events, both images, circles
  and line left by one slide-width so event 2 is centred; extend the line. 9:00 **Morph**.
- 9:07 Use a different transition between sections: **Zoom**.
- 9:24 Simple version (easier with many dates): duplicate the slide, extend the line to the left
  border, replace text and image, 10:04 transition **Push**, Effect Options **From Right**.

## 5. OOXML reference (what cinematic.py writes)

Morph (on the second slide; fallback for old viewers is a fade):
```xml
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main"
             xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p159">
    <p:transition spd="slow" p14:dur="2000"><p159:morph option="byObject"/></p:transition>
  </mc:Choice>
  <mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback>
</mc:AlternateContent>
```
Placed right after `<p:clrMapOvr>` in the slide. PowerPoint reads it as EntryEffect 3954
(Morph by object). Zoom = `<p:zoom dir="in"/>`, Push from right = `<p:push dir="l"/>`,
fade through black = `<p:fade thruBlk="1"/>`.

Picture transparency 70%: `<a:blip r:embed="..."><a:alphaModFix amt="30000"/></a:blip>`
Soft edges 40 pt: `<a:effectLst><a:softEdge rad="508000"/></a:effectLst>` in `p:spPr`
Letter spacing +10 pt: `<a:rPr spc="1000" cap="all">`. Text alpha: `<a:srgbClr val="EFE4CC"><a:alpha val="60000"/></a:srgbClr>`

## 6. Troubleshooting

- **Morph looks like a fade.** Names don't match between the two slides, or the object
  changed type (picture vs shape). Check `shape.name` on both slides.
- **Things fly diagonally across the frame.** An off-canvas element was parked too far away, or
  on the wrong side. Park it just beyond the edge it should enter from.
- **Title wraps unexpectedly.** Use explicit `\n` line breaks; `fit_size` sizes each line.
- **Boxes or missing glyphs.** The font lacks the script. Let `add_text` auto-pick (default),
  or pass a font that covers it.
- **Hard rectangle around a timeline photo.** Increase `soft_edge` (80-120 pt) or shrink the box.
- **render.py fails on Windows.** PowerPoint may be showing a modal dialog (sign-in,
  activation); close it and retry. Elsewhere LibreOffice renders stills only, with no Morph.
