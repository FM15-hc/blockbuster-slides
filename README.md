# Blockbuster Slides

**Turn any PowerPoint deck into a blockbuster.**

A Claude skill for PowerPoint decks that play like a film's opening titles. Dimmed full-bleed photos under a slow Ken Burns camera, large tracked serif titles, light
flares, mist, letterbox bars and film grain, Morph camera moves between slides, word-by-word
quotes and rolling credits. It is all native PowerPoint: the deck plays in PowerPoint itself,
every animation stays editable in the Animation Pane, and a self-playing version exports to
an MP4 film.

<p align="center">
  <img src="docs/preview.gif" width="720" alt="A deck's opening as PowerPoint plays it: the title THE WORLD OF ANCIENT GREECE settles under a slow camera push, a flare crosses it, then Morph tilts down into the next slide">
</p>

<p align="center"><sub>The opening of <code>examples/ancient_greece.py</code>, recorded from PowerPoint's own video export. The example paints its own backdrops, so it runs without photos.</sub></p>

## What it does

| | |
|---|---|
| **Cinematic recipes** | Prologue cards on black, title reveal, chapter, timeline, statement, split, big number, push-in, closing and rolling credits, each with its own choreographed shot. |
| **Animation engine** | Fades, rises, settles, wipes, motion paths, Ken Burns, and word-by-word or letter-by-letter reveals, written as PowerPoint's own timing XML. |
| **Reel transitions** | Slides that grow out of each other (pullback, fall, cards, strips, dive, sweep, page), in a new deck or added to a finished one without changing its content. |
| **Live talks** | Click-driven decks: each press brings one result, a clip starts on a press, music steps aside while someone speaks on screen, and the presenter gets a printed cue sheet. |
| **Music and movie mode** | A score across the whole deck or a cue on one slide, and decks that play by themselves and export as a full-HD film. |
| **Checks** | `lint.py` finds text off the slide, overlaps, timing problems and music that would hold a slide. `render.py` renders stills and an MP4 through PowerPoint. `rehearse.py` presses through a real, silent slide show and reports what the room would see and hear. `deckdiff.py` proves that two decks show the same content. |

Claude writes the words, builds the deck with a script you can run again, renders it, looks
at the result and fixes what it finds.

## Install

**Claude Code, as a plugin.** In a terminal:

```
claude plugin marketplace add FM15-hc/blockbuster-slides
claude plugin install blockbuster-slides@blockbuster-slides
```

Or type `/plugin` inside Claude Code and add the marketplace there.

**Claude Code, by hand.** Copy the folder `skills/blockbuster-slides` into
`~/.claude/skills/` (on Windows `%USERPROFILE%\.claude\skills\`).

**Claude apps.** Download `blockbuster-slides.zip` from the latest
[release](https://github.com/FM15-hc/blockbuster-slides/releases) (or zip the
`skills/blockbuster-slides` folder yourself) and upload it under Plugins
([claude.ai/plugins](https://claude.ai/plugins)) → Add → Upload plugin. Claude can build decks
there. Rendering, video export, adding music and rehearsal need PowerPoint on Windows, so they
only run where Claude works on your own Windows PC, as in Claude Code.

Then install the Python packages:

```
pip install python-pptx lxml Pillow numpy
```

## Requirements

- Python 3.10 or newer, with python-pptx, lxml, Pillow and numpy (tested with Python 3.11,
  python-pptx 1.0.2, lxml 6.1, Pillow 11.3 and numpy 2.4).
- To render, export video, add music or rehearse: Windows with PowerPoint (Microsoft 365,
  2019 or 2021). The scripts drive it through COM, hidden and silent, and leave a PowerPoint
  you opened yourself alone. Elsewhere `render.py` falls back to LibreOffice for stills.
- ffmpeg for video and sound; `rehearse.py` needs ffmpeg 8 or newer for its screen capture.
- Optional: a Gemini API key for `gemini_images.py`. Image models need billing enabled on the
  key's Google Cloud project (about 4-5 US cents per image).

## Use it

Ask Claude for a presentation that should look impressive:

> Make a cinematic presentation about the Roman Empire, 12 slides, self-playing like a film.

> Turn this outline into a live talk where every click brings the next point.

> Add reel transitions to my finished deck without changing its content.

Claude writes a build script (`build_deck.py`) in your folder; running it again rebuilds the
deck.

Or call the library yourself:

```python
import sys; sys.path.insert(0, "skills/blockbuster-slides/scripts")
from cinematic import Deck

deck = Deck(style="epic", letterbox=True, grain=0.07)        # epic | noir | ember | frost
deck.title_reveal("img/hero.jpg", "ROMAN\nEMPIRE", kicker="THE", body="It emerged from the Roman Republic ...")
deck.chapter("img/forum.jpg", "I", "THE REPUBLIC", subtitle="509 - 27 BC")
deck.statement("Veni, vidi, vici.", kicker="47 BC", attribution="Julius Caesar", image="img/c.jpg")
deck.closing("FINIS", subtitle="Thank you", image="img/hero.jpg")
deck.save("Rome.pptx")
```

The two examples need no photos: `backdrop.scene()` paints matte-painting plates in their place.

```
python skills/blockbuster-slides/examples/ancient_greece.py out   # 16 slides, every recipe, movie mode
python skills/blockbuster-slides/examples/live_talk.py out        # a short click-driven live talk
```

The slides of `ancient_greece.py` (the rolling credits that end it are left out):

![Fifteen slides of the example: the title reveal, a chapter, a timeline, a quote, a split, a push-in, a big number, a second timeline and the closing title](docs/slides.jpg)

## Good to know

- Morph needs PowerPoint 2019, 2021 or Microsoft 365 (Windows or Mac), or PowerPoint for the
  web. Older versions, Keynote and Google Slides show a fade instead.
- Felix Titling, Garamond and Gill Sans MT ship with Office. Greek and Cyrillic text gets a
  font that covers it automatically.
- Use photos and music you own, had made for you, or have a licence for.

## What's inside

```
skills/blockbuster-slides/
├── SKILL.md       what Claude reads: the style, the workflow and the API
├── scripts/       the library and the tools
├── references/    motion, recipes, reel transitions and live talks in depth
└── examples/      two complete builds that need no photos
```

## Credits

The look follows Luis Urrutia's tutorial "Cinematic presentations in PowerPoint". The reel
transitions were studied from a Mix Slides reel on Instagram. Ideas, not code, came from
[Presentation-Skill](https://github.com/Designer-Mohamed-Abbas/Presentation-Skill),
[frontend-slides](https://github.com/zarazhangrui/frontend-slides),
[ppt-master](https://github.com/hugohe3/ppt-master),
[PPTAgent](https://github.com/icip-cas/PPTAgent) and
[MiniMax skills](https://github.com/MiniMax-AI/skills).

## License

MIT, see [LICENSE](LICENSE).

If it makes your slides better, give it a ⭐ so others can find it too.
