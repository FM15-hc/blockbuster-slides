"""Example build script: a cinematic deck on Ancient Greece using every recipe, in movie mode
(letterbox, film grain, auto-advancing slides with choreographed animations).

With no photos available it generates procedural backdrops; with real photos, pass them
to the recipes instead (and run backdrop.grade() on them so they share one look).

    python ancient_greece.py OUT_DIR
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "scripts"))

from backdrop import scene  # noqa: E402
from cinematic import Deck  # noqa: E402

out = os.path.abspath(sys.argv[1] if len(sys.argv) > 1 else "greece_out")
img = os.path.join(out, "img")
os.makedirs(img, exist_ok=True)


def plate(name, **kw):
    p = os.path.join(img, name + ".jpg")
    if not os.path.exists(p):
        scene(p, **kw)
    return p


hero = plate("hero", palette="golden", motif="temple", seed=3, tall=True)   # tall plate: vertical morph pan
dusk = plate("dusk", palette="dusk", motif="ruins", seed=5)
mist = plate("mist", palette="mist", motif="columns", seed=8)
dawn = plate("dawn", palette="dawn", motif="temple", seed=11)
ember = plate("ember", palette="ember", motif="ruins", seed=4)
night = plate("night", palette="night", motif="none", seed=9)

deck = Deck(style="epic", assets_dir=os.path.join(out, "assets"), letterbox=True, grain=0.07, autoplay=True)

deck.title_reveal(
    hero, "ANCIENT\nGREECE", kicker="THE WORLD OF",
    body=("From scattered city-states around the Aegean rose the ideas that still shape the world: "
          "democracy, philosophy, theatre, history and the Olympic games. For a thousand years the Greeks "
          "argued, built, sailed and fought, and left behind a civilisation that Rome would inherit."),
    notes=("Open in silence for two seconds.", "The paragraph rises as the camera tilts down."))

deck.chapter(dusk, "I", "THE AGE OF\nHEROES", subtitle="1600 - 1100 BC")

deck.timeline([
    dict(date="c. 1600 BC", title="Mycenae rises", image=mist,
         text="Warrior kings build fortified palaces and bury their dead in masks of gold."),
    dict(date="776 BC", title="The first Olympics", image=dawn,
         text="Athletes from rival cities compete at Olympia under a sacred truce."),
    dict(date="508 BC", title="Democracy in Athens", image=hero,
         text="Cleisthenes hands power to the citizens' assembly: rule by the people."),
    dict(date="480 BC", title="Salamis", image=ember,
         text="A Greek fleet crushes the Persian navy in the narrow straits."),
], mode="pan", entry="zoom")

deck.statement("Know thyself.", kicker="ΓΝΩΘΙ ΣΑΥΤΟΝ · Delphi",
               attribution="Inscribed at the Temple of Apollo", image=night)

deck.split(dawn, "The Golden Age", kicker="Athens, 5th century BC",
           body=("Under Pericles the Parthenon rose on the Acropolis, Sophocles filled the theatre "
                 "and Socrates questioned everyone in the agora."))

deck.push_in(dusk, focus=(0.62, 0.62), zoom=1.9, kicker="Athens, 447 BC", title="The Acropolis",
             text="A rock above the city, crowned with marble.", detail_title="The Parthenon",
             detail_text="Fifteen years of work, and not one perfectly straight line.")

deck.big_number("146 BC", "Greece falls to Rome", text="But the conquered conquered their conqueror.", image=dusk)

deck.timeline([
    dict(date="431 BC", title="War with Sparta", text="Twenty-seven years of conflict drain Athens.", image=ember),
    dict(date="336 BC", title="Alexander", text="A Macedonian king carries Greek culture to India.", image=mist),
], mode="push", entry="fade_black")

deck.closing("ΕΥΧΑΡΙΣΤΩ", subtitle="Thank you", image=hero)

deck.credits([("Sources", ["Thucydides, History of the Peloponnesian War", "Herodotus, Histories",
                           "Plutarch, Life of Pericles"]),
              ("Images", ["Procedural matte paintings (cinematic-powerpoint)"])],
             title="Ancient Greece", image=night)

path = deck.save(os.path.join(out, "Ancient_Greece.pptx"))
print(path, len(deck.prs.slides), "slides")
