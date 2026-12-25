"""Build the Bollywood emoji quiz deck.

Run:  uv run --quiet --with python-pptx python3 build.py
Edit: change a row in ROUNDS, then run again.
"""

import re
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

OUT = Path(__file__).with_name("Bollywood-Emoji-Quiz.pptx")

# Colors
BG = RGBColor(0x2A, 0x0A, 0x3D)       # deep purple
BG_ANSWER = RGBColor(0x5A, 0x0B, 0x2E)  # maroon
GOLD = RGBColor(0xFF, 0xC8, 0x3D)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
SOFT = RGBColor(0xE6, 0xD5, 0xF2)

FONT = "Arial"
W, H = Inches(13.333), Inches(7.5)

# (emoji clue, movie, year, why the emojis fit)
ROUNDS = [
    ("Round 1", "Warm-up", [
        ("3  🤪  🤪  🤪", "3 Idiots", 2009, "Three + idiots."),
        ("🔥  👬  🏍️  🪙", "Sholay", 1975, "Sholay means embers. Two friends, a bike, a coin."),
        ("❤️  🤵  👰  🚂", "Dilwale Dulhania Le Jayenge", 1995, "The big-hearted one takes the bride. Train ending."),
        ("🏏  🌾  💰  🇬🇧", "Lagaan", 2001, "A cricket match to cancel the farm tax."),
        ("🤼  👨  👧  👧  🥇", "Dangal", 2016, "Dad trains his daughters to wrestle for gold."),
        ("🏑  👩  🇮🇳  🏆", "Chak De! India", 2007, "The women's hockey team wins for India."),
        ("👽  📻  🙏", "PK", 2014, "An alien with a radio asks about God."),
        ("🦁  👮", "Singham", 2011, "Singham means lion. He is a cop."),
        ("1  🐅  🕵️", "Ek Tha Tiger", 2012, "Ek means one. Tiger is a spy."),
        ("🕉️  ☮️  🕉️", "Om Shanti Om", 2007, "Om + Shanti (peace) + Om."),
    ]),
    ("Round 2", "Getting filmy", [
        ("😄  😢  👪", "Kabhi Khushi Kabhie Gham", 2001, "Sometimes happy, sometimes sad. A family story."),
        ("🏘️  👦  🎤", "Gully Boy", 2019, "Gully means street. A boy who raps."),
        ("⭐  🌍  👦  🎨", "Taare Zameen Par", 2007, "Stars on earth. A boy who paints."),
        ("👑  👰  ✈️  🗼", "Queen", 2014, "A bride goes on her honeymoon alone, to Paris."),
        ("🏃  🥛  🏃", "Bhaag Milkha Bhaag", 2013, "Bhaag means run. Milkha sounds like milk."),
        ("🤵  🇮🇳  ⌚  💨", "Mr. India", 1987, "Mr. + India. A wrist gadget makes him vanish."),
        ("🐘  🤝  👨", "Haathi Mere Saathi", 1971, "Elephant, my friend."),
        ("🚂  👫  🤝", "Jab We Met", 2007, "They met on a train."),
        ("🤏  🤏  ❤️  🏀", "Kuch Kuch Hota Hai", 1998, "Kuch kuch means a little, a little. Love and basketball."),
        ("12  ❌  📚", "12th Fail", 2023, "12 + fail."),
    ]),
    ("Round 3", "Only for true fans", [
        ("🙈  🎹  🐇", "Andhadhun", 2018, "A 'blind' piano player. A rabbit changes it all."),
        ("🍬  🤫  ❤️", "Barfi!", 2012, "Barfi is a sweet. The hero cannot speak."),
        ("👴  🚽  🚗", "Piku", 2015, "A father, his tummy trouble, and a road trip."),
        ("🚽  1  ❤️  📖", "Toilet: Ek Prem Katha", 2017, "Toilet + ek (one) + love + story."),
        ("👻  👩  🧵  🌙", "Stree", 2018, "A woman ghost at night. The hero is a tailor."),
        ("👁️  👪  🎬  🤫", "Drishyam", 2015, "Drishyam means what is seen. A film-loving dad hides a secret."),
        ("🚗  🇪🇸  🍅  🐂", "Zindagi Na Milegi Dobara", 2011, "A road trip in Spain. Tomato fight and bull run."),
        ("📅  ❓  ❤️  🗽", "Kal Ho Naa Ho", 2003, "Tomorrow may not come. Love in New York."),
        ("👊  🏥  🤗", "Munna Bhai M.B.B.S.", 2003, "A goon turns doctor. The magic hug."),
        ("🔍  👰  👰  🚂", "Laapataa Ladies", 2024, "Two brides get swapped on a train."),
    ]),
]

TOTAL = sum(len(items) for _, _, items in ROUNDS)


def new_slide(prs, color):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank layout
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color
    for top in (0, H - Inches(0.18)):  # gold bars, top and bottom
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, top, W, Inches(0.18))
        bar.fill.solid()
        bar.fill.fore_color.rgb = GOLD
        bar.line.fill.background()
    return slide


def add_text(slide, text, top, height, size, color=WHITE, bold=False,
             emoji=False, align=PP_ALIGN.CENTER, left=Inches(0.5), width=None):
    width = width or (W - Inches(1.0))
    box = slide.shapes.add_textbox(left, top, width, height)
    frame = box.text_frame
    frame.word_wrap = True
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = frame.paragraphs[0]
    para.alignment = align
    # Emoji runs stay on the default font so the color emoji font is used.
    # Plain digits inside a clue ("3", "12") get the deck font, in bold.
    parts = [(text, False)] if not emoji else [
        (tok, True) if tok.strip() and not tok.isascii() else (tok, False)
        for tok in re.split(r"(\s+)", text) if tok
    ]
    for tok, is_emoji in parts:
        run = para.add_run()
        run.text = tok
        run.font.size = Pt(size)
        run.font.color.rgb = color
        if not is_emoji:
            run.font.name = FONT
            run.font.bold = bold or (emoji and bool(tok.strip()))
    return box


def title_slide(prs):
    s = new_slide(prs, BG)
    add_text(s, "🎬  🍿  🎭", Inches(0.9), Inches(1.6), 88, emoji=True)
    add_text(s, "BOLLYWOOD EMOJI QUIZ", Inches(2.7), Inches(1.4), 66, GOLD, bold=True)
    add_text(s, "Guess the movie from the emojis", Inches(4.1), Inches(0.9), 32, WHITE)
    add_text(s, f"{TOTAL} movies  •  {len(ROUNDS)} rounds", Inches(5.2), Inches(0.7), 24, SOFT)


def rules_slide(prs):
    s = new_slide(prs, BG)
    add_text(s, "HOW TO PLAY", Inches(0.5), Inches(1.1), 48, GOLD, bold=True)
    rules = [
        ("👥", "Make teams."),
        ("👀", "Look at the emojis."),
        ("📣", "Shout the movie name."),
        ("⏰", "You get 20 seconds."),
        ("✅", "First right answer gets 1 point."),
        ("🏆", "Most points wins."),
    ]
    top = Inches(1.8)
    for icon, line in rules:  # icon and words sit in two boxes so the words keep the deck font
        add_text(s, icon, top, Inches(0.8), 32, emoji=True,
                 left=Inches(3.2), width=Inches(0.9))
        add_text(s, line, top, Inches(0.8), 32, WHITE,
                 align=PP_ALIGN.LEFT, left=Inches(4.2), width=Inches(8.0))
        top += Inches(0.82)


def round_slide(prs, name, tagline, count):
    s = new_slide(prs, BG)
    add_text(s, name.upper(), Inches(2.0), Inches(1.6), 80, GOLD, bold=True)
    add_text(s, tagline, Inches(3.7), Inches(0.9), 36, WHITE)
    add_text(s, f"{count} movies", Inches(4.7), Inches(0.7), 24, SOFT)


def question_slide(prs, round_name, n, clue, movie, year, why):
    s = new_slide(prs, BG)
    add_text(s, f"{round_name}  •  Movie {n} of {TOTAL}", Inches(0.35), Inches(0.6), 20, SOFT)
    add_text(s, clue, Inches(1.6), Inches(3.2), 110, emoji=True)
    add_text(s, f"Hint: {year}", Inches(5.2), Inches(0.7), 30, GOLD, bold=True)
    add_text(s, "Click for the answer", Inches(6.3), Inches(0.5), 16, SOFT)
    # No speaker notes: a slide with notes makes the macOS Finder preview hang.


def answer_slide(prs, round_name, n, clue, movie, year, why):
    s = new_slide(prs, BG_ANSWER)
    add_text(s, f"{round_name}  •  Movie {n} of {TOTAL}  •  Answer", Inches(0.35), Inches(0.6), 20, SOFT)
    add_text(s, clue, Inches(1.1), Inches(1.5), 60, emoji=True)
    size = 60 if len(movie) <= 20 else 46
    add_text(s, movie.upper(), Inches(2.8), Inches(1.8), size, GOLD, bold=True)
    add_text(s, str(year), Inches(4.6), Inches(0.7), 30, WHITE, bold=True)
    add_text(s, why, Inches(5.4), Inches(1.0), 24, SOFT)


def end_slides(prs):
    s = new_slide(prs, BG)
    add_text(s, "🧮", Inches(0.9), Inches(1.5), 88, emoji=True)
    add_text(s, "COUNT THE POINTS", Inches(2.6), Inches(1.3), 60, GOLD, bold=True)
    add_text(s, f"Out of {TOTAL}. A tie? Act out a movie. No words.", Inches(4.0), Inches(0.9), 28, WHITE)

    s = new_slide(prs, BG_ANSWER)
    add_text(s, "🏆  🎉  💃  🕺", Inches(1.2), Inches(1.6), 88, emoji=True)
    add_text(s, "PICTURE ABHI BAAKI HAI!", Inches(3.0), Inches(1.4), 60, GOLD, bold=True)
    add_text(s, "Thanks for playing", Inches(4.5), Inches(0.9), 32, WHITE)


def main():
    prs = Presentation()
    prs.slide_width, prs.slide_height = W, H
    for _, _, items in ROUNDS:  # joined emojis split apart in PowerPoint, so keep them out
        for clue, movie, _, _ in items:
            assert "\u200d" not in clue, f"joined emoji in clue for {movie}"
            assert "\u20e3" not in clue, f"keycap emoji in clue for {movie}; use a plain digit"
            assert len(clue.split()) <= 5, f"clue too wide for {movie}"

    title_slide(prs)
    rules_slide(prs)
    n = 0
    for name, tagline, items in ROUNDS:
        round_slide(prs, name, tagline, len(items))
        for clue, movie, year, why in items:
            n += 1
            question_slide(prs, name, n, clue, movie, year, why)
            answer_slide(prs, name, n, clue, movie, year, why)
    end_slides(prs)

    prs.save(OUT)
    print(f"saved {OUT} with {len(prs.slides)} slides, {n} movies")


if __name__ == "__main__":
    main()
