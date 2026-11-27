"""Build the LinkedIn demo video (outputs/demo.mp4) from the generated slides and dashboard screenshots.

Needs ffmpeg and poppler (pdftoppm). Frames: title card, the command, the nine AAPL slides, the dashboard, outro.
Dashboard screenshots are taken with Playwright beforehand (see README) and passed as arguments.
"""
from __future__ import annotations

import subprocess
import sys
import tempfile
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parents[1]
FONT = "/usr/share/fonts/truetype/dejavu/"
NAVY, GOLD, ICE, WHITE = (30, 39, 97), (201, 162, 39), (202, 220, 252), (255, 255, 255)


def card(path, lines, mono=None):
    im = Image.new("RGB", (1920, 1080), NAVY)
    d = ImageDraw.Draw(im)
    y = 300
    for txt, size, color, bold in lines:
        f = ImageFont.truetype(FONT + ("DejaVuSerif-Bold.ttf" if bold else "DejaVuSans.ttf"), size)
        d.text((160, y), txt, font=f, fill=color)
        y += int(size * 1.6)
    if mono:
        d.rounded_rectangle((160, y + 30, 1760, y + 70 + 52 * len(mono)), 14, fill=(15, 20, 48))
        f = ImageFont.truetype(FONT + "DejaVuSansMono.ttf", 34)
        for i, t in enumerate(mono):
            d.text((200, y + 55 + 52 * i), t, font=f, fill=(232, 236, 248) if not t.startswith("$") else GOLD)
    im.save(path)


def main(dash_shots):
    tmp = Path(tempfile.mkdtemp())
    subprocess.run(["pdftoppm", "-png", "-scale-to-x", "1920", "-scale-to-y", "1080",
                    str(ROOT / "pdf" / "AAPL_Pitch_Book.pdf"), str(tmp / "s")], check=True)
    slides = sorted(tmp.glob("s-*.png"), key=lambda p: int(p.stem.split("-")[1]))
    card(tmp / "c0.png", [("Pitch Book Generator", 84, WHITE, True),
                          ("From my valuation models to a banker-style pitch book in seconds", 40, ICE, False),
                          ("85 companies  |  DCF, trading comps, precedent deals, industry context", 34, GOLD, False)])
    card(tmp / "c1.png", [("One command per company", 60, WHITE, True)],
         ["$ python deck.py AAPL --llm cache", "AAPL_Pitch_Book.pptx   (9 slides, native charts)",
          "$ python deck.py            # all 85 decks in about 11 seconds",
          "$ python deck.py AAPL --llm api   # live copy from the Anthropic API"])
    card(tmp / "c2.png", [("The LLM writes words, never numbers", 60, WHITE, True),
                          ("Every number on the slides comes from the models.", 38, ICE, False),
                          ("A guard rejects any LLM text that contains a number.", 38, ICE, False)])
    card(tmp / "c3.png", [("85 pitch books, 86 live-formula workbooks", 60, WHITE, True),
                          ("Excel matches Python on 3,163 values", 38, ICE, False),
                          ("github.com/tomasalarcon10/pitch-book-generator", 40, GOLD, False)])
    seq = [(tmp / "c0.png", 3.5), (tmp / "c1.png", 5), (tmp / "c2.png", 4.5)] + [(p, 3.2) for p in slides] + \
          [(Path(p), 4) for p in dash_shots] + [(tmp / "c3.png", 4.5)]
    lst = tmp / "list.txt"
    with open(lst, "w") as f:
        for p, d in seq:
            f.write(f"file '{p}'\nduration {d}\n")
        f.write(f"file '{seq[-1][0]}'\n")
    out = ROOT / "outputs" / "demo.mp4"
    subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", str(lst), "-vf",
                    "scale=1920:1080:force_original_aspect_ratio=decrease,pad=1920:1080:(ow-iw)/2:(oh-ih)/2:white,"
                    "format=yuv420p,fps=30", "-c:v", "libx264", "-crf", "23", "-movflags", "+faststart", str(out)],
                   check=True)
    print(out, round(sum(d for _, d in seq), 1), "s")


if __name__ == "__main__":
    main(sys.argv[1:])
