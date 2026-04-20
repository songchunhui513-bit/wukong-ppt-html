#!/usr/bin/env python3
"""Convert rendered HTML-PPT PNGs into a widescreen PPTX for Keynote import."""

from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Emu
from pptx.enum.shapes import MSO_SHAPE

SLIDE_WIDTH = Inches(13.333)   # 16:9 widescreen
SLIDE_HEIGHT = Inches(7.5)
PNG_DIR = Path("./index-png")
OUT_FILE = Path("./AI-智能助手工具调研.pptx")

def main():
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT

    # Collect PNGs in order
    pngs = sorted(PNG_DIR.glob("index_*.png"))
    if not pngs:
        print(f"No PNGs found in {PNG_DIR}")
        return

    for png in pngs:
        # Use blank layout
        blank_layout = prs.slide_layouts[6]  # 6 = blank in default template
        slide = prs.slides.add_slide(blank_layout)

        # Add image covering entire slide
        slide.shapes.add_picture(
            str(png),
            left=Inches(0),
            top=Inches(0),
            width=SLIDE_WIDTH,
            height=SLIDE_HEIGHT,
        )
        print(f"  Added: {png.name}")

    prs.save(str(OUT_FILE))
    print(f"\nSaved: {OUT_FILE.resolve()}")
    print(f"Slides: {len(pngs)}")

if __name__ == "__main__":
    main()
