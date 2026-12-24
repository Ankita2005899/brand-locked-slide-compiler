"""Tiny offline script to create a clean blue-and-green placeholder assets/college_logo.png.

Usage (from project root):
    python generate_sample_logo.py
"""

from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_PATH = BASE_DIR / "assets" / "college_logo.png"

BLUE_PRIMARY = "#2563EB"
BLUE_DARK = "#1E40AF"
BLUE_SOFT = "#EFF6FF"
GREEN_ACCENT = "#10B981"
GREEN_SOFT = "#ECFDF5"
WHITE = "#FFFFFF"


def _load_font(size: int) -> ImageFont.ImageFont | ImageFont.FreeTypeFont:
    for name in ("calibrib.ttf", "arialbd.ttf", "arial.ttf", "DejaVuSans-Bold.ttf"):
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            continue
    return ImageFont.load_default()


def create_placeholder_logo(output_path: Path = OUTPUT_PATH, force: bool = True) -> Path:
    """Create a 512x512 transparent blue-and-green institutional emblem PNG."""
    if output_path.exists() and not force:
        return output_path

    size = 512
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    # Outer shield silhouette
    shield = [
        (88, 56),
        (424, 56),
        (424, 256),
        (392, 346),
        (334, 414),
        (256, 462),
        (178, 414),
        (120, 346),
        (88, 256),
    ]
    draw.polygon(shield, fill=BLUE_PRIMARY)
    draw.line(shield + [shield[0]], fill=GREEN_ACCENT, width=16, joint="curve")

    # Crisp white inner ring
    inner = [
        (114, 82),
        (398, 82),
        (398, 252),
        (368, 330),
        (316, 390),
        (256, 432),
        (196, 390),
        (144, 330),
        (114, 252),
    ]
    draw.line(inner + [inner[0]], fill=WHITE, width=4, joint="curve")

    # Top mint-green ribbon bar
    draw.rounded_rectangle([134, 104, 378, 156], radius=10, fill=GREEN_SOFT, outline=GREEN_ACCENT, width=4)
    font_top = _load_font(30)
    title = "SLIDEVAULT"
    tb = draw.textbbox((0, 0), title, font=font_top)
    draw.text((256 - (tb[2] - tb[0]) / 2, 130 - (tb[3] - tb[1]) / 2 - tb[1] / 2), title, fill=BLUE_DARK, font=font_top)

    # Open academic book icon in white & soft blue
    draw.polygon([(256, 232), (166, 214), (166, 314), (256, 332)], fill=WHITE)
    draw.polygon([(256, 232), (346, 214), (346, 314), (256, 332)], fill=BLUE_SOFT)
    draw.line([(256, 232), (256, 332)], fill=BLUE_DARK, width=5)

    # Three emerald accent dots above the book
    for cx in (208, 256, 304):
        draw.ellipse([cx - 9, 178 - 9, cx + 9, 178 + 9], fill=GREEN_ACCENT)

    # Bottom motto
    font_sub = _load_font(17)
    sub = "EST. 1998"
    sb = draw.textbbox((0, 0), sub, font=font_sub)
    draw.text((256 - (sb[2] - sb[0]) / 2, 354), sub, fill=WHITE, font=font_sub)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    img.save(output_path, format="PNG")
    return output_path


if __name__ == "__main__":
    saved = create_placeholder_logo(force=True)
    print(f"Created placeholder college logo at: {saved}")
