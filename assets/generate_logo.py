"""Offline placeholder college logo generator using Pillow.

Run directly to regenerate `assets/college_logo.png`:
    python assets/generate_logo.py
"""

from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

ASSETS_DIR = Path(__file__).resolve().parent
OUTPUT_PATH = ASSETS_DIR / "college_logo.png"


def _load_font(size: int) -> ImageFont.ImageFont | ImageFont.FreeTypeFont:
    candidates = [
        "arialbd.ttf",
        "arial.ttf",
        "calibrib.ttf",
        "DejaVuSans-Bold.ttf",
    ]
    for name in candidates:
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            continue
    return ImageFont.load_default()


def generate_college_logo(
    output_path: Path = OUTPUT_PATH,
    primary_hex: str = "#1B365D",
    accent_hex: str = "#C59B27",
    monogram: str = "AIET",
) -> Path:
    """Create a crisp 512x512 institutional shield emblem PNG with transparency."""
    size = 512
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    # Outer shield silhouette
    outer_shield = [
        (86, 54),
        (426, 54),
        (426, 255),
        (395, 345),
        (335, 415),
        (256, 464),
        (177, 415),
        (117, 345),
        (86, 255),
    ]
    draw.polygon(outer_shield, fill=primary_hex, outline=accent_hex)

    # Thick gold border along shield perimeter
    draw.line(outer_shield + [outer_shield[0]], fill=accent_hex, width=14, joint="curve")

    # Inner shield inset
    inner_shield = [
        (112, 80),
        (400, 80),
        (400, 250),
        (372, 328),
        (318, 390),
        (256, 434),
        (194, 390),
        (140, 328),
        (112, 250),
    ]
    draw.line(inner_shield + [inner_shield[0]], fill="#FFFFFF", width=3, joint="curve")

    # Top academic ribbon band
    draw.rectangle([128, 102, 384, 152], fill=accent_hex)

    # Open book / pillar motif in center
    draw.polygon([(256, 240), (168, 222), (168, 312), (256, 330)], fill="#FFFFFF")
    draw.polygon([(256, 240), (344, 222), (344, 312), (256, 330)], fill="#E8EEF5")
    draw.line([(256, 240), (256, 330)], fill=primary_hex, width=5)

    # Three gold knowledge stars above the book
    for cx in (206, 256, 306):
        r = 10
        draw.ellipse([cx - r, 182 - r, cx + r, 182 + r], fill=accent_hex)

    # Monogram text inside top ribbon
    font_ribbon = _load_font(34)
    bbox = draw.textbbox((0, 0), monogram, font=font_ribbon)
    tw = bbox[2] - bbox[0]
    th = bbox[3] - bbox[1]
    draw.text(
        (256 - tw / 2, 127 - th / 2 - bbox[1] / 2),
        monogram,
        fill=primary_hex,
        font=font_ribbon,
    )

    # Bottom motto bar
    font_sub = _load_font(22)
    sub_text = "EST. 1998"
    sbbox = draw.textbbox((0, 0), sub_text, font=font_sub)
    sw = sbbox[2] - sbbox[0]
    draw.text((256 - sw / 2, 355), sub_text, fill="#FFFFFF", font=font_sub)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    img.save(output_path, format="PNG")
    return output_path


if __name__ == "__main__":
    saved = generate_college_logo()
    print(f"Generated institutional logo at: {saved}")
