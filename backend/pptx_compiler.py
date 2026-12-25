"""Brand-Locked PowerPoint (.pptx) Lecture Compiler — Full-Bleed Executive Layout.

Edge-to-edge 16:9 widescreen composition eliminating floating white boxes and heavy borders:
- Cover Slide: full-bleed deep-navy gradient (#0B1F3A -> #1E3A8A), integrated borderless logo,
  emerald/blue edge accent bands, and clean typographic hierarchy
- Content Slides: full-bleed #F8FAFC canvas with hairline row separators or full-height edge-to-edge
  2-column split (left: generously padded bullets; right: full-height #F1F5F9 media panel with
  aspect-ratio-safe image fit & caption), plus full-width #ECFDF5 mint formula/callout strip
- Slim Institutional Header & Footer Lock: 0.70" navy header + 11pt footer (Department | Course |
  Topic | Faculty | Slide X of Y) without shrinking the main slide canvas
- Distinct deck_preset pipelines: full_lecture, revision, lab_briefing
- Automatic overflow guard via continuation slide splitting & bullet capping + speaker notes
"""

from __future__ import annotations

import math
import re
from collections import deque
from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Any

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

SLIDE_WIDTH_IN = 13.333
SLIDE_HEIGHT_IN = 7.5
SLIDE_WIDTH = Inches(SLIDE_WIDTH_IN)
SLIDE_HEIGHT = Inches(SLIDE_HEIGHT_IN)

MARGIN_X = 0.60
CONTENT_WIDTH = SLIDE_WIDTH_IN - 2 * MARGIN_X  # 12.133 inches
HEADER_H = 0.74
HEADER_RULE_H = 0.04
ZONE_TOP = HEADER_H + HEADER_RULE_H            # 0.78 inches
FOOTER_TOP = 7.02
DEFAULT_CREST_PATH = Path(__file__).resolve().parent.parent / "assets" / "college_crest.png"

FONT_HEADING = "Calibri"
FONT_BODY = "Calibri"

# Executive Brand-Locked Palette
NAVY_GRAD_START = RGBColor(11, 31, 58)       # #0B1F3A deep executive navy
NAVY_GRAD_END = RGBColor(30, 58, 138)        # #1E3A8A rich institutional navy
NAVY_HEADING = RGBColor(15, 41, 74)          # #0F294A headings & slim header
NAVY_DARK_BAR = RGBColor(8, 23, 46)          # #08172E cover bottom metadata bar
ROYAL_BLUE = RGBColor(29, 78, 216)           # #1D4ED8 primary accent
BLUE_TINT = RGBColor(239, 246, 255)          # #EFF6FF soft blue marker fill

SLATE_CANVAS = RGBColor(248, 250, 252)       # #F8FAFC full-bleed content canvas
SLATE_PANEL = RGBColor(241, 245, 249)        # #F1F5F9 full-height secondary column/panel
RULE_HAIRLINE = RGBColor(226, 232, 240)      # #E2E8F0 ultra-clean divider hairline
RULE_SUBTLE = RGBColor(203, 213, 225)        # #CBD5E1 footer/column divider

MINT_BG = RGBColor(236, 253, 245)            # #ECFDF5 full-bleed mint callout zone
EMERALD_ACCENT = RGBColor(5, 150, 105)       # #059669 emerald tag & highlight
EMERALD_BRIGHT = RGBColor(16, 185, 129)      # #10B981 vibrant thin accent line
MINT_BORDER = RGBColor(167, 243, 208)        # #A7F3D0 soft mint pill edge
MINT_TEXT_LIGHT = RGBColor(167, 243, 208)    # #A7F3D0 readable light mint on dark navy

CARD_WHITE = RGBColor(255, 255, 255)
TEXT_BODY = RGBColor(30, 41, 59)             # #1E293B
TEXT_MUTED = RGBColor(100, 116, 139)         # #64748B
SLATE_LIGHT = RGBColor(203, 213, 225)        # #CBD5E1 light body on dark navy

TITLE_PT_COVER = 38
TITLE_PT_SECTION = 34
TITLE_PT_SLIDE = 32
BODY_PT_PRIMARY = 18
BODY_PT_COMPACT = 17
FOOTER_PT = 12

CHARS_PER_LINE = 64
MAX_BULLET_CHARS = 240
MAX_LINES_WITH_CALLOUT = 10
MAX_LINES_NO_CALLOUT = 13


def _rgb_hex(c: RGBColor) -> str:
    return f"#{str(c)}"


PRESET_THEMES: dict[str, dict[str, Any]] = {
    "lecture": {
        "label": "FULL LECTURE",
        "theme_name": "Bright Slate-Blue Lecture",
        "cover_is_light": True,
        "header_is_light": True,
        "primary": RGBColor(29, 78, 216),             # #1D4ED8
        "dark_heading": RGBColor(15, 41, 74),         # #0F294A
        "soft_tint": RGBColor(239, 246, 255),         # #EFF6FF
        "canvas_bg": RGBColor(248, 250, 252),         # #F8FAFC bright airy slate-white
        "panel_bg": RGBColor(241, 245, 249),          # #F1F5F9
        "footer_bg": RGBColor(232, 238, 246),         # #E8EEF6 subtle slate-blue footer
        "left_bar": RGBColor(15, 41, 74),             # #0F294A left stripe
        "top_bar": RGBColor(29, 78, 216),             # #1D4ED8 top thin accent rule
        "pill_bg": RGBColor(219, 234, 254),           # #DBEAFE bright sky pill
        "header_bg": RGBColor(248, 250, 252),
        "header_title_fg": RGBColor(15, 41, 74),
        "header_meta_fg": RGBColor(71, 85, 105),
        "callout_border": RGBColor(147, 197, 253),    # #93C5FD soft blue border
        "cover_grad_start": RGBColor(248, 250, 252),  # #F8FAFC
        "cover_grad_end": RGBColor(239, 246, 255),    # #EFF6FF
        "cover_bg_solid": RGBColor(248, 250, 252),    # #F8FAFC bright cover
        "cover_card_bg": RGBColor(239, 246, 255),     # #EFF6FF
        "cover_card_border": RGBColor(147, 197, 253), # #93C5FD
        "cover_bar_bg": RGBColor(232, 238, 246),      # #E8EEF6
        "cover_bar_rule": RGBColor(29, 78, 216),      # #1D4ED8
        "cover_title_fg": RGBColor(15, 41, 74),       # #0F294A
        "cover_body_fg": RGBColor(30, 41, 59),        # #1E293B
        "cover_sub_fg": RGBColor(71, 85, 105),        # #475569
        "cover_meta_accent": RGBColor(29, 78, 216),   # #1D4ED8
        "cover_bar_fg": RGBColor(15, 41, 74),         # #0F294A
        "cover_bar_sub_fg": RGBColor(71, 85, 105),    # #475569
        "cover_card_heading": "TOPICS COVERED TODAY",
        "callout_heading": "KEY TAKEAWAY",
    },
    "revision": {
        "label": "REVISION BRIEF",
        "theme_name": "Pure White Amber Revision",
        "cover_is_light": True,
        "header_is_light": True,
        "primary": RGBColor(180, 83, 9),              # #B45309
        "dark_heading": RGBColor(15, 23, 42),         # #0F172A crisp dark charcoal/slate
        "soft_tint": RGBColor(255, 251, 235),         # #FFFBEB soft warm cream-amber tint
        "canvas_bg": RGBColor(255, 255, 255),         # #FFFFFF forced pure white
        "panel_bg": RGBColor(255, 255, 255),          # #FFFFFF pure white panel
        "footer_bg": RGBColor(255, 251, 235),         # #FFFBEB subtle amber-cream footer
        "left_bar": RGBColor(180, 83, 9),             # #B45309 amber left stripe
        "top_bar": RGBColor(180, 83, 9),              # #B45309 top thin amber accent rule
        "pill_bg": RGBColor(254, 243, 199),           # #FEF3C7
        "header_bg": RGBColor(255, 255, 255),         # #FFFFFF pure white header
        "header_title_fg": RGBColor(15, 23, 42),      # #0F172A
        "header_meta_fg": RGBColor(71, 85, 105),      # #475569
        "callout_border": RGBColor(180, 83, 9),       # #B45309 amber callout border
        "cover_grad_start": RGBColor(255, 255, 255),
        "cover_grad_end": RGBColor(255, 255, 255),
        "cover_bg_solid": RGBColor(255, 255, 255),    # #FFFFFF pure white cover
        "cover_card_bg": RGBColor(255, 251, 235),     # #FFFBEB
        "cover_card_border": RGBColor(180, 83, 9),    # #B45309
        "cover_bar_bg": RGBColor(255, 251, 235),      # #FFFBEB
        "cover_bar_rule": RGBColor(180, 83, 9),       # #B45309
        "cover_title_fg": RGBColor(15, 23, 42),       # #0F172A
        "cover_body_fg": RGBColor(15, 23, 42),        # #0F172A
        "cover_sub_fg": RGBColor(71, 85, 105),        # #475569
        "cover_meta_accent": RGBColor(180, 83, 9),    # #B45309
        "cover_bar_fg": RGBColor(15, 23, 42),         # #0F172A
        "cover_bar_sub_fg": RGBColor(71, 85, 105),    # #475569
        "cover_card_heading": "RAPID REVISION FOCUS & KEY CONCEPTS",
        "callout_heading": "EXAM RAPID-RECALL TAKEAWAY",
    },
    "practical": {
        "label": "LAB BRIEFING",
        "theme_name": "Cool Mint-Teal Practical",
        "cover_is_light": True,
        "header_is_light": True,
        "primary": RGBColor(15, 118, 110),            # #0F766E cool teal accent
        "dark_heading": RGBColor(19, 78, 74),         # #134E4A deep teal heading
        "soft_tint": RGBColor(240, 253, 244),         # #F0FDF4 soft mint tint
        "canvas_bg": RGBColor(240, 253, 250),         # #F0FDFA soft slate-teal editorial canvas
        "panel_bg": RGBColor(230, 250, 245),          # #E6FAF5 cool teal panel
        "footer_bg": RGBColor(225, 248, 240),         # #E1F8F0 subtle cool mint footer
        "left_bar": RGBColor(19, 78, 74),             # #134E4A deep teal left stripe
        "top_bar": RGBColor(15, 118, 110),            # #0F766E cool teal top rule
        "pill_bg": RGBColor(204, 251, 241),           # #CCFBF1
        "header_bg": RGBColor(240, 253, 250),
        "header_title_fg": RGBColor(19, 78, 74),
        "header_meta_fg": RGBColor(71, 85, 105),
        "callout_border": RGBColor(15, 118, 110),     # #0F766E subtle teal callout border
        "cover_grad_start": RGBColor(240, 253, 250),  # #F0FDFA
        "cover_grad_end": RGBColor(230, 250, 245),    # #E6FAF5
        "cover_bg_solid": RGBColor(240, 253, 250),    # #F0FDFA bright cool mint-teal cover
        "cover_card_bg": RGBColor(240, 253, 244),     # #F0FDF4
        "cover_card_border": RGBColor(15, 118, 110),  # #0F766E
        "cover_bar_bg": RGBColor(225, 248, 240),      # #E1F8F0
        "cover_bar_rule": RGBColor(15, 118, 110),     # #0F766E
        "cover_title_fg": RGBColor(19, 78, 74),       # #134E4A
        "cover_body_fg": RGBColor(15, 23, 42),        # #0F172A
        "cover_sub_fg": RGBColor(71, 85, 105),        # #475569
        "cover_meta_accent": RGBColor(15, 118, 110),  # #0F766E
        "cover_bar_fg": RGBColor(19, 78, 74),         # #134E4A
        "cover_bar_sub_fg": RGBColor(71, 85, 105),    # #475569
        "cover_card_heading": "HANDS-ON LAB BRIEFING & TOPICS",
        "callout_heading": "LAB CHECK / KEY TAKEAWAY",
    },
}
PRESET_THEMES["full_lecture"] = PRESET_THEMES["lecture"]
PRESET_THEMES["lab_briefing"] = PRESET_THEMES["practical"]


def normalize_preset(deck_preset: str | None) -> str:
    raw = (deck_preset or "lecture").strip().lower()
    if raw == "revision":
        return "revision"
    if raw in ("lab_briefing", "practical", "compact", "quick"):
        return "practical"
    if raw in ("full_lecture", "lecture", "detailed", "full", "standard"):
        return "lecture"
    return "lecture"


def resolve_preset_diagnostics(deck_preset: str | None) -> dict[str, str]:
    normalized = normalize_preset(deck_preset)
    theme = PRESET_THEMES[normalized]
    cover_bg = theme["cover_bg_solid"] if theme.get("cover_is_light") else theme["cover_grad_start"]
    return {
        "raw_preset": (deck_preset or "").strip() or "default",
        "normalized_preset": normalized,
        "theme_name": str(theme["theme_name"]),
        "theme_label": str(theme["label"]),
        "cover_background_hex": _rgb_hex(cover_bg),
        "content_background_hex": _rgb_hex(theme["canvas_bg"]),
        "accent_hex": _rgb_hex(theme["primary"]),
    }


def _fit_image_box(img_path: Path, max_width: float, max_height: float) -> tuple[float, float]:
    """Return (width_inches, height_inches) preserving aspect ratio."""
    try:
        with Image.open(img_path) as im:
            w, h = im.size
            if w <= 0 or h <= 0:
                return max_width, max_height
            ratio = min(max_width / w, max_height / h)
            return w * ratio, h * ratio
    except Exception:
        return max_width, max_height


def _add_rect(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_color: RGBColor,
    line_color: RGBColor | None = None,
    line_pt: float = 0.75,
    rounded: bool = False,
) -> Any:
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
    shape.shadow.inherit = False
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(line_pt)
    if rounded and shape.adjustments:
        shape.adjustments[0] = 0.08
    return shape


def _add_gradient_bg(
    slide: Any,
    start_color: RGBColor = NAVY_GRAD_START,
    end_color: RGBColor = NAVY_GRAD_END,
    angle: float = 35.0,
) -> Any:
    """Full-bleed gradient background rectangle spanning the entire 16:9 canvas."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0),
        Inches(0),
        SLIDE_WIDTH,
        SLIDE_HEIGHT,
    )
    shape.line.fill.background()
    fill = shape.fill
    fill.gradient()
    fill.gradient_angle = angle
    stops = fill.gradient_stops
    stops[0].position = 0.0
    stops[0].color.rgb = start_color
    stops[1].position = 1.0
    stops[1].color.rgb = end_color
    return shape


def _add_textbox(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    font_size: int = BODY_PT_PRIMARY,
    bold: bool = False,
    italic: bool = False,
    color: RGBColor = NAVY_HEADING,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    font_name: str = FONT_BODY,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
) -> Any:
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.03)
    tf.margin_right = Inches(0.03)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return box


def _set_speaker_notes(slide: Any, note_text: str) -> None:
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = (note_text or "").strip()


_TRANSPARENT_LOGO_CACHE: dict[tuple[str, int], tuple[bytes, int, int]] = {}


def _prepare_transparent_logo(logo_path: Path) -> tuple[BytesIO, int, int] | None:
    """Strip outer light/white background via edge floodfill with 1px feathering, keeping inner badge whites crisp."""
    try:
        mtime_ns = logo_path.stat().st_mtime_ns
        key = (str(logo_path.resolve()), mtime_ns, "v3")
        cached = _TRANSPARENT_LOGO_CACHE.get(key)
        if cached is not None:
            raw, w, h = cached
            return BytesIO(raw), w, h

        with Image.open(logo_path) as src:
            im = src.convert("RGBA")
            w, h = im.size
            if w <= 0 or h <= 0:
                return None
            px = im.load()

            # Check if corners already transparent or solid light/white background
            corner_samples = [px[0, 0], px[w - 1, 0], px[0, h - 1], px[w - 1, h - 1]]
            has_light_bg = any(
                a > 20 and r >= 220 and g >= 220 and b >= 220 and (max(r, g, b) - min(r, g, b)) <= 24
                for r, g, b, a in corner_samples
            )

            if has_light_bg:
                visited = bytearray(w * h)
                q: deque[tuple[int, int]] = deque()
                for x in range(w):
                    q.append((x, 0))
                    q.append((x, h - 1))
                for y in range(h):
                    q.append((0, y))
                    q.append((w - 1, y))

                while q:
                    x, y = q.popleft()
                    idx = y * w + x
                    if visited[idx]:
                        continue
                    r, g, b, a = px[x, y]
                    sat = max(r, g, b) - min(r, g, b)
                    if not (a == 0 or (r >= 236 and g >= 236 and b >= 236 and sat <= 20)):
                        continue
                    visited[idx] = 1
                    px[x, y] = (r, g, b, 0)
                    if x > 0 and not visited[idx - 1]:
                        q.append((x - 1, y))
                    if x + 1 < w and not visited[idx + 1]:
                        q.append((x + 1, y))
                    if y > 0 and not visited[idx - w]:
                        q.append((x, y - 1))
                    if y + 1 < h and not visited[idx + w]:
                        q.append((x, y + 1))

                # Subtle 1px anti-aliased feather on boundary pixels touching the transparent exterior
                for y in range(1, h - 1):
                    for x in range(1, w - 1):
                        idx = y * w + x
                        if visited[idx]:
                            continue
                        r, g, b, a = px[x, y]
                        sat = max(r, g, b) - min(r, g, b)
                        lum = (r + g + b) / 3.0
                        if sat <= 24 and lum >= 210:
                            if visited[idx - 1] or visited[idx + 1] or visited[idx - w] or visited[idx + w]:
                                alpha_scale = max(0.0, min(1.0, (248.0 - lum) / 38.0))
                                px[x, y] = (r, g, b, int(a * alpha_scale))

            bbox = im.getbbox()
            if bbox:
                im = im.crop(bbox)
            out_w, out_h = im.size
            buf = BytesIO()
            im.save(buf, format="PNG")
            raw = buf.getvalue()
            _TRANSPARENT_LOGO_CACHE[key] = (raw, out_w, out_h)
            return BytesIO(raw), out_w, out_h
    except Exception:
        return None


def _place_logo_seamless(
    slide: Any,
    logo_path: Path | None,
    box_left: float,
    box_top: float,
    box_width: float,
    box_height: float,
    align_left: bool = False,
    align_right: bool = False,
) -> tuple[float, float, float, float] | None:
    """Place college_logo.png seamlessly with outer white box/border stripped and aspect ratio preserved."""
    if not logo_path or not logo_path.exists():
        return None
    prepared = _prepare_transparent_logo(logo_path)
    if prepared is not None:
        stream, pw, ph = prepared
        ratio = min(box_width / max(1, pw), box_height / max(1, ph))
        w, h = pw * ratio, ph * ratio
        x = box_left if align_left else (box_left + box_width - w if align_right else box_left + (box_width - w) / 2)
        y = box_top + (box_height - h) / 2
        slide.shapes.add_picture(stream, Inches(x), Inches(y), width=Inches(w), height=Inches(h))
        return (x, y, w, h)
    w, h = _fit_image_box(logo_path, box_width, box_height)
    x = box_left if align_left else (box_left + box_width - w if align_right else box_left + (box_width - w) / 2)
    y = box_top + (box_height - h) / 2
    slide.shapes.add_picture(str(logo_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))
    return (x, y, w, h)


def _set_slide_bg(slide: Any, color: RGBColor) -> None:
    """Explicitly set native slide.background fill color so no slide inherits stale master white/tint."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _add_content_chrome(
    slide: Any,
    logo_path: Path | None,
    institution_name: str,
    department: str = "",
    accent_color: RGBColor = ROYAL_BLUE,
    theme: dict[str, Any] | None = None,
    chapter_label: str = "",
    logo_box_w: float = 2.40,
    logo_box_h: float = 1.78,
) -> None:
    """Airy editorial canvas matching reference screenshot: left vertical stripe, top rule, seamless inst/chapter + big top-right crest."""
    t = theme or PRESET_THEMES["lecture"]
    canvas_bg = t["canvas_bg"]
    left_bar = t.get("left_bar", t["dark_heading"])
    top_bar = t.get("top_bar", t["primary"])
    title_fg = t["header_title_fg"]
    meta_fg = t["header_meta_fg"]

    _set_slide_bg(slide, canvas_bg)
    _add_rect(slide, 0, 0, SLIDE_WIDTH_IN, SLIDE_HEIGHT_IN, canvas_bg)
    _add_rect(slide, 0, 0, 0.18, SLIDE_HEIGHT_IN, left_bar)
    _add_rect(slide, 0.18, 0, SLIDE_WIDTH_IN - 0.18, 0.08, top_bar)

    # Prominent background-removed college crest in the top-right corner of remaining slides
    logo_rect = _place_logo_seamless(
        slide,
        logo_path,
        SLIDE_WIDTH_IN - MARGIN_X - logo_box_w,
        0.12,
        logo_box_w,
        logo_box_h,
        align_right=True,
    )
    inst_right = (logo_rect[0] - 0.25) if logo_rect else (SLIDE_WIDTH_IN - MARGIN_X)
    inst_w = max(5.0, inst_right - 0.65)

    dept_txt = department or "Academic Department"
    chap_txt = (chapter_label or "").strip()
    sub_hdr_line = (
        f"{dept_txt}   •   Chapter: {chap_txt}"
        if (chap_txt and chap_txt.lower() != dept_txt.lower())
        else dept_txt
    )

    _add_textbox(
        slide,
        0.65,
        0.20,
        inst_w,
        0.32,
        institution_name.upper(),
        font_size=13,
        bold=True,
        color=title_fg,
        font_name=FONT_HEADING,
    )
    _add_textbox(
        slide,
        0.65,
        0.52,
        inst_w,
        0.28,
        sub_hdr_line,
        font_size=12,
        color=meta_fg,
        font_name=FONT_BODY,
    )


def _add_locked_footer(
    slide: Any,
    slide_num: int,
    total_slides: int,
    department: str,
    course_code: str,
    topic_label: str,
    faculty_name: str,
    lecture_date: str = "",
    dark_bg: bool = False,
    num_color: RGBColor | None = None,
    theme: dict[str, Any] | None = None,
) -> None:
    """Slim editorial footer bar matching reference: Faculty | Dept, Topic — Mode, Date | Slide X of Y."""
    t = theme or PRESET_THEMES["lecture"]
    bar_bg = RGBColor(15, 23, 42) if dark_bg else t.get("footer_bg", SLATE_PANEL)
    rule_col = RGBColor(51, 65, 85) if dark_bg else RULE_SUBTLE
    text_col = SLATE_LIGHT if dark_bg else t.get("header_meta_fg", TEXT_MUTED)
    num_col = MINT_TEXT_LIGHT if dark_bg else (num_color or t["dark_heading"])
    mode_lbl = t["label"].title()
    date_part = f"Date: {lecture_date}  |  " if lecture_date else ""

    _add_rect(slide, 0.18 if not dark_bg else 0, FOOTER_TOP, SLIDE_WIDTH_IN - (0.18 if not dark_bg else 0), 0.48, bar_bg)
    _add_rect(slide, 0.18 if not dark_bg else 0, FOOTER_TOP, SLIDE_WIDTH_IN - (0.18 if not dark_bg else 0), 0.015, rule_col)

    _add_textbox(
        slide,
        0.65,
        FOOTER_TOP + 0.06,
        4.60,
        0.36,
        f"{faculty_name}  |  {department}",
        font_size=FOOTER_PT,
        color=text_col,
        valign=MSO_ANCHOR.MIDDLE,
    )
    _add_textbox(
        slide,
        5.25,
        FOOTER_TOP + 0.06,
        4.00,
        0.36,
        f"{topic_label} — {mode_lbl}",
        font_size=FOOTER_PT,
        color=text_col,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
    )
    _add_textbox(
        slide,
        9.25,
        FOOTER_TOP + 0.06,
        SLIDE_WIDTH_IN - MARGIN_X - 9.25,
        0.36,
        f"{date_part}Slide {slide_num} of {total_slides}",
        font_size=FOOTER_PT,
        bold=True,
        color=num_col,
        align=PP_ALIGN.RIGHT,
        valign=MSO_ANCHOR.MIDDLE,
    )


def _truncate_bullet(text: str, max_chars: int = MAX_BULLET_CHARS) -> tuple[str, bool]:
    cleaned = " ".join((text or "").split())
    if len(cleaned) <= max_chars:
        return cleaned, False
    cut = cleaned[: max_chars - 3].rsplit(" ", 1)[0].rstrip(" ,;:")
    if not cut:
        cut = cleaned[: max_chars - 3]
    return f"{cut}...", True


def _estimate_lines(text: str, chars_per_line: int = CHARS_PER_LINE) -> int:
    if not text:
        return 1
    lines = 0
    for segment in text.splitlines() or [text]:
        lines += max(1, math.ceil(len(segment) / chars_per_line))
    return lines


def _paginate_bullets(
    bullets: list[str],
    max_bullets_per_slide: int,
    has_callout: bool,
    chars_per_line: int = CHARS_PER_LINE,
) -> tuple[list[list[str]], bool]:
    """Split bullets onto continuation slides using both bullet count and wrapped-line budget."""
    line_budget = MAX_LINES_WITH_CALLOUT if has_callout else MAX_LINES_NO_CALLOUT
    pages: list[list[str]] = []
    current_page: list[str] = []
    current_lines = 0
    any_truncated = False

    for raw in bullets:
        bullet_text, was_truncated = _truncate_bullet(raw)
        if was_truncated:
            any_truncated = True
        needed_lines = _estimate_lines(bullet_text, chars_per_line=chars_per_line)

        exceeds_count = len(current_page) >= max_bullets_per_slide
        exceeds_lines = current_page and (current_lines + needed_lines > line_budget)

        if exceeds_count or exceeds_lines:
            pages.append(current_page)
            current_page = [bullet_text]
            current_lines = needed_lines
        else:
            current_page.append(bullet_text)
            current_lines += needed_lines

    if current_page:
        pages.append(current_page)

    return pages or [[]], any_truncated


def _chunk_list(items: list[Any], chunk_size: int) -> list[list[Any]]:
    size = max(1, chunk_size)
    return [items[i : i + size] for i in range(0, len(items), size)]


def _clean_heading_text(raw: str) -> str:
    """Strip PDF running headers like 'Page | 1 Dr.Sujatha Rao' from headings, captions, and footers."""
    s = re.sub(r"\s*Page\s*\|\s*\d+.*$", "", (raw or ""), flags=re.IGNORECASE).strip()
    return s or (raw or "").strip()


def _friendly_image_caption(img_path: Path, idx: int, slide_heading: str) -> str:
    clean_h = _clean_heading_text(slide_heading)
    stem = img_path.stem.replace("_", " ").replace("-", " ").strip()
    if stem.lower().startswith(("slide ", "page ", "img ")):
        return f"Figure {idx}: {clean_h[:46]}"
    return f"Figure {idx}: {stem[:46]}"


def _render_bullet_card_slide(
    prs: Presentation,
    blank_layout: Any,
    logo_path: Path | None,
    institution_name: str,
    department: str,
    subtitle_meta: str,
    pill_label: str,
    heading: str,
    badge_label: str,
    bullets: list[str],
    start_index: int,
    callout_title: str,
    callout_text: str,
    speaker_notes: str,
    image_paths: list[Path] | None = None,
    step_prefix: str = "",
    theme: dict[str, Any] | None = None,
    chapter_label: str = "",
    logo_box_h: float = 1.78,
) -> Any:
    """Airy 2-column editorial content slide matching reference screenshot: open top inst+logo, center hairline, non-overlapping diagram & callout."""
    t = theme or PRESET_THEMES["lecture"]
    t_primary = t["primary"]
    t_dark = t["dark_heading"]
    t_tint = t["soft_tint"]
    pill_bg = t.get("pill_bg", t_tint)
    body_fg = t_dark if t.get("header_is_light") else TEXT_BODY

    slide = prs.slides.add_slide(blank_layout)
    _add_content_chrome(
        slide,
        logo_path,
        institution_name,
        department,
        accent_color=t_primary,
        theme=t,
        chapter_label=chapter_label,
        logo_box_h=logo_box_h,
    )

    valid_images = [Path(p) for p in (image_paths or []) if Path(p).exists()][:2]
    has_images = len(valid_images) > 0

    # Big bold slide title + Faculty | Preset + pill badge row (aligned cleanly away from top-right logo)
    title_pt = TITLE_PT_SLIDE if len(heading) <= 42 else 25
    _add_textbox(
        slide,
        0.65,
        0.92,
        9.95,
        0.64,
        heading,
        font_size=title_pt,
        bold=True,
        color=t_dark,
        font_name=FONT_HEADING,
        valign=MSO_ANCHOR.MIDDLE,
    )

    sub_text = subtitle_meta.strip()
    _add_textbox(
        slide,
        0.65,
        1.58,
        5.20,
        0.36,
        sub_text,
        font_size=15,
        bold=True,
        color=t.get("header_meta_fg", TEXT_MUTED),
        valign=MSO_ANCHOR.MIDDLE,
    )

    badge_txt = (pill_label or badge_label or t["label"]).upper()[:32]
    pill_x = 0.65 + min(4.90, max(2.60, len(sub_text) * 0.125 + 0.35))
    pill_w = min(4.80, max(2.05, len(badge_txt) * 0.11 + 0.50))
    _add_rect(slide, pill_x, 1.59, pill_w, 0.34, pill_bg, line_color=t.get("callout_border"), line_pt=0.75, rounded=True)
    _add_textbox(
        slide,
        pill_x + 0.08,
        1.60,
        pill_w - 0.16,
        0.32,
        badge_txt,
        font_size=11,
        bold=True,
        color=t_dark,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
    )

    has_callout = bool(callout_text.strip())
    callout_h = 0.90 if has_callout else 0.0
    callout_top = FOOTER_TOP - callout_h - 0.10
    body_top = 2.12
    body_bottom = (callout_top - 0.12) if has_callout else (FOOTER_TOP - 0.16)

    center_x = 6.32 if has_images else 6.66
    left_x = 0.65
    col_w = (center_x - left_x - 0.26) if has_images else 5.72
    right_x = (center_x + 0.26) if has_images else 6.98
    right_col_w = SLIDE_WIDTH_IN - MARGIN_X - right_x

    use_two_cols = has_images or len(bullets) >= 3
    if use_two_cols:
        _add_rect(slide, center_x, body_top, 0.015, body_bottom - body_top, RULE_SUBTLE)

    if has_images:
        _add_textbox(
            slide,
            left_x,
            body_top,
            col_w,
            0.36,
            "●  Core Concepts",
            font_size=18,
            bold=True,
            color=t_primary,
            font_name=FONT_HEADING,
        )
        lb = slide.shapes.add_textbox(
            Inches(left_x),
            Inches(body_top + 0.44),
            Inches(col_w),
            Inches(body_bottom - (body_top + 0.44)),
        )
        ltf = lb.text_frame
        ltf.word_wrap = True
        # Fit font size cleanly to available vertical budget above callout bar so bullets never overlap callout
        est_lines = sum(
            _estimate_lines(f"{(step_prefix + ' 1: ') if step_prefix else '•  '}{b}", chars_per_line=50)
            for b in bullets
        )
        if est_lines <= 6 and len(bullets) <= 3:
            b_pt, p_gap = BODY_PT_PRIMARY, 10
        elif est_lines <= 8:
            b_pt, p_gap = 15, 7
        else:
            b_pt, p_gap = 13.5, 5
        for idx_b, b_txt in enumerate(bullets):
            p = ltf.paragraphs[0] if idx_b == 0 else ltf.add_paragraph()
            p.space_after = Pt(p_gap)
            r = p.add_run()
            prefix = f"{step_prefix} {start_index + idx_b}: " if step_prefix else "•  "
            r.text = f"{prefix}{b_txt}"
            r.font.name = FONT_BODY
            r.font.size = Pt(b_pt)
            r.font.color.rgb = body_fg

        _add_textbox(
            slide,
            right_x,
            body_top,
            right_col_w,
            0.36,
            "●  Visual Diagram",
            font_size=18,
            bold=True,
            color=t_primary,
            font_name=FONT_HEADING,
        )

        diag_top = body_top + 0.42
        caption_h = 0.30
        avail_h = max(1.6, body_bottom - diag_top - caption_h - 0.06)
        num_imgs = len(valid_images)
        slot_gap = 0.16
        slot_w = (right_col_w - slot_gap * (num_imgs - 1)) / num_imgs

        for i_idx, img_path in enumerate(valid_images):
            slot_x = right_x + i_idx * (slot_w + slot_gap)
            fitted_w, fitted_h = _fit_image_box(img_path, slot_w, avail_h)
            img_x = slot_x + (slot_w - fitted_w) / 2
            img_y = diag_top + (avail_h - fitted_h) / 2
            slide.shapes.add_picture(
                str(img_path),
                Inches(img_x),
                Inches(img_y),
                width=Inches(fitted_w),
                height=Inches(fitted_h),
            )
            cap_y = min(img_y + fitted_h + 0.04, body_bottom - caption_h)
            _add_textbox(
                slide,
                slot_x,
                cap_y,
                slot_w,
                caption_h,
                _friendly_image_caption(img_path, i_idx + 1, heading),
                font_size=12,
                italic=True,
                color=TEXT_MUTED,
                align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE,
            )
    else:
        if use_two_cols:
            mid = (len(bullets) + 1) // 2
            col_specs = [
                (left_x, "●  Core Concepts", bullets[:mid], 0),
                (right_x, "●  Key Details & Application", bullets[mid:], mid),
            ]
        else:
            col_specs = [(left_x, "●  Core Concepts", bullets, 0)]

        for cx, c_title, c_bullets, base_offset in col_specs:
            cw = col_w if use_two_cols else (CONTENT_WIDTH - 0.10)
            _add_textbox(
                slide,
                cx,
                body_top,
                cw,
                0.36,
                c_title,
                font_size=18,
                bold=True,
                color=t_primary,
                font_name=FONT_HEADING,
            )
            tb = slide.shapes.add_textbox(Inches(cx), Inches(body_top + 0.46), Inches(cw), Inches(body_bottom - (body_top + 0.46)))
            tf = tb.text_frame
            tf.word_wrap = True
            for idx_b, b_txt in enumerate(c_bullets):
                p = tf.paragraphs[0] if idx_b == 0 else tf.add_paragraph()
                p.space_after = Pt(14)
                r = p.add_run()
                prefix = f"{step_prefix} {start_index + base_offset + idx_b}: " if step_prefix else "•  "
                r.text = f"{prefix}{b_txt}"
                r.font.name = FONT_BODY
                r.font.size = Pt(BODY_PT_PRIMARY)
                r.font.color.rgb = body_fg

    if has_callout:
        bar_left = 0.65
        bar_w = CONTENT_WIDTH - 0.10
        _add_rect(
            slide,
            bar_left,
            callout_top,
            bar_w,
            callout_h,
            t_tint,
            line_color=t.get("callout_border"),
            line_pt=0.9,
            rounded=True,
        )
        _add_rect(slide, bar_left, callout_top, 0.08, callout_h, t_primary)
        _add_textbox(
            slide,
            bar_left + 0.22,
            callout_top + 0.06,
            bar_w - 0.34,
            0.26,
            callout_title.upper(),
            font_size=11,
            bold=True,
            color=t_primary,
        )
        _add_textbox(
            slide,
            bar_left + 0.22,
            callout_top + 0.32,
            bar_w - 0.34,
            0.52,
            callout_text,
            font_size=14,
            bold=True,
            color=t_dark,
            valign=MSO_ANCHOR.MIDDLE,
        )

    _set_speaker_notes(slide, speaker_notes)
    return slide


def _render_revision_pair_slide(
    prs: Presentation,
    blank_layout: Any,
    logo_path: Path | None,
    institution_name: str,
    breadcrumb: str,
    pair: list[dict[str, Any]],
    pair_idx: int,
    total_pairs: int,
    theme: dict[str, Any] | None = None,
) -> Any:
    """Full-bleed 2-column Revision split (edge-to-edge #F8FAFC left & #F1F5F9 right, zero floating boxes)."""
    t = theme or PRESET_THEMES["revision"]
    t_primary = t["primary"]
    t_dark = t["dark_heading"]
    t_tint = t["soft_tint"]

    slide = prs.slides.add_slide(blank_layout)
    _add_content_chrome(slide, logo_path, institution_name, breadcrumb, accent_color=t_primary, theme=t)

    mid_x = SLIDE_WIDTH_IN / 2  # 6.6665
    if len(pair) == 2:
        _add_rect(slide, mid_x, ZONE_TOP, SLIDE_WIDTH_IN - mid_x, FOOTER_TOP - ZONE_TOP, t["panel_bg"])
        _add_rect(slide, mid_x, ZONE_TOP, 0.02, FOOTER_TOP - ZONE_TOP, RULE_SUBTLE)

    # Top title banner strip
    _add_textbox(
        slide,
        MARGIN_X,
        0.86,
        8.6,
        0.54,
        f"Rapid Revision Summary ({pair_idx + 1}/{total_pairs})",
        font_size=TITLE_PT_SLIDE,
        bold=True,
        color=t_dark,
        font_name=FONT_HEADING,
        valign=MSO_ANCHOR.MIDDLE,
    )
    _add_rect(slide, SLIDE_WIDTH_IN - MARGIN_X - 2.25, 0.96, 2.25, 0.36, t_tint, line_color=t_primary, rounded=True)
    _add_textbox(
        slide,
        SLIDE_WIDTH_IN - MARGIN_X - 2.20,
        0.98,
        2.15,
        0.32,
        t["label"],
        font_size=9,
        bold=True,
        color=t_dark,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
    )
    _add_rect(slide, MARGIN_X, 1.48, CONTENT_WIDTH, 0.018, RULE_SUBTLE)

    notes_parts = []
    for idx, item in enumerate(pair):
        sp = item["sp"]
        col_left = MARGIN_X if idx == 0 else (mid_x + 0.45)
        col_w = (mid_x - MARGIN_X - 0.35) if len(pair) == 2 else CONTENT_WIDTH

        _add_rect(slide, col_left, 1.66, 0.07, 0.46, t_primary)
        _add_textbox(
            slide,
            col_left + 0.18,
            1.64,
            col_w - 0.18,
            0.50,
            sp.get("slide_title") or sp.get("label", "Concept"),
            font_size=17,
            bold=True,
            color=t_dark,
            valign=MSO_ANCHOR.MIDDLE,
        )

        bullets = (sp.get("bullets") or [sp.get("label", "")])[:5]
        formula = (sp.get("formula_or_note") or "").strip()
        bullet_top = 2.26
        formula_h = 0.86 if formula else 0.0
        bullet_h = (FOOTER_TOP - 0.18 - formula_h - (0.14 if formula else 0.0)) - bullet_top

        tb = slide.shapes.add_textbox(Inches(col_left), Inches(bullet_top), Inches(col_w), Inches(bullet_h))
        tf = tb.text_frame
        tf.word_wrap = True
        b_pt = BODY_PT_COMPACT if len(bullets) <= 3 else 13
        for b_i, b_txt in enumerate(bullets):
            clipped, _ = _truncate_bullet(b_txt, 145)
            p = tf.paragraphs[0] if b_i == 0 else tf.add_paragraph()
            p.space_after = Pt(8)
            r = p.add_run()
            r.text = f"▪  {clipped}"
            r.font.name = FONT_BODY
            r.font.size = Pt(b_pt)
            r.font.color.rgb = t_dark if t.get("header_is_light") else TEXT_BODY

        if formula:
            fy = FOOTER_TOP - formula_h
            zone_x = 0.10 if idx == 0 else mid_x
            zone_bw = (mid_x - 0.10) if idx == 0 else (SLIDE_WIDTH_IN - mid_x)
            _add_rect(slide, zone_x, fy, zone_bw, formula_h, t_tint)
            _add_rect(slide, zone_x, fy, 0.07, formula_h, t_primary)
            _add_textbox(
                slide,
                col_left,
                fy + 0.08,
                col_w,
                formula_h - 0.16,
                formula,
                font_size=11,
                bold=True,
                color=t_dark,
                valign=MSO_ANCHOR.MIDDLE,
            )

        notes_parts.append(f"{sp.get('slide_title') or sp.get('label')}: {formula or '; '.join(bullets)}")

    _set_speaker_notes(slide, "\n\n".join(notes_parts))
    return slide


def _add_jump_button(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    label: str,
    target_slide: Any,
    fill_color: RGBColor,
    text_color: RGBColor,
    border_color: RGBColor | None = None,
    font_size: int = 9,
) -> Any:
    """Create a native rounded PowerPoint action button jumping directly to target_slide."""
    btn = _add_rect(
        slide,
        left,
        top,
        width,
        height,
        fill_color,
        line_color=border_color,
        line_pt=0.9 if border_color is not None else 0.0,
        rounded=True,
    )
    tf = btn.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = label
    r.font.name = FONT_HEADING
    r.font.size = Pt(font_size)
    r.font.bold = True
    r.font.color.rgb = text_color
    btn.click_action.target_slide = target_slide
    return btn


def compile_lecture_pptx(
    institution: dict[str, Any],
    course: dict[str, Any],
    selected_units: list[dict[str, Any]],
    lecture_title: str,
    instructor_name: str,
    lecture_date: str,
    logo_path: Path | None = None,
    deck_preset: str = "full_lecture",
    include_agenda: bool | None = None,
    include_unit_dividers: bool | None = None,
    include_summary: bool | None = None,
    include_details: bool = True,
    max_bullets_per_slide: int | None = None,
    custom_notes: str = "",
    custom_bullets: list[str] | None = None,
    include_slide_jumps: bool = False,
    crest_logo_path: Path | None = None,
) -> BytesIO:
    """Compile selected sub-points + optional custom bullets into a full-bleed executive 16:9 .pptx stream."""
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT
    blank_layout = prs.slide_layouts[6]

    remaining_logo_path = (
        crest_logo_path
        if (crest_logo_path and crest_logo_path.exists())
        else (DEFAULT_CREST_PATH if DEFAULT_CREST_PATH.exists() else logo_path)
    )
    remaining_logo_h = 1.44 if include_slide_jumps else 1.78

    diag = resolve_preset_diagnostics(deck_preset)
    preset = diag["normalized_preset"]
    theme = PRESET_THEMES[preset]
    t_primary = theme["primary"]
    t_dark = theme["dark_heading"]
    t_tint = theme["soft_tint"]
    preset_badges = {k: PRESET_THEMES[k]["label"] for k in ("lecture", "revision", "practical")}
    print(
        f"[SlideVault] Active preset: raw={diag['raw_preset']!r} -> normalized={preset!r} | "
        f"theme={diag['theme_name']!r} | cover_bg={diag['cover_background_hex']} | "
        f"content_bg={diag['content_background_hex']} | accent={diag['accent_hex']}",
        flush=True,
    )

    has_extracted_media = any(
        Path(p).exists()
        for unit in selected_units
        for p in (unit.get("chapter_image_paths") or [])
    ) or any(
        Path(p).exists()
        for unit in selected_units
        for t_obj in unit.get("topics", [])
        for sp_obj in t_obj.get("subpoints", [])
        for p in (sp_obj.get("image_paths") or [])
    )

    if preset == "revision":
        use_agenda = False if include_agenda is None else include_agenda
        use_dividers = has_extracted_media if include_unit_dividers is None else include_unit_dividers
        use_summary = True if include_summary is None else include_summary
        bullet_cap = max_bullets_per_slide or 4
    elif preset == "practical":
        use_agenda = False if include_agenda is None else include_agenda
        use_dividers = has_extracted_media if include_unit_dividers is None else include_unit_dividers
        use_summary = True if include_summary is None else include_summary
        bullet_cap = max_bullets_per_slide or 4
    else:
        use_agenda = False if include_agenda is None else include_agenda
        use_dividers = has_extracted_media if include_unit_dividers is None else include_unit_dividers
        use_summary = True if include_summary is None else include_summary
        bullet_cap = max_bullets_per_slide or 5

    inst_name = institution.get("name", "SlideVault Institution")
    department = course.get("department") or institution.get("department", "Academic Department")
    course_code = course.get("course_code") or course.get("code", "COURSE")
    course_title = course.get("title", "Course Title")
    semester = course.get("semester", "")
    faculty_name = (instructor_name or "").strip() or "Faculty Member"
    deck_title = (lecture_title or "").strip() or course_title

    cleaned_custom_bullets = [b.strip() for b in (custom_bullets or []) if b and b.strip()]

    all_subpoints: list[dict[str, Any]] = []
    topic_titles: list[str] = []
    for unit in selected_units:
        for topic in unit.get("topics", []):
            subpoints = topic.get("subpoints", [])
            if subpoints and topic.get("title"):
                topic_titles.append(topic["title"])
            for sp in subpoints:
                all_subpoints.append({"unit": unit, "topic": topic, "sp": sp})

    primary_topic_label = (
        topic_titles[0]
        if len(topic_titles) == 1
        else (f"{topic_titles[0]} (+{len(topic_titles) - 1} more)" if topic_titles else deck_title)
    )

    # ------------------------------------------------------------------
    # 1. Balanced 2-Zone Bright Hero Cover Slide (Zero Empty Vertical Gaps & Zero Truncation)
    # ------------------------------------------------------------------
    def _clean_cover_title(raw: str) -> str:
        s = re.sub(r"\s*Page\s*\|\s*\d+.*$", "", (raw or ""), flags=re.IGNORECASE).strip()
        return s or (raw or "").strip()

    title_slide = prs.slides.add_slide(blank_layout)
    today_display = (lecture_date or "").strip() or datetime.now().strftime("%d %B %Y")

    cover_bg = theme["cover_bg_solid"]
    cover_title_fg = theme["cover_title_fg"]
    cover_body_fg = theme["cover_body_fg"]
    cover_sub_fg = theme["cover_sub_fg"]
    cover_meta_accent = theme["cover_meta_accent"]
    pill_bg = theme.get("pill_bg", t_tint)

    _set_slide_bg(title_slide, cover_bg)
    # Slim top & bottom horizontal accent rules + left accent bar
    _add_rect(title_slide, 0, 0, SLIDE_WIDTH_IN, 0.08, t_primary)
    _add_rect(title_slide, 0, SLIDE_HEIGHT_IN - 0.08, SLIDE_WIDTH_IN, 0.08, t_primary)
    _add_rect(title_slide, 0, 0.08, 0.16, SLIDE_HEIGHT_IN - 0.16, theme.get("left_bar", t_dark))

    chapter_name = _clean_cover_title(
        (course_title or "").strip()
        or (selected_units[0].get("title", "Lecture Chapter") if selected_units else "Lecture Chapter")
    )
    unique_topics: list[str] = []
    for t_name in topic_titles:
        clean_t = _clean_cover_title(t_name)
        if clean_t and clean_t not in unique_topics:
            unique_topics.append(clean_t)

    subtopic_titles: list[str] = []
    for item in all_subpoints:
        cand_t = _clean_cover_title(item["sp"].get("slide_title") or item["sp"].get("label") or "")
        if cand_t and cand_t not in subtopic_titles:
            subtopic_titles.append(cand_t)

    raw_hero = _clean_cover_title(deck_title)
    hero_title = raw_hero
    if len(subtopic_titles) == 1 and raw_hero.lower() == chapter_name.lower():
        hero_title = subtopic_titles[0]

    # Zone Geometry: Left Hero (x=0.65..7.45) | Right Crest + Deck Overview Card (x=7.75..12.73)
    left_x = 0.65
    left_w = 6.80
    right_x = 7.75
    right_w = SLIDE_WIDTH_IN - MARGIN_X - right_x  # 4.98"
    bottom_limit = 6.32 if include_slide_jumps else 7.05

    # LEFT ZONE 1: Compact Mode Tag + Clean Inline Department Header (no oversized stretched button box)
    mode_tag = preset_badges[preset]
    tag_w = min(2.25, max(1.45, len(mode_tag) * 0.105 + 0.42))
    _add_rect(
        title_slide,
        left_x,
        0.34,
        tag_w,
        0.34,
        t_primary,
        rounded=True,
    )
    _add_textbox(
        title_slide,
        left_x + 0.06,
        0.35,
        tag_w - 0.12,
        0.32,
        mode_tag,
        font_size=10,
        bold=True,
        color=CARD_WHITE,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
    )
    header_sub = (
        f"{department.upper()}"
        if course_code.upper() in ("", "COURSE", "LECTURE", "DOC", "PDF")
        else f"{course_code.upper()}  •  {department.upper()}"
    )
    _add_textbox(
        title_slide,
        left_x + tag_w + 0.18,
        0.35,
        left_w - tag_w - 0.18,
        0.32,
        header_sub,
        font_size=11,
        bold=True,
        color=cover_sub_fg,
        valign=MSO_ANCHOR.MIDDLE,
    )

    # LEFT ZONE 2: Chapter Eyebrow + Bold Multi-line Hero Title + Subtitle
    _add_textbox(
        title_slide,
        left_x,
        0.84,
        left_w,
        0.30,
        f"CHAPTER: {chapter_name.upper()}",
        font_size=13,
        bold=True,
        color=cover_meta_accent,
        font_name=FONT_HEADING,
    )
    hero_pt = 40 if len(hero_title) <= 32 else (34 if len(hero_title) <= 56 else 28)
    _add_textbox(
        title_slide,
        left_x,
        1.20,
        left_w,
        1.56,
        hero_title,
        font_size=hero_pt,
        bold=True,
        color=cover_title_fg,
        font_name=FONT_HEADING,
        valign=MSO_ANCHOR.MIDDLE,
    )

    topic_count = len(subtopic_titles)
    subtitle_str = (
        f"{chapter_name}  •  {topic_count} Concept Slide{'s' if topic_count != 1 else ''}"
        + (f" + {len(cleaned_custom_bullets)} Custom Note(s)" if cleaned_custom_bullets else "")
    )
    _add_textbox(
        title_slide,
        left_x,
        2.80,
        left_w,
        0.54,
        subtitle_str,
        font_size=16,
        bold=True,
        color=cover_sub_fg,
        valign=MSO_ANCHOR.MIDDLE,
    )
    _add_rect(title_slide, left_x, 3.42, 3.00, 0.05, t_primary)

    # LEFT ZONE 3: Compact Faculty & Session Metadata Card (fills remaining left vertical span evenly)
    meta_top = 3.64
    meta_h = bottom_limit - meta_top
    _add_rect(
        title_slide,
        left_x,
        meta_top,
        left_w,
        meta_h,
        CARD_WHITE if preset != "revision" else theme["cover_card_bg"],
        line_color=theme["cover_card_border"],
        line_pt=1.0,
        rounded=True,
    )
    _add_rect(title_slide, left_x, meta_top, 0.09, meta_h, t_primary)
    _add_textbox(
        title_slide,
        left_x + 0.28,
        meta_top + 0.18,
        left_w - 0.48,
        0.28,
        f"PRESENTED BY  •  {inst_name.upper()}",
        font_size=12,
        bold=True,
        color=cover_meta_accent,
        font_name=FONT_HEADING,
    )
    _add_textbox(
        title_slide,
        left_x + 0.28,
        meta_top + 0.50,
        left_w - 0.48,
        0.54,
        faculty_name,
        font_size=26,
        bold=True,
        color=cover_title_fg,
        font_name=FONT_HEADING,
        valign=MSO_ANCHOR.MIDDLE,
    )
    _add_textbox(
        title_slide,
        left_x + 0.28,
        meta_top + 1.12,
        left_w - 0.48,
        0.36,
        f"Department: {department}",
        font_size=15,
        bold=True,
        color=cover_sub_fg,
    )
    has_real_course = course_code.upper() not in ("", "COURSE", "LECTURE", "DOC", "PDF")
    date_course_line = f"Date: {today_display}   |   Course: {course_code}" if has_real_course else f"Date: {today_display}"
    _add_textbox(
        title_slide,
        left_x + 0.28,
        meta_top + 1.50,
        left_w - 0.48,
        0.36,
        date_course_line,
        font_size=15,
        bold=True,
        color=t_primary,
    )

    # Clean inline session metadata lines inside Left Metadata Card (no button-like boxes)
    _add_rect(title_slide, left_x + 0.28, meta_top + 1.98, left_w - 0.56, 0.015, RULE_SUBTLE)
    session_summary = (
        f"Mode: {preset_badges[preset].title()}   •   "
        f"{max(1, len(unique_topics))} Topic(s)   •   "
        f"{max(1, len(subtopic_titles))} Subtopic(s)"
    )
    _add_textbox(
        title_slide,
        left_x + 0.28,
        meta_top + 2.10,
        left_w - 0.48,
        0.34,
        session_summary,
        font_size=13,
        bold=True,
        color=cover_sub_fg,
    )
    _add_textbox(
        title_slide,
        left_x + 0.28,
        meta_top + 2.46,
        left_w - 0.48,
        0.32,
        f"Focus Unit: {chapter_name}",
        font_size=12,
        italic=True,
        color=cover_meta_accent,
    )

    # RIGHT ZONE 1: Borderless Institutional Logo (wide banners span full right slot; compact seals pair with title)
    crest_box_h = 1.54
    logo_prepared = _prepare_transparent_logo(logo_path) if (logo_path and logo_path.exists()) else None
    is_wide_logo = bool(logo_prepared and logo_prepared[1] > logo_prepared[2] * 1.45)

    if is_wide_logo:
        _place_logo_seamless(
            title_slide,
            logo_path,
            right_x,
            0.22,
            right_w,
            crest_box_h,
        )
    else:
        crest_rect = _place_logo_seamless(
            title_slide,
            logo_path,
            right_x,
            0.24,
            1.65,
            crest_box_h,
            align_left=True,
        )
        inst_rx = (crest_rect[0] + crest_rect[2] + 0.20) if crest_rect else right_x
        inst_rw = (right_x + right_w) - inst_rx
        _add_textbox(
            title_slide,
            inst_rx,
            0.34,
            inst_rw,
            0.64,
            inst_name.upper(),
            font_size=14,
            bold=True,
            color=cover_title_fg,
            font_name=FONT_HEADING,
            valign=MSO_ANCHOR.MIDDLE,
        )
        _add_textbox(
            title_slide,
            inst_rx,
            1.02,
            inst_rw,
            0.52,
            department,
            font_size=12,
            color=cover_sub_fg,
        )

    # RIGHT ZONE 2: Deck Overview / Important Subpoints & Topics Card (richly populated, zero "..." truncation)
    ov_top = 1.90
    ov_h = bottom_limit - ov_top
    _add_rect(
        title_slide,
        right_x,
        ov_top,
        right_w,
        ov_h,
        theme["cover_card_bg"],
        line_color=theme["cover_card_border"],
        line_pt=1.0,
        rounded=True,
    )
    _add_rect(title_slide, right_x, ov_top, 0.08, ov_h, t_primary)
    _add_textbox(
        title_slide,
        right_x + 0.24,
        ov_top + 0.16,
        right_w - 0.38,
        0.34,
        "●  TOPICS & IMPORTANT SUBPOINTS TODAY",
        font_size=14,
        bold=True,
        color=cover_meta_accent,
        font_name=FONT_HEADING,
    )
    _add_rect(title_slide, right_x + 0.24, ov_top + 0.56, right_w - 0.42, 0.015, RULE_SUBTLE)

    overview_items: list[str] = []
    seen_overview: set[str] = set()

    def _push_overview_item(raw_txt: str, skip_truncated: bool = False) -> None:
        raw_s = (raw_txt or "").strip()
        if skip_truncated and raw_s.endswith(("...", "…")):
            return
        cleaned = re.sub(r"^\s*[•\-–—*]+\s*", "", raw_s)
        cleaned = re.sub(r"(\.\.\.|…)+\s*$", "", cleaned)
        cleaned = re.sub(r"\s+", " ", cleaned).strip()
        if not cleaned or len(cleaned) < 4:
            return
        k = cleaned.lower()
        if k not in seen_overview:
            seen_overview.add(k)
            overview_items.append(cleaned)

    for st_title in subtopic_titles:
        _push_overview_item(st_title)

    # Enrich the overview card with important bullet highlights so 1-2 topic selections never leave empty space
    if len(overview_items) < 6:
        per_sp_limit = 5 if len(all_subpoints) <= 2 else 2
        for entry in all_subpoints:
            sp_obj = entry["sp"]
            for b_txt in (sp_obj.get("bullets") or [])[:per_sp_limit]:
                _push_overview_item(str(b_txt), skip_truncated=True)
                if len(overview_items) >= 6:
                    break
            if len(overview_items) >= 6:
                break

    if len(overview_items) < 4 and cleaned_custom_bullets:
        for cb in cleaned_custom_bullets:
            _push_overview_item(cb, skip_truncated=True)
            if len(overview_items) >= 6:
                break

    if not overview_items:
        _push_overview_item(hero_title)

    max_items_fit = 6 if ov_h >= 4.4 else 5
    shown_items = overview_items[:max_items_fit]
    total_chars = sum(len(it) for it in shown_items)
    list_pt = 15 if (len(shown_items) <= 3 and total_chars <= 180) else (
        13 if (len(shown_items) <= 5 and total_chars <= 310) else 11.5
    )
    ov_box = title_slide.shapes.add_textbox(
        Inches(right_x + 0.24),
        Inches(ov_top + 0.68),
        Inches(right_w - 0.40),
        Inches(ov_h - 1.16),
    )
    ov_tf = ov_box.text_frame
    ov_tf.word_wrap = True
    for o_idx, o_txt in enumerate(shown_items):
        p = ov_tf.paragraphs[0] if o_idx == 0 else ov_tf.add_paragraph()
        p.space_after = Pt(8 if len(shown_items) <= 4 else 5)
        r = p.add_run()
        r.text = f"{o_idx + 1}.  {o_txt}"
        r.font.name = FONT_BODY
        r.font.size = Pt(list_pt)
        r.font.color.rgb = cover_body_fg

    footer_tag_txt = (
        f"+ {len(overview_items) - max_items_fit} more subtopic(s) covered  •  {chapter_name}"
        if len(overview_items) > max_items_fit
        else f"Chapter: {chapter_name}"
    )
    _add_textbox(
        title_slide,
        right_x + 0.24,
        ov_top + ov_h - 0.40,
        right_w - 0.40,
        0.30,
        footer_tag_txt,
        font_size=11,
        italic=True,
        color=cover_sub_fg,
    )

    _set_speaker_notes(
        title_slide,
        f"Cover Intro ({preset_badges[preset]})\n"
        f"Chapter: {chapter_name}\n"
        f"Topic: {hero_title}\n"
        f"Professor: {faculty_name}\n"
        f"Date: {today_display}\n"
        f"Topics & Subtopics Today: {'; '.join(overview_items)}",
    )

    footer_slides: list[tuple[Any, str, bool]] = []

    # ------------------------------------------------------------------
    # 2. Agenda Slide (full_lecture only — clean edge-to-edge rows)
    # ------------------------------------------------------------------
    if use_agenda and all_subpoints:
        agenda_chunks = _chunk_list(all_subpoints, 6)
        for chunk_idx, chunk in enumerate(agenda_chunks):
            slide = prs.slides.add_slide(blank_layout)
            _add_content_chrome(
                slide,
                remaining_logo_path,
                inst_name,
                department,
                accent_color=t_primary,
                theme=theme,
                chapter_label=chapter_name,
                logo_box_h=1.40,
            )

            title_suffix = f" ({chunk_idx + 1}/{len(agenda_chunks)})" if len(agenda_chunks) > 1 else ""
            _add_textbox(
                slide,
                0.65,
                1.02,
                9.95,
                0.56,
                f"Lecture Agenda & Covered Concepts{title_suffix}",
                font_size=TITLE_PT_SLIDE,
                bold=True,
                color=t_dark,
                font_name=FONT_HEADING,
                valign=MSO_ANCHOR.MIDDLE,
            )
            _add_rect(slide, MARGIN_X, 1.50, CONTENT_WIDTH, 0.018, RULE_SUBTLE)

            start_num = chunk_idx * 6 + 1
            notes_lines = [f"Lecture Agenda ({chunk_idx + 1}/{len(agenda_chunks)}):"]
            for idx, item in enumerate(chunk):
                unit = item["unit"]
                topic = item["topic"]
                sp = item["sp"]
                y = 1.66 + idx * 0.86
                if idx > 0:
                    _add_rect(slide, MARGIN_X, y - 0.06, CONTENT_WIDTH, 0.012, RULE_HAIRLINE)
                _add_rect(slide, MARGIN_X, y + 0.14, 0.44, 0.44, t_primary, rounded=True)
                _add_textbox(
                    slide,
                    MARGIN_X,
                    y + 0.15,
                    0.44,
                    0.42,
                    f"{start_num + idx:02d}",
                    font_size=12,
                    bold=True,
                    color=CARD_WHITE,
                    align=PP_ALIGN.CENTER,
                    valign=MSO_ANCHOR.MIDDLE,
                )
                slide_t = sp.get("slide_title") or sp.get("label", "Slide")
                _add_textbox(slide, MARGIN_X + 0.62, y + 0.06, 8.9, 0.34, slide_t, font_size=16, bold=True, color=t_dark)
                _add_textbox(
                    slide,
                    MARGIN_X + 0.62,
                    y + 0.40,
                    8.9,
                    0.26,
                    f"Unit {unit.get('unit_number', '')}: {topic.get('title', '')}",
                    font_size=11,
                    color=TEXT_MUTED,
                )
                _add_rect(
                    slide,
                    SLIDE_WIDTH_IN - MARGIN_X - 2.25,
                    y + 0.18,
                    2.25,
                    0.36,
                    t_tint,
                    line_color=t_primary,
                    rounded=True,
                )
                _add_textbox(
                    slide,
                    SLIDE_WIDTH_IN - MARGIN_X - 2.20,
                    y + 0.20,
                    2.15,
                    0.32,
                    sp.get("label", "Concept"),
                    font_size=10,
                    bold=True,
                    color=t_dark,
                    align=PP_ALIGN.CENTER,
                    valign=MSO_ANCHOR.MIDDLE,
                )
                notes_lines.append(f"{start_num + idx}. {slide_t}")

            _set_speaker_notes(slide, "\n".join(notes_lines))
            footer_slides.append((slide, primary_topic_label, False))

    # ------------------------------------------------------------------
    # 3. Shared Content Pipeline Across All Modes (Mode-Specific Accents & Density)
    # ------------------------------------------------------------------
    for unit in selected_units:
        topics = unit.get("topics", [])
        if not topics:
            continue
        unit_num = unit.get("unit_number", 1)
        unit_title = unit.get("title", "Unit")

        if use_dividers:
            # Slide 2: Chapter Overview / Section Opener placing extracted chapter/section images in media slot (never on Slide 1)
            section_imgs: list[Path] = []
            for t_obj in topics:
                for sp_obj in t_obj.get("subpoints", []):
                    for p_raw in sp_obj.get("image_paths", []) or []:
                        p_obj = Path(p_raw)
                        if p_obj.exists() and p_obj not in section_imgs:
                            section_imgs.append(p_obj)
                        if len(section_imgs) >= 2:
                            break
                    if len(section_imgs) >= 2:
                        break
                if len(section_imgs) >= 2:
                    break
            if not section_imgs:
                for p_raw in unit.get("chapter_image_paths", []) or []:
                    p_obj = Path(p_raw)
                    if p_obj.exists() and p_obj not in section_imgs:
                        section_imgs.append(p_obj)
                    if len(section_imgs) >= 2:
                        break

            opener_bullets: list[str] = []
            seen_op: set[str] = set()
            for t_obj in topics[:4]:
                t_lbl = _clean_heading_text(t_obj.get("title", "Topic"))
                if t_lbl and t_lbl.lower() not in seen_op:
                    seen_op.add(t_lbl.lower())
                    opener_bullets.append(t_lbl)
            if len(opener_bullets) < 4:
                for t_obj in topics:
                    for sp_obj in t_obj.get("subpoints", []):
                        sp_lbl = _clean_heading_text(sp_obj.get("slide_title") or sp_obj.get("label") or "")
                        if sp_lbl and sp_lbl.lower() not in seen_op:
                            seen_op.add(sp_lbl.lower())
                            opener_bullets.append(sp_lbl)
                        if len(opener_bullets) >= 4:
                            break
                    if len(opener_bullets) >= 4:
                        break
            if len(opener_bullets) < 4:
                for t_obj in topics:
                    for sp_obj in t_obj.get("subpoints", []):
                        for b_raw in (sp_obj.get("bullets") or []):
                            b_clean = _clean_heading_text(str(b_raw)).strip()
                            if (
                                len(b_clean) >= 16
                                and not b_clean.endswith(("...", "…"))
                                and b_clean.lower() not in seen_op
                            ):
                                seen_op.add(b_clean.lower())
                                opener_bullets.append(b_clean)
                            if len(opener_bullets) >= 4:
                                break
                        if len(opener_bullets) >= 4:
                            break
                    if len(opener_bullets) >= 4:
                        break

            div_slide = _render_bullet_card_slide(
                prs=prs,
                blank_layout=blank_layout,
                logo_path=remaining_logo_path,
                institution_name=inst_name,
                department=department,
                subtitle_meta=f"{faculty_name}  |  Chapter Overview",
                pill_label=f"UNIT {unit_num} • CHAPTER OVERVIEW",
                heading=_clean_heading_text(unit_title) or chapter_name,
                badge_label=f"Unit {unit_num}",
                bullets=opener_bullets or [chapter_name],
                start_index=1,
                callout_title="Chapter Continuity",
                callout_text=f"Chapter: {chapter_name}  •  {len(topics)} Topic(s) Covered",
                speaker_notes=f"Chapter Overview — Unit {unit_num}: {unit_title}",
                image_paths=section_imgs if section_imgs else None,
                theme=theme,
                chapter_label=chapter_name,
                logo_box_h=remaining_logo_h,
            )
            footer_slides.append((div_slide, chapter_name, False))

        for topic in topics:
            topic_title = _clean_heading_text(topic.get("title", "Topic"))
            objective = (topic.get("learning_objective") or "").strip()

            for sp in topic.get("subpoints", []):
                raw_bullets = sp.get("bullets") or ([sp["text"]] if sp.get("text") else [])
                formula_or_note = re.sub(
                    r"^\s*Key Takeaway:\s*",
                    "",
                    (sp.get("formula_or_note") or "").strip(),
                    flags=re.IGNORECASE,
                ).strip()
                show_callout = bool(formula_or_note) and include_details
                slide_heading = _clean_heading_text((sp.get("slide_title") or sp.get("label") or topic_title).strip())
                sp_label = _clean_heading_text((sp.get("label") or "").strip())
                sp_images = [Path(p) for p in sp.get("image_paths", []) if Path(p).exists()]

                has_real_cc = course_code.upper() not in ("", "COURSE", "LECTURE", "DOC", "PDF")
                per_slide_cap = min(bullet_cap, 4)
                bullet_pages, was_truncated = _paginate_bullets(
                    raw_bullets,
                    max_bullets_per_slide=per_slide_cap,
                    has_callout=show_callout,
                    chars_per_line=52 if sp_images else CHARS_PER_LINE,
                )

                note_parts = [f"Topic: {topic_title} ({preset_badges[preset]})"]
                if objective:
                    note_parts.append(f"Learning Objective: {objective}")
                if formula_or_note:
                    note_parts.append(f"Formula / Reference Note: {formula_or_note}")
                if was_truncated:
                    note_parts.append("Full Bullet Reference:\n" + "\n".join(f"- {b}" for b in raw_bullets))
                full_speaker_note = "\n\n".join(note_parts)

                step_tag = "Step" if preset == "practical" else ("Recall" if preset == "revision" else "")
                callout_lbl = (
                    "Formula / Reference"
                    if ("=" in formula_or_note and preset != "practical")
                    else theme["callout_heading"]
                )
                pill_lbl = (
                    f"{preset_badges[preset]} • {course_code.upper()}"
                    if has_real_cc
                    else preset_badges[preset]
                )

                running_idx = 1
                for page_idx, b_chunk in enumerate(bullet_pages):
                    is_last_page = page_idx == len(bullet_pages) - 1
                    heading = slide_heading
                    if len(bullet_pages) > 1:
                        heading += f" (cont. {page_idx + 1}/{len(bullet_pages)})"

                    slide = _render_bullet_card_slide(
                        prs=prs,
                        blank_layout=blank_layout,
                        logo_path=remaining_logo_path,
                        institution_name=inst_name,
                        department=department,
                        subtitle_meta=f"{faculty_name}  |  {preset_badges[preset].title()}",
                        pill_label=pill_lbl,
                        heading=heading,
                        badge_label=sp_label,
                        bullets=b_chunk,
                        start_index=running_idx,
                        callout_title=callout_lbl,
                        callout_text=formula_or_note if (show_callout and is_last_page) else "",
                        speaker_notes=full_speaker_note,
                        image_paths=sp_images if page_idx == 0 else None,
                        step_prefix=step_tag,
                        theme=theme,
                        chapter_label=chapter_name,
                        logo_box_h=remaining_logo_h,
                    )
                    running_idx += len(b_chunk)
                    footer_slides.append((slide, topic_title, False))

    # ------------------------------------------------------------------
    # 4. Optional Custom Bullets Slides
    # ------------------------------------------------------------------
    if cleaned_custom_bullets:
        custom_callout = (custom_notes or "").strip()
        custom_pages, _ = _paginate_bullets(
            cleaned_custom_bullets,
            max_bullets_per_slide=bullet_cap,
            has_callout=bool(custom_callout),
        )
        custom_note_text = "Faculty Custom Points Reference:\n" + "\n".join(f"- {b}" for b in cleaned_custom_bullets)
        if custom_callout:
            custom_note_text += f"\n\nAdditional Note: {custom_callout}"

        running_idx = 1
        for page_idx, b_chunk in enumerate(custom_pages):
            is_last_page = page_idx == len(custom_pages) - 1
            heading = "Instructor Additional Notes & Custom Points"
            if len(custom_pages) > 1:
                heading += f" (cont. {page_idx + 1}/{len(custom_pages)})"
            slide = _render_bullet_card_slide(
                prs=prs,
                blank_layout=blank_layout,
                logo_path=remaining_logo_path,
                institution_name=inst_name,
                department=department,
                subtitle_meta=f"{faculty_name}  |  {preset_badges[preset].title()}",
                pill_label=f"{preset.upper()} • FACULTY NOTES",
                heading=heading,
                badge_label="Custom Notes",
                bullets=b_chunk,
                start_index=running_idx,
                callout_title="Faculty Reference Note",
                callout_text=custom_callout if is_last_page else "",
                speaker_notes=custom_note_text,
                step_prefix="STEP" if preset == "practical" else "",
                theme=theme,
                chapter_label=chapter_name,
                logo_box_h=remaining_logo_h,
            )
            running_idx += len(b_chunk)
            footer_slides.append((slide, primary_topic_label, False))

    # ------------------------------------------------------------------
    # 5. Full-Bleed Preset-Specific Closing Slide (2-column edge-to-edge split)
    # ------------------------------------------------------------------
    if use_summary:
        sum_slide = prs.slides.add_slide(blank_layout)
        closing_bc = {
            "lecture": "Lecture Summary & Q&A",
            "revision": "Rapid-Recall Formula Sheet",
            "practical": "Hands-On Lab Steps & Checklist",
        }[preset]
        closing_heading = {
            "lecture": "Key Takeaways & Discussion",
            "revision": "Exam Rapid-Recall & Formula Sheet",
            "practical": "Hands-On Lab Execution Checklist",
        }[preset]
        left_card_title = {
            "lecture": "Concepts Covered in This Session",
            "revision": "Key Equations & Memory Anchors",
            "practical": "Lab Milestones to Verify",
        }[preset]

        _add_content_chrome(
            sum_slide,
            remaining_logo_path,
            inst_name,
            department,
            accent_color=t_primary,
            theme=theme,
            chapter_label=chapter_name,
            logo_box_h=remaining_logo_h,
        )

        _add_textbox(
            sum_slide,
            0.65,
            0.94,
            9.95,
            0.64,
            closing_heading,
            font_size=TITLE_PT_SLIDE,
            bold=True,
            color=t_dark,
            font_name=FONT_HEADING,
            valign=MSO_ANCHOR.MIDDLE,
        )
        _add_textbox(
            sum_slide,
            0.65,
            1.58,
            5.40,
            0.36,
            f"{faculty_name}  |  {closing_bc}",
            font_size=15,
            bold=True,
            color=theme.get("header_meta_fg", TEXT_MUTED),
            valign=MSO_ANCHOR.MIDDLE,
        )
        _add_rect(sum_slide, 6.66, 2.22, 0.015, FOOTER_TOP - 2.40, RULE_SUBTLE)

        _add_textbox(
            sum_slide,
            0.65,
            2.22,
            5.72,
            0.36,
            f"●  {left_card_title}",
            font_size=18,
            bold=True,
            color=t_primary,
            font_name=FONT_HEADING,
        )

        topic_box = sum_slide.shapes.add_textbox(Inches(0.65), Inches(2.68), Inches(5.72), Inches(4.10))
        tf = topic_box.text_frame
        tf.word_wrap = True
        for idx, item in enumerate(all_subpoints[:6]):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.space_after = Pt(12)
            r = p.add_run()
            sp = item["sp"]
            sp_lbl_clean = _clean_heading_text(sp.get("slide_title") or sp.get("label") or "")
            sp_note_clean = re.sub(
                r"^\s*Key Takeaway:\s*",
                "",
                (sp.get("formula_or_note") or "").strip(),
                flags=re.IGNORECASE,
            ).strip()
            if preset == "revision" and sp_note_clean:
                r.text = f"◆  {sp_lbl_clean}: {sp_note_clean}"
            elif preset == "practical":
                r.text = f"[ ]  Step {idx + 1}: {sp_lbl_clean}"
            else:
                r.text = f"•  {sp_lbl_clean}"
            r.font.name = FONT_BODY
            r.font.size = Pt(BODY_PT_COMPACT)
            r.font.color.rgb = t_dark if theme.get("header_is_light") else TEXT_BODY

        _add_rect(
            sum_slide,
            6.98,
            2.22,
            5.75,
            4.55,
            t_tint,
            line_color=theme.get("callout_border"),
            line_pt=0.9,
            rounded=True,
        )
        _add_rect(sum_slide, 6.98, 2.22, 0.08, 4.55, t_primary)
        _add_textbox(
            sum_slide,
            7.22,
            2.38,
            5.30,
            0.38,
            "●  " + ("Lab Submission & Notes" if preset == "practical" else "Faculty Notes & Next Steps"),
            font_size=18,
            bold=True,
            color=t_primary,
        )
        default_closing = {
            "lecture": (
                "• Review today's selected concepts and derivations.\n"
                "• Attempt tutorial problems before next session.\n"
                "• Office hours & Q&A available after lecture."
            ),
            "revision": (
                "• Drill every highlighted formula on this sheet.\n"
                "• Compare trade-offs & edge cases across units.\n"
                "• Solve past-paper questions under timed conditions."
            ),
            "practical": (
                "• Complete each checklist step in your local IDE.\n"
                "• Verify outputs against sample test cases.\n"
                "• Submit code + screenshots before lab deadline."
            ),
        }[preset]
        notes_text = (custom_notes or "").strip() or default_closing
        _add_textbox(
            sum_slide,
            7.22,
            2.90,
            5.30,
            3.70,
            notes_text,
            font_size=BODY_PT_COMPACT,
            color=t_dark,
        )
        _set_speaker_notes(
            sum_slide,
            f"{closing_heading}\nPreset: {preset_badges[preset]}\nNotes: {notes_text}",
        )
        footer_slides.append((sum_slide, _clean_heading_text(primary_topic_label), False))

    # Slim editorial footer across every content & closing slide
    total_slides = len(prs.slides)
    for idx, slide in enumerate(prs.slides, start=1):
        for target_slide, slide_topic, is_dark in footer_slides:
            if slide is target_slide:
                _add_locked_footer(
                    slide=slide,
                    slide_num=idx,
                    total_slides=total_slides,
                    department=department,
                    course_code=course_code,
                    topic_label=slide_topic,
                    faculty_name=faculty_name,
                    lecture_date=today_display,
                    dark_bg=is_dark,
                    num_color=t_dark,
                    theme=theme,
                )
                break

    # Optional native slide-jump action buttons (enabled only when user selects interactive PPTX option)
    if include_slide_jumps and total_slides >= 1:
        cover_s = prs.slides[0]
        first_content_s = prs.slides[1] if total_slides > 1 else cover_s
        last_s = prs.slides[-1]

        # Cover Slide: 3 compact bottom jump buttons below the 2 balanced zones
        btn_y = bottom_limit + 0.16
        _add_jump_button(
            cover_s, 0.65, btn_y, 2.35, 0.42, "Topics & Concepts  ->", first_content_s,
            CARD_WHITE, t_dark, border_color=t_primary, font_size=10,
        )
        _add_jump_button(
            cover_s, 3.18, btn_y, 2.35, 0.42, "Key Takeaways  ->", last_s,
            CARD_WHITE, t_dark, border_color=t_primary, font_size=10,
        )
        _add_jump_button(
            cover_s, 5.71, btn_y, 2.45, 0.42, "Start Lecture  ->", first_content_s,
            t_primary, CARD_WHITE, border_color=t_primary, font_size=10,
        )

        # Content & Closing Slides: compact navigation jump bar in the clear right header-pill row (y=1.61")
        for s_idx in range(1, total_slides):
            cur_s = prs.slides[s_idx]
            prev_s = prs.slides[s_idx - 1]
            if s_idx < total_slides - 1:
                next_s = prs.slides[s_idx + 1]
                _add_jump_button(cur_s, 8.48, 1.61, 0.96, 0.30, "Cover", cover_s, CARD_WHITE, t_dark, border_color=RULE_SUBTLE)
                _add_jump_button(cur_s, 9.52, 1.61, 0.98, 0.30, "< Prev", prev_s, CARD_WHITE, t_dark, border_color=RULE_SUBTLE)
                _add_jump_button(cur_s, 10.58, 1.61, 1.00, 0.30, "Next >", next_s, t_primary, CARD_WHITE, border_color=t_primary)
                _add_jump_button(cur_s, 11.66, 1.61, 1.07, 0.30, "Summary", last_s, t_tint, t_dark, border_color=t_primary)
            else:
                _add_jump_button(cur_s, 10.30, 1.61, 1.15, 0.30, "<- Cover", cover_s, CARD_WHITE, t_dark, border_color=RULE_SUBTLE)
                _add_jump_button(cur_s, 11.53, 1.61, 1.20, 0.30, "< Prev Slide", prev_s, t_primary, CARD_WHITE, border_color=t_primary)

    output = BytesIO()
    prs.save(output)
    output.seek(0)
    return output


def compile_topic_pptx(
    selected_topic: dict[str, Any],
    faculty_name: str,
    selected_subpoints: list[dict[str, Any]],
    custom_bullets: list[str] | None = None,
    deck_preset: str = "full_lecture",
    course_code: str = "COURSE",
    course_title: str = "",
    department: str = "Academic Department",
    semester: str = "",
    institution_name: str = "SlideVault Institution",
    lecture_date: str = "",
    logo_path: Path | None = None,
    custom_notes: str = "",
    include_slide_jumps: bool = False,
) -> BytesIO:
    """Convenience entry point accepting a single topic, faculty name, selected sub-points, custom bullets, and deck_preset."""
    topic_title = selected_topic.get("title", "Selected Topic")
    course = {
        "course_code": course_code,
        "title": course_title or topic_title,
        "department": department,
        "semester": semester,
    }
    unit = {
        "unit_number": 1,
        "title": topic_title,
        "topics": [
            {
                "id": selected_topic.get("id", "topic-1"),
                "title": topic_title,
                "learning_objective": selected_topic.get("learning_objective", ""),
                "subpoints": selected_subpoints,
            }
        ],
    }
    return compile_lecture_pptx(
        institution={"name": institution_name, "department": department},
        course=course,
        selected_units=[unit],
        lecture_title=topic_title,
        instructor_name=faculty_name,
        lecture_date=lecture_date,
        logo_path=logo_path,
        deck_preset=deck_preset,
        custom_notes=custom_notes,
        custom_bullets=custom_bullets,
        include_slide_jumps=include_slide_jumps,
    )
