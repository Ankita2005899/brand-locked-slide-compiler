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

TITLE_PT_COVER = 34
TITLE_PT_SECTION = 32
TITLE_PT_SLIDE = 28
BODY_PT_PRIMARY = 16
BODY_PT_COMPACT = 15
FOOTER_PT = 11

CHARS_PER_LINE = 84
MAX_BULLET_CHARS = 240
MAX_LINES_WITH_CALLOUT = 12
MAX_LINES_NO_CALLOUT = 15


def _rgb_hex(c: RGBColor) -> str:
    return f"#{str(c)}"


PRESET_THEMES: dict[str, dict[str, Any]] = {
    "lecture": {
        "label": "FULL LECTURE",
        "theme_name": "Executive Navy Lecture",
        "cover_is_light": False,
        "header_is_light": False,
        "primary": RGBColor(29, 78, 216),             # #1D4ED8
        "dark_heading": RGBColor(15, 41, 74),         # #0F294A
        "soft_tint": RGBColor(239, 246, 255),         # #EFF6FF
        "canvas_bg": RGBColor(248, 250, 252),         # #F8FAFC
        "panel_bg": RGBColor(241, 245, 249),          # #F1F5F9
        "header_bg": RGBColor(15, 41, 74),            # #0F294A
        "header_title_fg": RGBColor(255, 255, 255),
        "header_meta_fg": RGBColor(167, 243, 208),
        "callout_border": None,
        "cover_grad_start": RGBColor(11, 31, 58),     # #0B1F3A
        "cover_grad_end": RGBColor(30, 58, 138),      # #1E3A8A
        "cover_bg_solid": RGBColor(11, 31, 58),
        "cover_card_bg": RGBColor(15, 38, 72),        # #0F2648
        "cover_card_border": RGBColor(59, 130, 246),  # #3B82F6
        "cover_bar_bg": RGBColor(8, 23, 46),          # #08172E
        "cover_bar_rule": RGBColor(16, 185, 129),     # #10B981
        "cover_title_fg": RGBColor(255, 255, 255),
        "cover_body_fg": RGBColor(255, 255, 255),
        "cover_sub_fg": RGBColor(203, 213, 225),      # #CBD5E1
        "cover_meta_accent": RGBColor(167, 243, 208), # #A7F3D0
        "cover_bar_fg": RGBColor(255, 255, 255),
        "cover_bar_sub_fg": RGBColor(203, 213, 225),
        "cover_card_heading": "POINTS WE WILL LEARN IN THIS PRESENTATION",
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
        "header_bg": RGBColor(255, 255, 255),         # #FFFFFF pure white header
        "header_title_fg": RGBColor(15, 23, 42),      # #0F172A
        "header_meta_fg": RGBColor(180, 83, 9),       # #B45309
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
        "cover_is_light": False,
        "header_is_light": False,
        "primary": RGBColor(15, 118, 110),            # #0F766E cool teal accent
        "dark_heading": RGBColor(19, 78, 74),         # #134E4A deep teal heading
        "soft_tint": RGBColor(240, 253, 244),         # #F0FDF4 soft mint tint
        "canvas_bg": RGBColor(240, 253, 250),         # #F0FDFA soft slate-teal editorial canvas
        "panel_bg": RGBColor(230, 250, 245),          # #E6FAF5 cool teal panel
        "header_bg": RGBColor(19, 78, 74),            # #134E4A
        "header_title_fg": RGBColor(255, 255, 255),
        "header_meta_fg": RGBColor(153, 246, 228),    # #99F6E4
        "callout_border": RGBColor(15, 118, 110),     # #0F766E subtle teal callout border
        "cover_grad_start": RGBColor(11, 59, 56),     # #0B3B38
        "cover_grad_end": RGBColor(15, 118, 110),     # #0F766E
        "cover_bg_solid": RGBColor(11, 59, 56),
        "cover_card_bg": RGBColor(13, 71, 67),        # #0D4743
        "cover_card_border": RGBColor(45, 212, 191),  # #2DD4BF
        "cover_bar_bg": RGBColor(8, 42, 40),          # #082A28
        "cover_bar_rule": RGBColor(20, 184, 166),     # #14B8A6
        "cover_title_fg": RGBColor(255, 255, 255),
        "cover_body_fg": RGBColor(255, 255, 255),
        "cover_sub_fg": RGBColor(204, 251, 241),      # #CCFBF1
        "cover_meta_accent": RGBColor(153, 246, 228), # #99F6E4
        "cover_bar_fg": RGBColor(255, 255, 255),
        "cover_bar_sub_fg": RGBColor(204, 251, 241),
        "cover_card_heading": "HANDS-ON LAB BRIEFING & OBJECTIVES",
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
    """Strip exterior white/light box padding from logo via edge floodfill and return tight RGBA PNG stream."""
    try:
        mtime_ns = logo_path.stat().st_mtime_ns
        key = (str(logo_path.resolve()), mtime_ns)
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

            def is_outer_white(x: int, y: int) -> bool:
                r, g, b, a = px[x, y]
                if a <= 15:
                    return True
                return r >= 235 and g >= 235 and b >= 235 and max(r, g, b) - min(r, g, b) <= 18

            visited = [[False] * w for _ in range(h)]
            q: deque[tuple[int, int]] = deque()
            for x in range(w):
                for y in (0, h - 1):
                    if not visited[y][x] and is_outer_white(x, y):
                        visited[y][x] = True
                        q.append((x, y))
            for y in range(h):
                for x in (0, w - 1):
                    if not visited[y][x] and is_outer_white(x, y):
                        visited[y][x] = True
                        q.append((x, y))

            while q:
                cx, cy = q.popleft()
                r, g, b, _ = px[cx, cy]
                px[cx, cy] = (r, g, b, 0)
                for nx, ny in ((cx - 1, cy), (cx + 1, cy), (cx, cy - 1), (cx, cy + 1)):
                    if 0 <= nx < w and 0 <= ny < h and not visited[ny][nx] and is_outer_white(nx, ny):
                        visited[ny][nx] = True
                        q.append((nx, ny))

            # Anti-aliased 1px edge feathering on neutral light border pixels next to transparent background
            for y in range(h):
                for x in range(w):
                    if visited[y][x]:
                        continue
                    r, g, b, a = px[x, y]
                    if a == 0:
                        continue
                    lum = (r + g + b) // 3
                    if lum >= 185 and max(r, g, b) - min(r, g, b) <= 28:
                        touches_bg = any(
                            0 <= nx < w and 0 <= ny < h and visited[ny][nx]
                            for nx, ny in ((x - 1, y), (x + 1, y), (x, y - 1), (x, y + 1))
                        )
                        if touches_bg:
                            feathered_alpha = max(0, min(255, int((255 - lum) * 3.2)))
                            px[x, y] = (r, g, b, feathered_alpha)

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
) -> None:
    """Place college_logo.png seamlessly with outer white box/border stripped and aspect ratio preserved."""
    if not logo_path or not logo_path.exists():
        return
    prepared = _prepare_transparent_logo(logo_path)
    if prepared is not None:
        stream, pw, ph = prepared
        ratio = min(box_width / max(1, pw), box_height / max(1, ph))
        w, h = pw * ratio, ph * ratio
        x = box_left if align_left else (box_left + box_width - w if align_right else box_left + (box_width - w) / 2)
        y = box_top + (box_height - h) / 2
        slide.shapes.add_picture(stream, Inches(x), Inches(y), width=Inches(w), height=Inches(h))
        return
    w, h = _fit_image_box(logo_path, box_width, box_height)
    x = box_left if align_left else (box_left + box_width - w if align_right else box_left + (box_width - w) / 2)
    y = box_top + (box_height - h) / 2
    slide.shapes.add_picture(str(logo_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))


def _set_slide_bg(slide: Any, color: RGBColor) -> None:
    """Explicitly set native slide.background fill color so no slide inherits stale master white/tint."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _add_content_chrome(
    slide: Any,
    logo_path: Path | None,
    institution_name: str,
    breadcrumb: str,
    accent_color: RGBColor = ROYAL_BLUE,
    theme: dict[str, Any] | None = None,
) -> None:
    """Mode-aware slide background + canvas rect, clean header bar, borderless logo, and left vertical accent stripe."""
    t = theme or PRESET_THEMES["lecture"]
    canvas_bg = t["canvas_bg"]
    header_bg = t["header_bg"]
    line_accent = t["primary"]
    header_title_fg = t["header_title_fg"]
    header_meta_fg = t["header_meta_fg"]

    _set_slide_bg(slide, canvas_bg)
    _add_rect(slide, 0, 0, SLIDE_WIDTH_IN, SLIDE_HEIGHT_IN, canvas_bg)
    _add_rect(slide, 0, 0, SLIDE_WIDTH_IN, HEADER_H, header_bg)
    _add_rect(slide, 0, HEADER_H, SLIDE_WIDTH_IN, HEADER_RULE_H, line_accent)
    _add_rect(slide, 0, ZONE_TOP, 0.10, SLIDE_HEIGHT_IN - ZONE_TOP, line_accent)

    _add_textbox(
        slide,
        MARGIN_X,
        0.10,
        10.5,
        0.22,
        institution_name.upper(),
        font_size=9,
        bold=True,
        color=header_meta_fg,
        font_name=FONT_HEADING,
    )
    _add_textbox(
        slide,
        MARGIN_X,
        0.33,
        10.5,
        0.32,
        breadcrumb,
        font_size=12,
        bold=True,
        color=header_title_fg,
        font_name=FONT_HEADING,
    )
    _place_logo_seamless(
        slide,
        logo_path,
        SLIDE_WIDTH_IN - MARGIN_X - 1.40,
        0.06,
        1.40,
        0.62,
        align_right=True,
    )


def _add_locked_footer(
    slide: Any,
    slide_num: int,
    total_slides: int,
    department: str,
    course_code: str,
    topic_label: str,
    faculty_name: str,
    dark_bg: bool = False,
    num_color: RGBColor | None = None,
) -> None:
    """Slim, low-contrast 11pt footer bar spanning full width without shrinking main canvas."""
    rule_col = RGBColor(51, 65, 85) if dark_bg else RULE_SUBTLE
    text_col = SLATE_LIGHT if dark_bg else TEXT_MUTED
    num_col = MINT_TEXT_LIGHT if dark_bg else (num_color or NAVY_HEADING)

    _add_rect(slide, 0.10 if not dark_bg else 0, FOOTER_TOP, SLIDE_WIDTH_IN - (0.10 if not dark_bg else 0), 0.015, rule_col)
    left_meta = f"{department} | {course_code} | {topic_label} | {faculty_name}"
    _add_textbox(
        slide,
        MARGIN_X,
        7.07,
        10.1,
        0.34,
        left_meta,
        font_size=FOOTER_PT,
        color=text_col,
        valign=MSO_ANCHOR.MIDDLE,
    )
    _add_textbox(
        slide,
        10.85,
        7.07,
        SLIDE_WIDTH_IN - MARGIN_X - 10.85,
        0.34,
        f"Slide {slide_num} of {total_slides}",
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


def _friendly_image_caption(img_path: Path, idx: int, slide_heading: str) -> str:
    stem = img_path.stem.replace("_", " ").replace("-", " ").strip()
    if stem.lower().startswith(("slide ", "page ", "img ")):
        return f"Figure {idx}: {slide_heading[:42]}"
    return f"Figure {idx}: {stem[:42]}"


def _render_bullet_card_slide(
    prs: Presentation,
    blank_layout: Any,
    logo_path: Path | None,
    institution_name: str,
    breadcrumb: str,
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
) -> Any:
    """Full-bleed edge-to-edge content slide with hairline rows or full-height 2-column image split."""
    t = theme or PRESET_THEMES["lecture"]
    t_primary = t["primary"]
    t_dark = t["dark_heading"]
    t_tint = t["soft_tint"]
    t_panel_bg = t.get("panel_bg", SLATE_PANEL)

    slide = prs.slides.add_slide(blank_layout)
    _add_content_chrome(slide, logo_path, institution_name, breadcrumb, accent_color=t_primary, theme=t)

    valid_images = [Path(p) for p in (image_paths or []) if Path(p).exists()][:2]
    has_images = len(valid_images) > 0

    # Full-height right edge-to-edge media panel (drawn first so footer/header align cleanly)
    split_x = 8.15
    if has_images:
        panel_w = SLIDE_WIDTH_IN - split_x
        _add_rect(slide, split_x, ZONE_TOP, panel_w, FOOTER_TOP - ZONE_TOP, t_panel_bg)
        _add_rect(slide, split_x, ZONE_TOP, 0.025, FOOTER_TOP - ZONE_TOP, RULE_SUBTLE)

        pad_x = 0.36
        pad_y = 0.28
        caption_h = 0.32
        slot_gap = 0.22
        num_imgs = len(valid_images)
        max_slot_w = panel_w - 2 * pad_x
        total_slot_h = (FOOTER_TOP - ZONE_TOP - 2 * pad_y - slot_gap * (num_imgs - 1)) / num_imgs
        max_img_h = max(0.7, total_slot_h - caption_h - 0.10)

        for i_idx, img_path in enumerate(valid_images):
            slot_top = ZONE_TOP + pad_y + i_idx * (total_slot_h + slot_gap)
            fitted_w, fitted_h = _fit_image_box(img_path, max_slot_w, max_img_h)
            img_x = split_x + pad_x + (max_slot_w - fitted_w) / 2
            img_y = slot_top + (max_img_h - fitted_h) / 2
            slide.shapes.add_picture(
                str(img_path),
                Inches(img_x),
                Inches(img_y),
                width=Inches(fitted_w),
                height=Inches(fitted_h),
            )
            cap_y = min(img_y + fitted_h + 0.08, slot_top + total_slot_h - caption_h)
            _add_textbox(
                slide,
                split_x + pad_x,
                cap_y,
                max_slot_w,
                caption_h,
                _friendly_image_caption(img_path, i_idx + 1, heading),
                font_size=11,
                italic=True,
                color=TEXT_MUTED,
                align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE,
            )

    # Left (or full-width) content zone
    zone_right = (split_x - 0.35) if has_images else (SLIDE_WIDTH_IN - MARGIN_X)
    zone_w = zone_right - MARGIN_X

    title_w = (zone_w - 2.35) if (badge_label and not has_images) else zone_w
    title_pt = TITLE_PT_SLIDE if len(heading) <= (36 if has_images else 54) else 24
    _add_textbox(
        slide,
        MARGIN_X,
        0.92,
        title_w,
        0.64,
        heading,
        font_size=title_pt,
        bold=True,
        color=t_dark,
        font_name=FONT_HEADING,
        valign=MSO_ANCHOR.MIDDLE,
    )

    if badge_label and not has_images:
        badge_w = 2.20
        badge_left = zone_right - badge_w
        _add_rect(slide, badge_left, 1.04, badge_w, 0.38, t_tint, line_color=t_primary, line_pt=1.0, rounded=True)
        _add_textbox(
            slide,
            badge_left + 0.08,
            1.06,
            badge_w - 0.16,
            0.34,
            badge_label,
            font_size=10,
            bold=True,
            color=t_dark,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
        )

    # Thin section divider below heading
    _add_rect(slide, MARGIN_X, 1.62, zone_w, 0.018, RULE_SUBTLE)

    has_callout = bool(callout_text.strip())
    callout_h = 0.90 if has_callout else 0.0
    callout_top = FOOTER_TOP - callout_h - 0.06
    list_top = 1.78
    list_bottom = (callout_top - 0.14) if has_callout else (FOOTER_TOP - 0.16)
    list_h = list_bottom - list_top

    count = max(1, len(bullets))
    row_gap = 0.10
    row_h = min(1.12, (list_h - row_gap * (count - 1)) / count)
    body_pt = BODY_PT_COMPACT if (has_images or count >= 5) else BODY_PT_PRIMARY

    for b_idx, bullet_text in enumerate(bullets):
        by = list_top + b_idx * (row_h + row_gap)
        if b_idx > 0:
            _add_rect(slide, MARGIN_X, by - row_gap / 2, zone_w, 0.012, RULE_HAIRLINE)

        if step_prefix:
            marker_w = 0.82
            marker_h = 0.36
            marker_text = f"{step_prefix} {start_index + b_idx}"
            marker_fill = t_tint
            marker_line = t_primary
            marker_fg = t_dark
            text_offset = 1.02
        else:
            marker_w = 0.38
            marker_h = 0.38
            marker_text = str(start_index + b_idx)
            marker_fill = t_tint
            marker_line = t_primary
            marker_fg = t_dark
            text_offset = 0.56

        _add_rect(
            slide,
            MARGIN_X,
            by + (row_h - marker_h) / 2,
            marker_w,
            marker_h,
            marker_fill,
            line_color=marker_line,
            line_pt=0.9,
            rounded=True,
        )
        _add_textbox(
            slide,
            MARGIN_X,
            by + (row_h - marker_h) / 2,
            marker_w,
            marker_h,
            marker_text,
            font_size=10 if step_prefix else 12,
            bold=True,
            color=marker_fg,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
        )
        _add_textbox(
            slide,
            MARGIN_X + text_offset,
            by,
            zone_w - text_offset,
            row_h,
            bullet_text,
            font_size=body_pt,
            color=t_dark if t.get("header_is_light") else TEXT_BODY,
            valign=MSO_ANCHOR.MIDDLE,
        )

    # Full-bleed mint callout zone (anchored edge-to-edge on left/full zone above footer)
    if has_callout:
        bar_left = 0.10
        bar_w = (split_x - bar_left) if has_images else (SLIDE_WIDTH_IN - bar_left)
        _add_rect(
            slide,
            bar_left,
            callout_top,
            bar_w,
            callout_h,
            t_tint,
            line_color=t.get("callout_border"),
            line_pt=0.9,
        )
        _add_rect(slide, bar_left, callout_top, 0.08, callout_h, t_primary)
        _add_textbox(
            slide,
            MARGIN_X,
            callout_top + 0.08,
            zone_w,
            0.22,
            callout_title.upper(),
            font_size=9,
            bold=True,
            color=t_primary,
        )
        _add_textbox(
            slide,
            MARGIN_X,
            callout_top + 0.30,
            zone_w,
            0.54,
            callout_text,
            font_size=13,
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
) -> BytesIO:
    """Compile selected sub-points + optional custom bullets into a full-bleed executive 16:9 .pptx stream."""
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT
    blank_layout = prs.slide_layouts[6]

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

    if preset == "revision":
        use_agenda = False if include_agenda is None else include_agenda
        use_dividers = False if include_unit_dividers is None else include_unit_dividers
        use_summary = True if include_summary is None else include_summary
        bullet_cap = max_bullets_per_slide or 4
    elif preset == "practical":
        use_agenda = False if include_agenda is None else include_agenda
        use_dividers = False if include_unit_dividers is None else include_unit_dividers
        use_summary = True if include_summary is None else include_summary
        bullet_cap = max_bullets_per_slide or 4
    else:
        use_agenda = False if include_agenda is None else include_agenda
        use_dividers = False if include_unit_dividers is None else include_unit_dividers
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
    # 1. Full-Bleed Cover Slide (Shared Grammar + Mode Background & Accent)
    # ------------------------------------------------------------------
    title_slide = prs.slides.add_slide(blank_layout)
    _set_slide_bg(title_slide, theme["cover_bg_solid"])
    if theme.get("cover_is_light"):
        _add_rect(title_slide, 0, 0, SLIDE_WIDTH_IN, SLIDE_HEIGHT_IN, theme["cover_bg_solid"])
    else:
        _add_gradient_bg(
            title_slide,
            theme["cover_grad_start"],
            theme["cover_grad_end"],
            angle=30.0,
        )
    _add_rect(title_slide, 0, 0, 0.22, SLIDE_HEIGHT_IN, t_primary)
    _add_rect(title_slide, 0.22, 0, 0.04, SLIDE_HEIGHT_IN, t_tint)
    _add_rect(title_slide, 0.26, 0, SLIDE_WIDTH_IN - 0.26, 0.09, t_primary)

    today_display = (lecture_date or "").strip() or datetime.now().strftime("%d %B %Y")
    content_x = 0.88
    cover_meta_accent = theme["cover_meta_accent"]
    cover_title_fg = theme["cover_title_fg"]
    cover_body_fg = theme["cover_body_fg"]
    cover_sub_fg = theme["cover_sub_fg"]
    cover_bar_fg = theme["cover_bar_fg"]
    cover_bar_sub_fg = theme["cover_bar_sub_fg"]

    # Top row: Single seamless college logo + Institution / Course badge
    if logo_path and logo_path.exists():
        _place_logo_seamless(title_slide, logo_path, content_x, 0.56, 1.32, 1.32, align_left=True)
        meta_x = content_x + 1.56
    else:
        meta_x = content_x

    _add_textbox(
        title_slide,
        meta_x,
        0.72,
        8.8,
        0.34,
        inst_name.upper(),
        font_size=13,
        bold=True,
        color=cover_meta_accent,
        font_name=FONT_HEADING,
    )
    _add_textbox(
        title_slide,
        meta_x,
        1.08,
        8.8,
        0.34,
        f"{department}  •  {course_code}",
        font_size=13,
        color=cover_sub_fg,
    )

    # Learning Focus Title (fills hero cleanly with what we are going to learn)
    hero_top = 2.15
    focus_titles = []
    for item in all_subpoints:
        cand_t = (item["sp"].get("slide_title") or item["sp"].get("label") or "").strip()
        if cand_t and cand_t not in focus_titles:
            focus_titles.append(cand_t)

    hero_title = deck_title
    if len(focus_titles) == 1 and deck_title.lower() == course_title.lower():
        hero_title = focus_titles[0]

    hero_pt = 36 if len(hero_title) <= 58 else 30
    _add_textbox(
        title_slide,
        content_x,
        hero_top,
        11.6,
        1.20,
        hero_title,
        font_size=hero_pt,
        bold=True,
        color=cover_title_fg,
        font_name=FONT_HEADING,
        valign=MSO_ANCHOR.MIDDLE,
    )

    # Full-page rounded callout card ("POINTS WE WILL LEARN..." or mode-matched equivalent)
    _add_rect(
        title_slide,
        content_x,
        3.55,
        11.6,
        2.52,
        theme["cover_card_bg"],
        line_color=theme["cover_card_border"],
        line_pt=1.0 if theme.get("cover_is_light") else 0.8,
        rounded=True,
    )
    _add_rect(title_slide, content_x, 3.55, 0.09, 2.52, t_primary)
    _add_textbox(
        title_slide,
        content_x + 0.28,
        3.68,
        11.0,
        0.34,
        theme["cover_card_heading"],
        font_size=11,
        bold=True,
        color=cover_meta_accent,
        font_name=FONT_HEADING,
    )

    learn_items = focus_titles[:6] if focus_titles else [hero_title]
    learn_box = title_slide.shapes.add_textbox(Inches(content_x + 0.28), Inches(4.08), Inches(11.0), Inches(1.88))
    ltf = learn_box.text_frame
    ltf.word_wrap = True
    for l_idx, l_text in enumerate(learn_items):
        p = ltf.paragraphs[0] if l_idx == 0 else ltf.add_paragraph()
        p.space_after = Pt(6)
        r = p.add_run()
        clipped_l, _ = _truncate_bullet(l_text, 95)
        r.text = f"▸  {clipped_l}"
        r.font.name = FONT_BODY
        r.font.size = Pt(15 if len(learn_items) <= 4 else 13)
        r.font.color.rgb = cover_body_fg

    if len(focus_titles) > 6:
        _add_textbox(
            title_slide,
            content_x + 0.28,
            5.74,
            11.0,
            0.26,
            f"+ {len(focus_titles) - 6} additional topic point(s) included",
            font_size=11,
            italic=True,
            color=cover_sub_fg,
        )

    # Full-bleed bottom metadata band: Professor left | Date + Mode label right
    _add_rect(title_slide, 0.26, 6.28, SLIDE_WIDTH_IN - 0.26, 1.22, theme["cover_bar_bg"])
    _add_rect(title_slide, 0.26, 6.28, SLIDE_WIDTH_IN - 0.26, 0.03, theme["cover_bar_rule"])
    _add_textbox(
        title_slide,
        content_x,
        6.46,
        6.8,
        0.40,
        f"Professor: {faculty_name}",
        font_size=17,
        bold=True,
        color=cover_bar_fg,
    )
    _add_textbox(
        title_slide,
        7.55,
        6.46,
        4.93,
        0.40,
        f"Date: {today_display}  •  {preset_badges[preset]}",
        font_size=15,
        bold=True,
        color=cover_meta_accent,
        align=PP_ALIGN.RIGHT,
        valign=MSO_ANCHOR.MIDDLE,
    )
    _add_textbox(
        title_slide,
        content_x,
        6.94,
        11.6,
        0.34,
        f"{department}  |  {course_code}",
        font_size=FOOTER_PT,
        color=cover_bar_sub_fg,
    )
    _set_speaker_notes(
        title_slide,
        f"Cover Reference ({preset_badges[preset]})\n"
        f"Title: {hero_title}\n"
        f"Professor: {faculty_name}\n"
        f"Date: {today_display}",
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
                logo_path,
                inst_name,
                f"{course_code} — {course_title}  |  Lecture Roadmap",
                accent_color=t_primary,
                theme=theme,
            )

            title_suffix = f" ({chunk_idx + 1}/{len(agenda_chunks)})" if len(agenda_chunks) > 1 else ""
            _add_textbox(
                slide,
                MARGIN_X,
                0.88,
                CONTENT_WIDTH,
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
            div_slide = prs.slides.add_slide(blank_layout)
            _set_slide_bg(div_slide, theme["cover_bg_solid"])
            if theme.get("cover_is_light"):
                _add_rect(div_slide, 0, 0, SLIDE_WIDTH_IN, SLIDE_HEIGHT_IN, theme["cover_bg_solid"])
            else:
                _add_gradient_bg(div_slide, theme["cover_grad_start"], theme["cover_grad_end"], angle=25.0)
            _add_rect(div_slide, 0, 0, 0.16, SLIDE_HEIGHT_IN, t_primary)
            _place_logo_seamless(div_slide, logo_path, SLIDE_WIDTH_IN - MARGIN_X - 1.40, 0.35, 1.40, 0.62, align_right=True)

            _add_rect(div_slide, 1.05, 1.95, 1.75, 0.42, t_tint, line_color=t_primary, rounded=True)
            _add_textbox(
                div_slide,
                1.05,
                1.97,
                1.75,
                0.38,
                f"UNIT {unit_num}",
                font_size=12,
                bold=True,
                color=t_dark,
                align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE,
            )
            _add_textbox(
                div_slide,
                1.05,
                2.60,
                11.2,
                1.35,
                unit_title,
                font_size=TITLE_PT_SECTION,
                bold=True,
                color=theme["cover_title_fg"],
                font_name=FONT_HEADING,
            )
            topic_names = "  •  ".join(t.get("title", "") for t in topics[:4])
            if len(topics) > 4:
                topic_names += f"  (+{len(topics) - 4} more)"
            _add_textbox(
                div_slide,
                1.05,
                4.15,
                11.2,
                0.9,
                f"Covered Topics ({len(topics)}): {topic_names}",
                font_size=16,
                color=theme["cover_sub_fg"],
            )
            _set_speaker_notes(div_slide, f"Unit {unit_num}: {unit_title}\nTopics: {topic_names}")
            footer_slides.append((div_slide, topics[0].get("title", unit_title), not theme.get("cover_is_light")))

        for topic in topics:
            topic_title = topic.get("title", "Topic")
            objective = (topic.get("learning_objective") or "").strip()

            for sp in topic.get("subpoints", []):
                raw_bullets = sp.get("bullets") or ([sp["text"]] if sp.get("text") else [])
                formula_or_note = (sp.get("formula_or_note") or "").strip()
                show_callout = bool(formula_or_note) and include_details
                slide_heading = (sp.get("slide_title") or sp.get("label") or topic_title).strip()
                sp_label = (sp.get("label") or "").strip()
                sp_images = [Path(p) for p in sp.get("image_paths", []) if Path(p).exists()]

                bullet_pages, was_truncated = _paginate_bullets(
                    raw_bullets,
                    max_bullets_per_slide=bullet_cap,
                    has_callout=show_callout,
                    chars_per_line=56 if sp_images else CHARS_PER_LINE,
                )

                note_parts = [f"Topic: {topic_title} ({preset_badges[preset]})"]
                if objective:
                    note_parts.append(f"Learning Objective: {objective}")
                if formula_or_note:
                    note_parts.append(f"Formula / Reference Note: {formula_or_note}")
                if was_truncated:
                    note_parts.append("Full Bullet Reference:\n" + "\n".join(f"- {b}" for b in raw_bullets))
                full_speaker_note = "\n\n".join(note_parts)

                step_tag = "STEP" if preset == "practical" else ("R" if preset == "revision" else "")
                callout_lbl = (
                    "Formula / Reference"
                    if ("=" in formula_or_note and preset != "practical")
                    else theme["callout_heading"]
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
                        logo_path=logo_path,
                        institution_name=inst_name,
                        breadcrumb=f"{course_code}  •  Unit {unit_num}: {unit_title}  •  {preset_badges[preset]}",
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
                logo_path=logo_path,
                institution_name=inst_name,
                breadcrumb=f"{course_code}  •  {deck_title}  •  Faculty Additions",
                heading=heading,
                badge_label="Custom Notes",
                bullets=b_chunk,
                start_index=running_idx,
                callout_title="Faculty Reference Note",
                callout_text=custom_callout if is_last_page else "",
                speaker_notes=custom_note_text,
                step_prefix="STEP" if preset == "practical" else "",
                theme=theme,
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
            logo_path,
            inst_name,
            f"{course_code} — {course_title}  |  {closing_bc}",
            accent_color=t_primary,
            theme=theme,
        )

        # Full-height right preset-tinted pane
        split_x = 8.15
        _add_rect(sum_slide, split_x, ZONE_TOP, SLIDE_WIDTH_IN - split_x, FOOTER_TOP - ZONE_TOP, t_tint)
        _add_rect(sum_slide, split_x, ZONE_TOP, 0.04, FOOTER_TOP - ZONE_TOP, t_primary)

        _add_textbox(
            sum_slide,
            MARGIN_X,
            0.88,
            split_x - MARGIN_X - 0.3,
            0.56,
            closing_heading,
            font_size=TITLE_PT_SLIDE,
            bold=True,
            color=t_dark,
            font_name=FONT_HEADING,
            valign=MSO_ANCHOR.MIDDLE,
        )
        _add_rect(sum_slide, MARGIN_X, 1.50, split_x - MARGIN_X - 0.3, 0.018, RULE_SUBTLE)

        _add_textbox(
            sum_slide,
            MARGIN_X,
            1.66,
            split_x - MARGIN_X - 0.3,
            0.34,
            left_card_title,
            font_size=16,
            bold=True,
            color=t_primary,
        )

        topic_box = sum_slide.shapes.add_textbox(Inches(MARGIN_X), Inches(2.12), Inches(split_x - MARGIN_X - 0.35), Inches(4.65))
        tf = topic_box.text_frame
        tf.word_wrap = True
        for idx, item in enumerate(all_subpoints[:7]):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.space_after = Pt(9)
            r = p.add_run()
            sp = item["sp"]
            if preset == "revision" and sp.get("formula_or_note"):
                r.text = f"◆  {sp.get('label')}: {sp.get('formula_or_note')}"
            elif preset == "practical":
                r.text = f"[ ]  Step {idx + 1}: {sp.get('slide_title') or sp.get('label', '')}"
            else:
                r.text = f"■  {sp.get('slide_title') or sp.get('label', '')}"
            r.font.name = FONT_BODY
            r.font.size = Pt(BODY_PT_COMPACT)
            r.font.color.rgb = t_dark if theme.get("header_is_light") else TEXT_BODY

        _add_textbox(
            sum_slide,
            split_x + 0.38,
            1.15,
            SLIDE_WIDTH_IN - split_x - 0.72,
            0.40,
            "Lab Submission & Notes" if preset == "practical" else "Faculty Notes & Next Steps",
            font_size=17,
            bold=True,
            color=t_dark,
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
            split_x + 0.38,
            1.72,
            SLIDE_WIDTH_IN - split_x - 0.72,
            4.90,
            notes_text,
            font_size=BODY_PT_COMPACT,
            color=t_dark,
        )
        _set_speaker_notes(
            sum_slide,
            f"{closing_heading}\nPreset: {preset_badges[preset]}\nNotes: {notes_text}",
        )
        footer_slides.append((sum_slide, primary_topic_label, False))

    # Slim 11pt locked footer across every content & closing slide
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
                    dark_bg=is_dark,
                    num_color=t_dark,
                )
                break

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
    )
