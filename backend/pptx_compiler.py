"""Brand-Locked PowerPoint (.pptx) Lecture Compiler.

Executive institutional 16:9 widescreen compiler featuring:
- Refined navy/slate hierarchy (#0F172A / #1E3A8A / #334155), soft tinted surfaces (#F8FAFC / #F1F5F9),
  and soft emerald/mint accents (#ECFDF5 / #10B981 / #059669)
- Seamless transparent logo placement (centered on cover, top-right on content slides — no boxy border)
- Distinct structural & density compilation rules per deck_preset:
  * full_lecture : Cover + Agenda + Section Overview + 1-subpoint-per-slide (max 5 bullets) + Q&A Summary
  * revision     : Cover + High-density 2-subpoints-per-slide summary cards (max 6 bullets) + Formula Recall Sheet
  * lab_briefing : Cover + Action-oriented 4-bullet Lab Slides (diagram-friendly) + Hands-On Lab Steps Checklist
- Tightened executive footer bar: Department | Course Code | Topic | Faculty Name + slide number
- Automatic overflow prevention & full speaker notes on every slide
"""

from __future__ import annotations

import math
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

MARGIN_X = 0.65
CONTENT_WIDTH = SLIDE_WIDTH_IN - 2 * MARGIN_X  # 12.033 inches

FONT_HEADING = "Calibri"
FONT_BODY = "Calibri"

# Refined Institutional Navy / Slate / Emerald Palette
SLATE_CANVAS = RGBColor(248, 250, 252)      # #F8FAFC subtle tinted slide canvas
SLATE_TINT = RGBColor(241, 245, 249)        # #F1F5F9 elevated section tint
CARD_WHITE = RGBColor(255, 255, 255)        # #FFFFFF crisp card surface
CARD_SHADOW = RGBColor(226, 232, 240)       # #E2E8F0 subtle elevation shadow
BORDER_SUBTLE = RGBColor(203, 213, 225)     # #CBD5E1 clean hairline

NAVY_DEEP = RGBColor(15, 23, 42)            # #0F172A executive header & dark hero
NAVY_PRIMARY = RGBColor(30, 58, 138)        # #1E3A8A institutional navy
BLUE_ACCENT = RGBColor(37, 99, 235)         # #2563EB crisp blue highlight
BLUE_TINT = RGBColor(239, 246, 255)         # #EFF6FF soft blue badge/tint

EMERALD_ACCENT = RGBColor(16, 185, 129)     # #10B981 mint accent strip
EMERALD_DEEP = RGBColor(5, 150, 105)        # #059669 readable emerald label
MINT_BG = RGBColor(236, 253, 245)           # #ECFDF5 soft mint callout fill
MINT_BORDER = RGBColor(167, 243, 208)       # #A7F3D0 soft mint border

TEXT_PRIMARY = RGBColor(15, 23, 42)         # #0F172A
TEXT_BODY = RGBColor(51, 65, 85)            # #334155
TEXT_MUTED = RGBColor(100, 116, 139)        # #64748B

CHARS_PER_LINE = 88
MAX_BULLET_CHARS = 340
MAX_LINES_WITH_CALLOUT = 10
MAX_LINES_NO_CALLOUT = 13


def normalize_preset(deck_preset: str | None) -> str:
    raw = (deck_preset or "full_lecture").strip().lower()
    if raw in ("revision",):
        return "revision"
    if raw in ("lab_briefing", "compact", "quick"):
        return "lab_briefing"
    return "full_lecture"


def _fit_image_box(logo_path: Path, max_width: float, max_height: float) -> tuple[float, float]:
    """Return (width_inches, height_inches) preserving aspect ratio."""
    try:
        with Image.open(logo_path) as im:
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
        shape.adjustments[0] = 0.04
    return shape


def _add_elevated_card(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_color: RGBColor = CARD_WHITE,
    accent_bar_color: RGBColor | None = NAVY_PRIMARY,
) -> Any:
    """Draw a subtle soft-shadow card with optional left institutional accent spine."""
    _add_rect(slide, left + 0.03, top + 0.04, width, height, CARD_SHADOW, rounded=True)
    card = _add_rect(slide, left, top, width, height, fill_color, line_color=CARD_SHADOW, line_pt=0.75, rounded=True)
    if accent_bar_color is not None:
        _add_rect(slide, left, top, 0.08, height, accent_bar_color)
    return card


def _add_textbox(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    font_size: int = 14,
    bold: bool = False,
    italic: bool = False,
    color: RGBColor = TEXT_PRIMARY,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    font_name: str = FONT_BODY,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
) -> Any:
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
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


def _place_logo_seamless(
    slide: Any,
    logo_path: Path | None,
    box_left: float,
    box_top: float,
    box_width: float,
    box_height: float,
) -> None:
    """Place transparent college_logo.png directly onto canvas/header with NO boxy white border."""
    if not logo_path or not logo_path.exists():
        return
    w, h = _fit_image_box(logo_path, box_width, box_height)
    x = box_left + (box_width - w) / 2
    y = box_top + (box_height - h) / 2
    slide.shapes.add_picture(str(logo_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))


def _add_content_chrome(
    slide: Any,
    logo_path: Path | None,
    institution_name: str,
    breadcrumb: str,
) -> None:
    """Apply subtle tinted canvas, compact executive navy header bar, mint accent rule, and seamless top-right logo."""
    _add_rect(slide, 0, 0, SLIDE_WIDTH_IN, SLIDE_HEIGHT_IN, SLATE_CANVAS)
    _add_rect(slide, 0, 0, SLIDE_WIDTH_IN, 0.76, NAVY_DEEP)
    _add_rect(slide, 0, 0.76, SLIDE_WIDTH_IN, 0.045, EMERALD_ACCENT)

    _add_textbox(
        slide,
        MARGIN_X,
        0.10,
        10.6,
        0.24,
        institution_name.upper(),
        font_size=9,
        bold=True,
        color=MINT_BORDER,
        font_name=FONT_HEADING,
    )
    _add_textbox(
        slide,
        MARGIN_X,
        0.34,
        10.6,
        0.34,
        breadcrumb,
        font_size=12,
        bold=True,
        color=CARD_WHITE,
        font_name=FONT_HEADING,
    )
    # Seamless transparent logo in exact top-right corner of header
    _place_logo_seamless(slide, logo_path, SLIDE_WIDTH_IN - MARGIN_X - 0.58, 0.09, 0.58, 0.58)


def _add_locked_footer(
    slide: Any,
    slide_num: int,
    total_slides: int,
    department: str,
    course_code: str,
    topic_label: str,
    faculty_name: str,
) -> None:
    """Tightened executive footer bar: Department | Course Code | Topic | Faculty Name + slide counter."""
    _add_rect(slide, MARGIN_X, 7.02, CONTENT_WIDTH, 0.015, BORDER_SUBTLE)
    footer_line = f"{department} | {course_code} | {topic_label} | {faculty_name}"
    _add_textbox(
        slide,
        MARGIN_X,
        7.08,
        10.7,
        0.30,
        footer_line,
        font_size=9,
        color=TEXT_MUTED,
    )
    _add_textbox(
        slide,
        11.55,
        7.08,
        SLIDE_WIDTH_IN - MARGIN_X - 11.55,
        0.30,
        f"{slide_num} / {total_slides}",
        font_size=9,
        bold=True,
        color=NAVY_PRIMARY,
        align=PP_ALIGN.RIGHT,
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
) -> Any:
    """Render an elevated institutional content slide with tinted cards, bounded images, and mint callouts."""
    slide = prs.slides.add_slide(blank_layout)
    _add_content_chrome(slide, logo_path, institution_name, breadcrumb)

    valid_images = [Path(p) for p in (image_paths or []) if Path(p).exists()][:2]

    title_width = 9.4 if badge_label else CONTENT_WIDTH
    _add_textbox(
        slide,
        MARGIN_X,
        0.96,
        title_width,
        0.56,
        heading,
        font_size=22,
        bold=True,
        color=NAVY_DEEP,
        font_name=FONT_HEADING,
        valign=MSO_ANCHOR.MIDDLE,
    )

    if badge_label:
        badge_w = 2.45
        badge_left = SLIDE_WIDTH_IN - MARGIN_X - badge_w
        _add_rect(
            slide,
            badge_left,
            1.05,
            badge_w,
            0.36,
            MINT_BG,
            line_color=MINT_BORDER,
            line_pt=1.0,
            rounded=True,
        )
        _add_textbox(
            slide,
            badge_left + 0.08,
            1.07,
            badge_w - 0.16,
            0.32,
            badge_label,
            font_size=10,
            bold=True,
            color=EMERALD_DEEP,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
        )

    has_callout = bool(callout_text.strip())
    card_top = 1.64
    callout_h = 0.90 if has_callout else 0.0
    callout_gap = 0.16 if has_callout else 0.0
    card_height = 6.84 - card_top - callout_h - callout_gap

    text_card_width = 7.40 if valid_images else CONTENT_WIDTH
    _add_elevated_card(slide, MARGIN_X, card_top, text_card_width, card_height, CARD_WHITE, NAVY_PRIMARY)

    count = max(1, len(bullets))
    inner_pad = 0.26
    row_gap = 0.14
    row_h = min(1.06, (card_height - 2 * inner_pad - row_gap * (count - 1)) / count)

    for b_idx, bullet_text in enumerate(bullets):
        by = card_top + inner_pad + b_idx * (row_h + row_gap)
        if step_prefix:
            marker_w = 0.78
            marker_h = 0.34
            marker_text = f"{step_prefix} {start_index + b_idx}"
            marker_fill = MINT_BG
            marker_line = EMERALD_ACCENT
            marker_fg = EMERALD_DEEP
            text_offset = 1.18
        else:
            marker_w = 0.36
            marker_h = 0.36
            marker_text = str(start_index + b_idx)
            marker_fill = BLUE_TINT
            marker_line = BLUE_ACCENT
            marker_fg = NAVY_PRIMARY
            text_offset = 0.78

        _add_rect(
            slide,
            MARGIN_X + 0.28,
            by + (row_h - marker_h) / 2,
            marker_w,
            marker_h,
            marker_fill,
            line_color=marker_line,
            line_pt=0.85,
            rounded=True,
        )
        _add_textbox(
            slide,
            MARGIN_X + 0.28,
            by + (row_h - marker_h) / 2,
            marker_w,
            marker_h,
            marker_text,
            font_size=10 if step_prefix else 11,
            bold=True,
            color=marker_fg,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
        )
        _add_textbox(
            slide,
            MARGIN_X + text_offset,
            by,
            text_card_width - text_offset - 0.22,
            row_h,
            bullet_text,
            font_size=14 if valid_images else 15,
            color=TEXT_BODY,
            valign=MSO_ANCHOR.MIDDLE,
        )

    if valid_images:
        img_panel_left = MARGIN_X + text_card_width + 0.24
        img_panel_w = CONTENT_WIDTH - text_card_width - 0.24
        _add_elevated_card(slide, img_panel_left, card_top, img_panel_w, card_height, SLATE_TINT, EMERALD_ACCENT)

        pad = 0.20
        slot_gap = 0.14
        num_imgs = len(valid_images)
        max_slot_w = img_panel_w - 2 * pad
        max_slot_h = (card_height - 2 * pad - slot_gap * (num_imgs - 1)) / num_imgs

        for i_idx, img_path in enumerate(valid_images):
            slot_top = card_top + pad + i_idx * (max_slot_h + slot_gap)
            fitted_w, fitted_h = _fit_image_box(img_path, max_slot_w, max_slot_h)
            img_x = img_panel_left + pad + (max_slot_w - fitted_w) / 2
            img_y = slot_top + (max_slot_h - fitted_h) / 2
            slide.shapes.add_picture(
                str(img_path),
                Inches(img_x),
                Inches(img_y),
                width=Inches(fitted_w),
                height=Inches(fitted_h),
            )

    if has_callout:
        cy = card_top + card_height + callout_gap
        _add_elevated_card(slide, MARGIN_X, cy, CONTENT_WIDTH, callout_h, MINT_BG, EMERALD_ACCENT)
        _add_textbox(
            slide,
            MARGIN_X + 0.26,
            cy + 0.08,
            CONTENT_WIDTH - 0.44,
            0.22,
            callout_title.upper(),
            font_size=9,
            bold=True,
            color=EMERALD_DEEP,
        )
        _add_textbox(
            slide,
            MARGIN_X + 0.26,
            cy + 0.30,
            CONTENT_WIDTH - 0.44,
            0.52,
            callout_text,
            font_size=13,
            bold=True,
            color=NAVY_DEEP,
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
) -> Any:
    """High-density Revision layout packing 2 sub-points side-by-side in crisp tinted cards."""
    slide = prs.slides.add_slide(blank_layout)
    _add_content_chrome(slide, logo_path, institution_name, breadcrumb)

    _add_textbox(
        slide,
        MARGIN_X,
        0.96,
        9.2,
        0.52,
        f"Rapid Revision Summary ({pair_idx + 1}/{total_pairs})",
        font_size=22,
        bold=True,
        color=NAVY_DEEP,
        font_name=FONT_HEADING,
        valign=MSO_ANCHOR.MIDDLE,
    )
    _add_rect(slide, SLIDE_WIDTH_IN - MARGIN_X - 2.2, 1.04, 2.2, 0.34, MINT_BG, line_color=MINT_BORDER, rounded=True)
    _add_textbox(
        slide,
        SLIDE_WIDTH_IN - MARGIN_X - 2.15,
        1.05,
        2.1,
        0.32,
        "HIGH-YIELD REVIEW",
        font_size=9,
        bold=True,
        color=EMERALD_DEEP,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
    )

    col_gap = 0.28
    col_w = (CONTENT_WIDTH - col_gap) / 2 if len(pair) == 2 else CONTENT_WIDTH
    card_top = 1.64
    card_h = 5.18

    notes_parts = []
    for idx, item in enumerate(pair):
        sp = item["sp"]
        left = MARGIN_X + idx * (col_w + col_gap)
        _add_elevated_card(slide, left, card_top, col_w, card_h, CARD_WHITE, NAVY_PRIMARY if idx == 0 else EMERALD_ACCENT)
        _add_rect(slide, left + 0.08, card_top, col_w - 0.08, 0.56, SLATE_TINT)
        _add_textbox(
            slide,
            left + 0.24,
            card_top + 0.08,
            col_w - 0.44,
            0.40,
            sp.get("slide_title") or sp.get("label", "Concept"),
            font_size=14,
            bold=True,
            color=NAVY_DEEP,
            valign=MSO_ANCHOR.MIDDLE,
        )

        bullets = (sp.get("bullets") or [sp.get("label", "")])[:6]
        formula = (sp.get("formula_or_note") or "").strip()
        bullet_area_h = card_h - 0.72 - (0.86 if formula else 0.16)

        tb = slide.shapes.add_textbox(Inches(left + 0.24), Inches(card_top + 0.68), Inches(col_w - 0.44), Inches(bullet_area_h))
        tf = tb.text_frame
        tf.word_wrap = True
        for b_i, b_txt in enumerate(bullets):
            clipped, _ = _truncate_bullet(b_txt, 170)
            p = tf.paragraphs[0] if b_i == 0 else tf.add_paragraph()
            p.space_after = Pt(7)
            r = p.add_run()
            r.text = f"▪  {clipped}"
            r.font.name = FONT_BODY
            r.font.size = Pt(12 if len(bullets) <= 4 else 11)
            r.font.color.rgb = TEXT_BODY

        if formula:
            fy = card_top + card_h - 0.84
            _add_rect(slide, left + 0.22, fy, col_w - 0.40, 0.68, MINT_BG, line_color=MINT_BORDER, rounded=True)
            _add_textbox(
                slide,
                left + 0.34,
                fy + 0.06,
                col_w - 0.64,
                0.56,
                formula,
                font_size=10,
                bold=True,
                color=EMERALD_DEEP,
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
    """Compile selected sub-points + optional custom bullets into a preset-transformed 16:9 .pptx stream."""
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT
    blank_layout = prs.slide_layouts[6]

    preset = normalize_preset(deck_preset)
    preset_badges = {
        "full_lecture": "FULL LECTURE",
        "revision": "REVISION BRIEF",
        "lab_briefing": "LAB BRIEFING",
    }

    # Resolve preset structural rules (unless explicitly overridden by caller)
    if preset == "revision":
        use_agenda = False if include_agenda is None else include_agenda
        use_dividers = False if include_unit_dividers is None else include_unit_dividers
        use_summary = True if include_summary is None else include_summary
        bullet_cap = max_bullets_per_slide or 6
    elif preset == "lab_briefing":
        use_agenda = False if include_agenda is None else include_agenda
        use_dividers = False if include_unit_dividers is None else include_unit_dividers
        use_summary = True if include_summary is None else include_summary
        bullet_cap = max_bullets_per_slide or 4
    else:  # full_lecture
        use_agenda = True if include_agenda is None else include_agenda
        use_dividers = True if include_unit_dividers is None else include_unit_dividers
        use_summary = True if include_summary is None else include_summary
        bullet_cap = max_bullets_per_slide or 5

    inst_name = institution.get("name", "Apex Institute of Engineering & Technology")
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
    # 1. Executive Cover Slide (tinted card, navy/slate hierarchy, seamless logo)
    # ------------------------------------------------------------------
    title_slide = prs.slides.add_slide(blank_layout)
    _add_rect(title_slide, 0, 0, SLIDE_WIDTH_IN, SLIDE_HEIGHT_IN, SLATE_CANVAS)
    _add_rect(title_slide, 0, 0, SLIDE_WIDTH_IN, 0.24, NAVY_DEEP)
    _add_rect(title_slide, 0, 0.24, SLIDE_WIDTH_IN, 0.045, EMERALD_ACCENT)

    # Centered elevated cover card
    cover_left = 1.05
    cover_w = SLIDE_WIDTH_IN - 2 * cover_left
    _add_elevated_card(title_slide, cover_left, 0.68, cover_w, 5.55, CARD_WHITE, None)
    _add_rect(title_slide, cover_left, 0.68, cover_w, 0.08, NAVY_PRIMARY)

    # Seamless centered transparent logo (no boxy border)
    if logo_path and logo_path.exists():
        _place_logo_seamless(title_slide, logo_path, (SLIDE_WIDTH_IN - 1.45) / 2, 0.94, 1.45, 1.45)
        text_top = 2.52
    else:
        text_top = 1.45

    _add_textbox(
        title_slide,
        1.4,
        text_top,
        SLIDE_WIDTH_IN - 2.8,
        0.30,
        inst_name.upper(),
        font_size=12,
        bold=True,
        color=NAVY_PRIMARY,
        align=PP_ALIGN.CENTER,
        font_name=FONT_HEADING,
    )
    _add_textbox(
        title_slide,
        1.4,
        text_top + 0.30,
        SLIDE_WIDTH_IN - 2.8,
        0.28,
        department,
        font_size=11,
        color=TEXT_MUTED,
        align=PP_ALIGN.CENTER,
    )

    # Preset + Course Pill centered
    pill_w = 4.6
    pill_left = (SLIDE_WIDTH_IN - pill_w) / 2
    _add_rect(title_slide, pill_left, text_top + 0.72, pill_w, 0.38, MINT_BG, line_color=MINT_BORDER, line_pt=1.0, rounded=True)
    pill_parts = [course_code]
    if semester:
        pill_parts.append(semester)
    pill_parts.append(preset_badges[preset])
    _add_textbox(
        title_slide,
        pill_left,
        text_top + 0.74,
        pill_w,
        0.34,
        "  •  ".join(pill_parts),
        font_size=10,
        bold=True,
        color=EMERALD_DEEP,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
    )

    _add_textbox(
        title_slide,
        1.35,
        text_top + 1.24,
        SLIDE_WIDTH_IN - 2.7,
        1.10,
        deck_title,
        font_size=31,
        bold=True,
        color=NAVY_DEEP,
        align=PP_ALIGN.CENTER,
        font_name=FONT_HEADING,
        valign=MSO_ANCHOR.MIDDLE,
    )
    _add_textbox(
        title_slide,
        1.5,
        text_top + 2.38,
        SLIDE_WIDTH_IN - 3.0,
        0.38,
        f"{course_title}  •  {len(all_subpoints)} Concept(s)"
        + (f" + {len(cleaned_custom_bullets)} Custom Note(s)" if cleaned_custom_bullets else ""),
        font_size=13,
        color=TEXT_MUTED,
        align=PP_ALIGN.CENTER,
    )

    # Tightened bottom executive metadata bar
    _add_rect(title_slide, 0, 6.56, SLIDE_WIDTH_IN, 0.94, NAVY_DEEP)
    _add_rect(title_slide, 0, 6.56, SLIDE_WIDTH_IN, 0.03, EMERALD_ACCENT)
    _add_textbox(
        title_slide,
        MARGIN_X,
        6.72,
        6.5,
        0.30,
        f"Faculty: {faculty_name}",
        font_size=12,
        bold=True,
        color=CARD_WHITE,
    )
    _add_textbox(
        title_slide,
        7.5,
        6.72,
        SLIDE_WIDTH_IN - MARGIN_X - 7.5,
        0.30,
        f"Date: {lecture_date.strip() or 'Academic Term'}  •  {preset_badges[preset]}",
        font_size=11,
        color=MINT_BORDER,
        align=PP_ALIGN.RIGHT,
    )
    _add_textbox(
        title_slide,
        MARGIN_X,
        7.06,
        CONTENT_WIDTH,
        0.28,
        f"{department} | {course_code} | {primary_topic_label} | {faculty_name}",
        font_size=9,
        color=BORDER_SUBTLE,
        align=PP_ALIGN.CENTER,
    )
    _set_speaker_notes(
        title_slide,
        f"Cover Reference ({preset_badges[preset]})\n"
        f"Course: {course_code} — {course_title} ({semester})\n"
        f"Department: {department}\n"
        f"Faculty: {faculty_name}",
    )

    footer_slides: list[tuple[Any, str]] = []

    # ------------------------------------------------------------------
    # 2. Agenda Slide (full_lecture only)
    # ------------------------------------------------------------------
    if use_agenda and all_subpoints:
        agenda_chunks = _chunk_list(all_subpoints, 6)
        for chunk_idx, chunk in enumerate(agenda_chunks):
            slide = prs.slides.add_slide(blank_layout)
            _add_content_chrome(slide, logo_path, inst_name, f"{course_code} — {course_title}  |  Lecture Roadmap")

            title_suffix = f" ({chunk_idx + 1}/{len(agenda_chunks)})" if len(agenda_chunks) > 1 else ""
            _add_textbox(
                slide,
                MARGIN_X,
                0.96,
                CONTENT_WIDTH,
                0.48,
                f"Lecture Agenda & Covered Concepts{title_suffix}",
                font_size=22,
                bold=True,
                color=NAVY_DEEP,
                font_name=FONT_HEADING,
            )

            start_num = chunk_idx * 6 + 1
            notes_lines = [f"Lecture Agenda ({chunk_idx + 1}/{len(agenda_chunks)}):"]
            for idx, item in enumerate(chunk):
                unit = item["unit"]
                topic = item["topic"]
                sp = item["sp"]
                y = 1.60 + idx * 0.84
                _add_elevated_card(slide, MARGIN_X, y, CONTENT_WIDTH, 0.72, CARD_WHITE, NAVY_PRIMARY)
                _add_rect(slide, MARGIN_X + 0.18, y + 0.15, 0.42, 0.42, NAVY_PRIMARY, rounded=True)
                _add_textbox(
                    slide,
                    MARGIN_X + 0.18,
                    y + 0.16,
                    0.42,
                    0.40,
                    f"{start_num + idx:02d}",
                    font_size=11,
                    bold=True,
                    color=CARD_WHITE,
                    align=PP_ALIGN.CENTER,
                    valign=MSO_ANCHOR.MIDDLE,
                )
                slide_t = sp.get("slide_title") or sp.get("label", "Slide")
                _add_textbox(slide, MARGIN_X + 0.76, y + 0.08, 8.7, 0.30, slide_t, font_size=13, bold=True, color=NAVY_DEEP)
                _add_textbox(
                    slide,
                    MARGIN_X + 0.76,
                    y + 0.38,
                    8.7,
                    0.26,
                    f"Unit {unit.get('unit_number', '')}: {topic.get('title', '')}",
                    font_size=10,
                    color=TEXT_MUTED,
                )
                _add_rect(
                    slide,
                    SLIDE_WIDTH_IN - MARGIN_X - 2.05,
                    y + 0.18,
                    1.88,
                    0.36,
                    MINT_BG,
                    line_color=MINT_BORDER,
                    rounded=True,
                )
                _add_textbox(
                    slide,
                    SLIDE_WIDTH_IN - MARGIN_X - 2.0,
                    y + 0.20,
                    1.78,
                    0.32,
                    sp.get("label", "Concept"),
                    font_size=9,
                    bold=True,
                    color=EMERALD_DEEP,
                    align=PP_ALIGN.CENTER,
                    valign=MSO_ANCHOR.MIDDLE,
                )
                notes_lines.append(f"{start_num + idx}. {slide_t}")

            _set_speaker_notes(slide, "\n".join(notes_lines))
            footer_slides.append((slide, primary_topic_label))

    # ------------------------------------------------------------------
    # 3. Preset-Specific Content Pipeline
    # ------------------------------------------------------------------
    if preset == "revision":
        # High-density 2-up revision cards
        pairs = _chunk_list(all_subpoints, 2)
        for p_idx, pair in enumerate(pairs):
            rev_slide = _render_revision_pair_slide(
                prs=prs,
                blank_layout=blank_layout,
                logo_path=logo_path,
                institution_name=inst_name,
                breadcrumb=f"{course_code}  •  Revision Brief  •  {primary_topic_label}",
                pair=pair,
                pair_idx=p_idx,
                total_pairs=len(pairs),
            )
            footer_slides.append((rev_slide, pair[0]["topic"].get("title", primary_topic_label)))
    else:
        for unit in selected_units:
            topics = unit.get("topics", [])
            if not topics:
                continue
            unit_num = unit.get("unit_number", 1)
            unit_title = unit.get("title", "Unit")

            if use_dividers:
                div_slide = prs.slides.add_slide(blank_layout)
                _add_content_chrome(div_slide, logo_path, inst_name, f"{course_code} — {course_title}  |  Section Overview")

                _add_elevated_card(div_slide, MARGIN_X, 1.80, CONTENT_WIDTH, 3.85, SLATE_TINT, NAVY_PRIMARY)
                _add_rect(div_slide, MARGIN_X + 0.45, 2.18, 1.65, 0.42, MINT_BG, line_color=MINT_BORDER, rounded=True)
                _add_textbox(
                    div_slide,
                    MARGIN_X + 0.45,
                    2.20,
                    1.65,
                    0.38,
                    f"UNIT {unit_num}",
                    font_size=12,
                    bold=True,
                    color=EMERALD_DEEP,
                    align=PP_ALIGN.CENTER,
                    valign=MSO_ANCHOR.MIDDLE,
                )
                _add_textbox(
                    div_slide,
                    MARGIN_X + 0.45,
                    2.80,
                    CONTENT_WIDTH - 0.9,
                    1.20,
                    unit_title,
                    font_size=30,
                    bold=True,
                    color=NAVY_DEEP,
                    font_name=FONT_HEADING,
                )
                topic_names = "  •  ".join(t.get("title", "") for t in topics[:4])
                if len(topics) > 4:
                    topic_names += f"  (+{len(topics) - 4} more)"
                _add_textbox(
                    div_slide,
                    MARGIN_X + 0.45,
                    4.20,
                    CONTENT_WIDTH - 0.9,
                    0.9,
                    f"Covered Topics ({len(topics)}): {topic_names}",
                    font_size=13,
                    color=TEXT_BODY,
                )
                _set_speaker_notes(div_slide, f"Unit {unit_num}: {unit_title}\nTopics: {topic_names}")
                footer_slides.append((div_slide, topics[0].get("title", unit_title)))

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
                            breadcrumb=f"{course_code}  •  Unit {unit_num}: {unit_title}  •  {topic_title}",
                            heading=heading,
                            badge_label=sp_label,
                            bullets=b_chunk,
                            start_index=running_idx,
                            callout_title="Lab Check / Formula" if preset == "lab_briefing" else "Formula / Key Reference",
                            callout_text=formula_or_note if (show_callout and is_last_page) else "",
                            speaker_notes=full_speaker_note,
                            image_paths=sp_images if page_idx == 0 else None,
                            step_prefix="STEP" if preset == "lab_briefing" else "",
                        )
                        running_idx += len(b_chunk)
                        footer_slides.append((slide, topic_title))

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
                step_prefix="STEP" if preset == "lab_briefing" else "",
            )
            running_idx += len(b_chunk)
            footer_slides.append((slide, primary_topic_label))

    # ------------------------------------------------------------------
    # 5. Preset-Specific Closing Slide
    # ------------------------------------------------------------------
    if use_summary:
        sum_slide = prs.slides.add_slide(blank_layout)
        closing_bc = {
            "full_lecture": "Lecture Summary & Q&A",
            "revision": "Rapid-Recall Formula Sheet",
            "lab_briefing": "Hands-On Lab Steps & Checklist",
        }[preset]
        closing_heading = {
            "full_lecture": "Key Takeaways & Discussion",
            "revision": "Exam Rapid-Recall & Formula Sheet",
            "lab_briefing": "Hands-On Lab Execution Checklist",
        }[preset]
        left_card_title = {
            "full_lecture": "Concepts Covered in This Session",
            "revision": "Key Equations & Memory Anchors",
            "lab_briefing": "Lab Milestones to Verify",
        }[preset]

        _add_content_chrome(sum_slide, logo_path, inst_name, f"{course_code} — {course_title}  |  {closing_bc}")
        _add_textbox(
            sum_slide,
            MARGIN_X,
            0.96,
            CONTENT_WIDTH,
            0.48,
            closing_heading,
            font_size=22,
            bold=True,
            color=NAVY_DEEP,
            font_name=FONT_HEADING,
        )

        _add_elevated_card(sum_slide, MARGIN_X, 1.64, 7.35, 5.05, CARD_WHITE, NAVY_PRIMARY)
        _add_rect(sum_slide, MARGIN_X + 0.08, 1.64, 7.27, 0.50, NAVY_PRIMARY)
        _add_textbox(
            sum_slide,
            MARGIN_X + 0.24,
            1.70,
            6.95,
            0.38,
            left_card_title,
            font_size=13,
            bold=True,
            color=CARD_WHITE,
            valign=MSO_ANCHOR.MIDDLE,
        )

        topic_box = sum_slide.shapes.add_textbox(Inches(MARGIN_X + 0.24), Inches(2.28), Inches(6.9), Inches(4.25))
        tf = topic_box.text_frame
        tf.word_wrap = True
        for idx, item in enumerate(all_subpoints[:8]):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.space_after = Pt(7)
            r = p.add_run()
            sp = item["sp"]
            if preset == "revision" and sp.get("formula_or_note"):
                r.text = f"◆  {sp.get('label')}: {sp.get('formula_or_note')}"
            elif preset == "lab_briefing":
                r.text = f"[ ]  Step {idx + 1}: {sp.get('slide_title') or sp.get('label', '')}"
            else:
                r.text = f"■  {sp.get('slide_title') or sp.get('label', '')}"
            r.font.name = FONT_BODY
            r.font.size = Pt(12)
            r.font.color.rgb = TEXT_BODY

        right_left = MARGIN_X + 7.62
        right_w = CONTENT_WIDTH - 7.62
        _add_elevated_card(sum_slide, right_left, 1.64, right_w, 5.05, MINT_BG, EMERALD_ACCENT)
        _add_textbox(
            sum_slide,
            right_left + 0.26,
            1.86,
            right_w - 0.42,
            0.38,
            "Lab Submission & Notes" if preset == "lab_briefing" else "Faculty Notes & Next Steps",
            font_size=14,
            bold=True,
            color=EMERALD_DEEP,
        )
        default_closing = {
            "full_lecture": (
                "• Review today's selected concepts and derivations.\n"
                "• Attempt tutorial problems before next session.\n"
                "• Office hours & Q&A available after lecture."
            ),
            "revision": (
                "• Drill every highlighted formula on this sheet.\n"
                "• Compare trade-offs & edge cases across units.\n"
                "• Solve past-paper questions under timed conditions."
            ),
            "lab_briefing": (
                "• Complete each checklist step in your local IDE.\n"
                "• Verify outputs against sample test cases.\n"
                "• Submit code + screenshots before lab deadline."
            ),
        }[preset]
        notes_text = (custom_notes or "").strip() or default_closing
        _add_textbox(
            sum_slide,
            right_left + 0.26,
            2.38,
            right_w - 0.42,
            4.05,
            notes_text,
            font_size=12,
            color=NAVY_DEEP,
        )
        _set_speaker_notes(
            sum_slide,
            f"{closing_heading}\nPreset: {preset_badges[preset]}\nNotes: {notes_text}",
        )
        footer_slides.append((sum_slide, primary_topic_label))

    # Apply tightened executive footer across every content slide
    total_slides = len(prs.slides)
    for idx, slide in enumerate(prs.slides, start=1):
        for target_slide, slide_topic in footer_slides:
            if slide is target_slide:
                _add_locked_footer(
                    slide=slide,
                    slide_num=idx,
                    total_slides=total_slides,
                    department=department,
                    course_code=course_code,
                    topic_label=slide_topic,
                    faculty_name=faculty_name,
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
    institution_name: str = "Apex Institute of Engineering & Technology",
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
