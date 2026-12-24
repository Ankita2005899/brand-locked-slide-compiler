"""Brand-Locked PowerPoint (.pptx) Lecture Compiler.

Compiles downloadable widescreen (16:9) lecture decks on a crisp white canvas
(#FFFFFF) with a clean blue header bar (#2563EB), subtle faint-green accent
callout strips (#ECFDF5 / #10B981), centered title logo, top-right content
logos, overflow-safe bullet pagination, locked institutional footer, and full
speaker notes on every slide.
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
MARGIN_X = 0.6
CONTENT_WIDTH = SLIDE_WIDTH_IN - 2 * MARGIN_X

FONT_HEADING = "Calibri"
FONT_BODY = "Calibri"

# Brand-locked palette
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)          # #FFFFFF crisp white canvas
HEADER_BLUE_RGB = RGBColor(0x25, 0x63, 0xEB)    # #2563EB clean blue header bar
BLUE_DARK_RGB = RGBColor(0x1D, 0x4E, 0xD8)      # #1D4ED8 subtle dark blue accent
BLUE_SOFT_RGB = RGBColor(0xEF, 0xF6, 0xFF)      # #EFF6FF light blue tint
GREEN_FILL_RGB = RGBColor(0xEC, 0xFD, 0xF5)     # #ECFDF5 faint-green callout surface
GREEN_ACCENT_RGB = RGBColor(0x10, 0xB9, 0x81)   # #10B981 emerald accent strip
GREEN_DARK_RGB = RGBColor(0x06, 0x5F, 0x46)     # #065F46 high-contrast green label
TEXT_RGB = RGBColor(0x1E, 0x29, 0x3B)           # #1E293B slate body ink
MUTED_RGB = RGBColor(0x64, 0x74, 0x8B)          # #64748B muted caption ink
BORDER_RGB = RGBColor(0xCB, 0xD5, 0xE1)         # #CBD5E1 clean card hairline

# Overflow guards for 15pt Calibri across ~11.3 in bullet text width
CHARS_PER_LINE = 86
MAX_LINES_PER_BULLET = 3
MAX_LINES_WITH_CALLOUT = 10
MAX_LINES_NO_CALLOUT = 13


def _fit_image_box(logo_path: Path, max_width: float, max_height: float) -> tuple[float, float]:
    """Return (width_in, height_in) preserving the logo's aspect ratio."""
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
    color: RGBColor = TEXT_RGB,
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


def _place_logo(
    slide: Any,
    logo_path: Path | None,
    left: float,
    top: float,
    max_width: float,
    max_height: float,
    center_in_box: bool = True,
) -> None:
    if not logo_path or not logo_path.exists():
        return
    w, h = _fit_image_box(logo_path, max_width, max_height)
    x = left + (max_width - w) / 2 if center_in_box else left
    y = top + (max_height - h) / 2 if center_in_box else top
    slide.shapes.add_picture(str(logo_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))


def _set_speaker_notes(slide: Any, notes_text: str) -> None:
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = (notes_text or "").strip()


def _estimate_lines(text: str, chars_per_line: int = CHARS_PER_LINE) -> int:
    cleaned = " ".join((text or "").split())
    if not cleaned:
        return 1
    return max(1, math.ceil(len(cleaned) / chars_per_line))


def _truncate_bullet(text: str, max_lines: int = MAX_LINES_PER_BULLET, chars_per_line: int = CHARS_PER_LINE) -> str:
    cleaned = " ".join((text or "").split())
    max_chars = max_lines * chars_per_line
    if len(cleaned) <= max_chars:
        return cleaned
    clipped = cleaned[: max_chars - 1].rsplit(" ", 1)[0].rstrip(" ,;:")
    return (clipped or cleaned[: max_chars - 1]) + "…"


def _paginate_bullets(
    bullets: list[str],
    max_bullets_per_slide: int = 5,
    has_callout: bool = False,
) -> list[list[str]]:
    """Split bullets across continuation slides when count or line height would overflow."""
    cleaned_bullets = [_truncate_bullet(b) for b in bullets if (b or "").strip()]
    if not cleaned_bullets:
        return [[]]

    line_budget = MAX_LINES_WITH_CALLOUT if has_callout else MAX_LINES_NO_CALLOUT
    pages: list[list[str]] = []
    current_page: list[str] = []
    current_lines = 0

    for bullet in cleaned_bullets:
        b_lines = _estimate_lines(bullet)
        exceeds_count = len(current_page) >= max_bullets_per_slide
        exceeds_lines = current_page and (current_lines + b_lines > line_budget)
        if exceeds_count or exceeds_lines:
            pages.append(current_page)
            current_page = [bullet]
            current_lines = b_lines
        else:
            current_page.append(bullet)
            current_lines += b_lines

    if current_page:
        pages.append(current_page)
    return pages


def _add_content_chrome(
    slide: Any,
    logo_path: Path | None,
    institution_name: str,
    header_subtitle: str,
) -> None:
    """Apply crisp white canvas (#FFFFFF), #2563EB header bar, and exact top-right logo."""
    _add_rect(slide, 0, 0, SLIDE_WIDTH_IN, SLIDE_HEIGHT_IN, WHITE_RGB)
    _add_rect(slide, 0, 0, SLIDE_WIDTH_IN, 0.82, HEADER_BLUE_RGB)
    _add_rect(slide, 0, 0.82, SLIDE_WIDTH_IN, 0.05, GREEN_ACCENT_RGB)

    # Top-right corner logo container (exact top-right alignment within header)
    has_logo = bool(logo_path and logo_path.exists())
    if has_logo:
        badge_size = 0.64
        badge_left = SLIDE_WIDTH_IN - MARGIN_X - badge_size
        badge_top = 0.09
        _add_rect(slide, badge_left, badge_top, badge_size, badge_size, WHITE_RGB, rounded=True)
        _place_logo(slide, logo_path, badge_left + 0.04, badge_top + 0.04, badge_size - 0.08, badge_size - 0.08)

    text_width = CONTENT_WIDTH - (0.85 if has_logo else 0.0)
    _add_textbox(
        slide,
        MARGIN_X,
        0.1,
        text_width,
        0.26,
        institution_name.upper(),
        font_size=10,
        bold=True,
        color=GREEN_FILL_RGB,
    )
    _add_textbox(
        slide,
        MARGIN_X,
        0.37,
        text_width,
        0.36,
        header_subtitle,
        font_size=13,
        bold=True,
        color=WHITE_RGB,
    )


def _add_locked_footer(
    slide: Any,
    slide_num: int,
    total_slides: int,
    department: str,
    course_code: str,
    topic_name: str,
    faculty_name: str,
) -> None:
    """Render locked footer: Department | Course Code | Topic | Faculty Name + Slide N / Total."""
    _add_rect(slide, MARGIN_X, 6.98, CONTENT_WIDTH, 0.02, BORDER_RGB)
    _add_rect(slide, MARGIN_X, 6.98, 1.4, 0.02, GREEN_ACCENT_RGB)
    footer_label = f"{department} | {course_code} | {topic_name} | {faculty_name}"
    _add_textbox(
        slide,
        MARGIN_X,
        7.04,
        CONTENT_WIDTH - 1.15,
        0.32,
        footer_label,
        font_size=9,
        color=MUTED_RGB,
    )
    _add_textbox(
        slide,
        SLIDE_WIDTH_IN - MARGIN_X - 1.05,
        7.04,
        1.05,
        0.32,
        f"{slide_num} / {total_slides}",
        font_size=9,
        bold=True,
        color=HEADER_BLUE_RGB,
        align=PP_ALIGN.RIGHT,
    )


def _add_callout_strip(
    slide: Any,
    top: float,
    height: float,
    label: str,
    text: str,
) -> None:
    """Render faint-green accent strip (#ECFDF5 / #10B981) for formulas or key notes."""
    _add_rect(
        slide,
        MARGIN_X,
        top,
        CONTENT_WIDTH,
        height,
        GREEN_FILL_RGB,
        line_color=GREEN_ACCENT_RGB,
        line_pt=1.0,
        rounded=True,
    )
    _add_rect(slide, MARGIN_X, top, 0.12, height, GREEN_ACCENT_RGB)
    _add_textbox(
        slide,
        MARGIN_X + 0.24,
        top + 0.06,
        CONTENT_WIDTH - 0.36,
        0.24,
        label.upper(),
        font_size=9,
        bold=True,
        color=GREEN_DARK_RGB,
    )
    _add_textbox(
        slide,
        MARGIN_X + 0.24,
        top + 0.29,
        CONTENT_WIDTH - 0.36,
        max(0.38, height - 0.35),
        text,
        font_size=13,
        bold=True,
        color=TEXT_RGB,
        valign=MSO_ANCHOR.MIDDLE,
    )


def _build_bullet_slide(
    prs: Presentation,
    blank_layout: Any,
    logo_path: Path | None,
    institution_name: str,
    breadcrumb: str,
    slide_title: str,
    badge_label: str,
    bullets: list[str],
    bullet_start_num: int,
    formula_or_note: str,
    speaker_notes: str,
) -> Any:
    slide = prs.slides.add_slide(blank_layout)
    _add_content_chrome(slide, logo_path, institution_name, breadcrumb)

    title_width = CONTENT_WIDTH - (2.45 if badge_label else 0.0)
    _add_textbox(
        slide,
        MARGIN_X,
        1.02,
        title_width,
        0.58,
        slide_title,
        font_size=23,
        bold=True,
        color=HEADER_BLUE_RGB,
        font_name=FONT_HEADING,
        valign=MSO_ANCHOR.MIDDLE,
    )

    if badge_label:
        badge_left = SLIDE_WIDTH_IN - MARGIN_X - 2.3
        _add_rect(
            slide,
            badge_left,
            1.1,
            2.3,
            0.38,
            GREEN_FILL_RGB,
            line_color=GREEN_ACCENT_RGB,
            line_pt=1.0,
            rounded=True,
        )
        _add_textbox(
            slide,
            badge_left + 0.06,
            1.12,
            2.18,
            0.34,
            badge_label,
            font_size=10,
            bold=True,
            color=GREEN_DARK_RGB,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
        )

    has_callout = bool((formula_or_note or "").strip())
    card_top = 1.72
    callout_height = 0.9 if has_callout else 0.0
    callout_gap = 0.18 if has_callout else 0.0
    card_height = 6.82 - card_top - callout_height - callout_gap

    _add_rect(
        slide,
        MARGIN_X,
        card_top,
        CONTENT_WIDTH,
        card_height,
        WHITE_RGB,
        line_color=BORDER_RGB,
        line_pt=1.0,
        rounded=True,
    )
    _add_rect(slide, MARGIN_X, card_top, 0.1, card_height, HEADER_BLUE_RGB)

    count = max(1, len(bullets))
    pad_y = 0.2
    row_gap = 0.12
    row_h = min(1.05, (card_height - 2 * pad_y - row_gap * (count - 1)) / count)

    for idx, bullet_text in enumerate(bullets):
        by = card_top + pad_y + idx * (row_h + row_gap)
        marker_size = 0.32
        _add_rect(
            slide,
            MARGIN_X + 0.26,
            by + (row_h - marker_size) / 2,
            marker_size,
            marker_size,
            BLUE_SOFT_RGB,
            line_color=HEADER_BLUE_RGB,
            line_pt=1.0,
            rounded=True,
        )
        _add_textbox(
            slide,
            MARGIN_X + 0.26,
            by + (row_h - marker_size) / 2,
            marker_size,
            marker_size,
            str(bullet_start_num + idx),
            font_size=11,
            bold=True,
            color=HEADER_BLUE_RGB,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
        )
        _add_textbox(
            slide,
            MARGIN_X + 0.72,
            by,
            CONTENT_WIDTH - 0.88,
            row_h,
            bullet_text,
            font_size=15,
            color=TEXT_RGB,
            valign=MSO_ANCHOR.MIDDLE,
        )

    if has_callout:
        _add_callout_strip(
            slide,
            card_top + card_height + callout_gap,
            callout_height,
            "Formula / Key Callout",
            formula_or_note.strip(),
        )

    _set_speaker_notes(slide, speaker_notes)
    return slide


def compile_lecture_pptx(
    institution: dict[str, Any],
    course: dict[str, Any],
    selected_units: list[dict[str, Any]],
    lecture_title: str,
    instructor_name: str,
    lecture_date: str,
    logo_path: Path | None = None,
    include_agenda: bool = True,
    include_unit_dividers: bool = True,
    include_summary: bool = True,
    include_details: bool = True,
    max_bullets_per_slide: int = 5,
    custom_notes: str = "",
    custom_bullets: list[str] | None = None,
) -> BytesIO:
    """Compile selected units/topics/sub-points and optional custom bullets into a 16:9 .pptx."""
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_WIDTH_IN)
    prs.slide_height = Inches(SLIDE_HEIGHT_IN)
    blank_layout = prs.slide_layouts[6]

    inst_name = institution.get("name", "Apex Institute of Engineering & Technology")
    department = course.get("department") or institution.get("department", "Department of Engineering")
    course_code = course.get("course_code") or course.get("code", "COURSE")
    course_title = course.get("title", "Course Title")
    semester = course.get("semester", "")
    faculty_name = (instructor_name or "").strip() or "Faculty Member"
    cleaned_custom_bullets = [b.strip() for b in (custom_bullets or []) if (b or "").strip()]

    # Flatten selected sub-points for overview, stats, and footer topic metadata
    all_subpoints: list[dict[str, Any]] = []
    topic_titles: list[str] = []
    for unit in selected_units:
        for topic in unit.get("topics", []):
            subpoints = topic.get("subpoints", [])
            if subpoints:
                topic_titles.append(topic.get("title", "Topic"))
            for sp in subpoints:
                all_subpoints.append({"unit": unit, "topic": topic, "sp": sp})

    primary_topic_name = topic_titles[0] if len(topic_titles) == 1 else (lecture_title.strip() or course_title)

    # 1. Title Slide (crisp white canvas + #2563EB header bar + centered logo + #ECFDF5/#10B981 strip)
    title_slide = prs.slides.add_slide(blank_layout)
    _add_rect(title_slide, 0, 0, SLIDE_WIDTH_IN, SLIDE_HEIGHT_IN, WHITE_RGB)
    _add_rect(title_slide, 0, 0, SLIDE_WIDTH_IN, 0.95, HEADER_BLUE_RGB)
    _add_rect(title_slide, 0, 0.95, SLIDE_WIDTH_IN, 0.06, GREEN_ACCENT_RGB)

    _add_textbox(
        title_slide,
        MARGIN_X,
        0.14,
        CONTENT_WIDTH,
        0.32,
        inst_name.upper(),
        font_size=12,
        bold=True,
        color=WHITE_RGB,
        align=PP_ALIGN.CENTER,
    )
    _add_textbox(
        title_slide,
        MARGIN_X,
        0.48,
        CONTENT_WIDTH,
        0.34,
        department,
        font_size=12,
        color=GREEN_FILL_RGB,
        align=PP_ALIGN.CENTER,
    )

    # Centered Logo on Title Slide
    if logo_path and logo_path.exists():
        logo_box_w = 1.65
        logo_left = (SLIDE_WIDTH_IN - logo_box_w) / 2
        _add_rect(
            title_slide,
            logo_left,
            1.28,
            logo_box_w,
            logo_box_w,
            WHITE_RGB,
            line_color=BORDER_RGB,
            line_pt=1.0,
            rounded=True,
        )
        _place_logo(title_slide, logo_path, logo_left + 0.12, 1.4, logo_box_w - 0.24, logo_box_w - 0.24)
        title_top = 3.12
    else:
        title_top = 2.0

    # Course badge pill centered
    badge_w = 3.4
    _add_rect(
        title_slide,
        (SLIDE_WIDTH_IN - badge_w) / 2,
        title_top,
        badge_w,
        0.42,
        BLUE_SOFT_RGB,
        line_color=HEADER_BLUE_RGB,
        line_pt=1.0,
        rounded=True,
    )
    _add_textbox(
        title_slide,
        (SLIDE_WIDTH_IN - badge_w) / 2,
        title_top + 0.03,
        badge_w,
        0.36,
        f"{course_code}  •  {semester}" if semester else course_code,
        font_size=12,
        bold=True,
        color=HEADER_BLUE_RGB,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
    )

    _add_textbox(
        title_slide,
        1.0,
        title_top + 0.58,
        SLIDE_WIDTH_IN - 2.0,
        1.15,
        lecture_title.strip() or course_title,
        font_size=32,
        bold=True,
        color=TEXT_RGB,
        align=PP_ALIGN.CENTER,
        font_name=FONT_HEADING,
    )
    _add_textbox(
        title_slide,
        1.0,
        title_top + 1.72,
        SLIDE_WIDTH_IN - 2.0,
        0.42,
        course_title,
        font_size=16,
        color=MUTED_RGB,
        align=PP_ALIGN.CENTER,
    )

    # Faint-green metadata strip near bottom of Title Slide
    _add_callout_strip(
        title_slide,
        5.92,
        0.86,
        "Lecture Session",
        f"Faculty: {faculty_name}   |   Date: {lecture_date.strip() or 'Academic Term'}   |   {len(all_subpoints)} Sub-point(s) Selected",
    )
    _set_speaker_notes(
        title_slide,
        f"Title Slide — {course_code}: {course_title}\n"
        f"Department: {department}\n"
        f"Faculty: {faculty_name}\n"
        f"Covered Topics: {', '.join(topic_titles) if topic_titles else primary_topic_name}",
    )

    # Track content slides alongside their topic name for locked per-slide footers
    slide_records: list[tuple[Any, str]] = []

    # 2. Agenda Slide(s)
    if include_agenda and all_subpoints:
        agenda_pages = [all_subpoints[i : i + 6] for i in range(0, len(all_subpoints), 6)]
        for page_idx, chunk in enumerate(agenda_pages):
            slide = prs.slides.add_slide(blank_layout)
            _add_content_chrome(slide, logo_path, inst_name, f"{course_code} — {course_title}  |  Lecture Roadmap")
            suffix = f" ({page_idx + 1}/{len(agenda_pages)})" if len(agenda_pages) > 1 else ""
            _add_textbox(
                slide,
                MARGIN_X,
                1.02,
                CONTENT_WIDTH,
                0.5,
                f"Lecture Agenda & Covered Sub-points{suffix}",
                font_size=23,
                bold=True,
                color=HEADER_BLUE_RGB,
                font_name=FONT_HEADING,
            )

            start_num = page_idx * 6 + 1
            agenda_notes_lines = ["Lecture Agenda Overview:"]
            for idx, item in enumerate(chunk):
                unit = item["unit"]
                topic = item["topic"]
                sp = item["sp"]
                y = 1.66 + idx * 0.84
                _add_rect(slide, MARGIN_X, y, CONTENT_WIDTH, 0.72, WHITE_RGB, line_color=BORDER_RGB, rounded=True)
                _add_rect(slide, MARGIN_X + 0.14, y + 0.14, 0.44, 0.44, HEADER_BLUE_RGB, rounded=True)
                _add_textbox(
                    slide,
                    MARGIN_X + 0.14,
                    y + 0.16,
                    0.44,
                    0.4,
                    f"{start_num + idx:02d}",
                    font_size=12,
                    bold=True,
                    color=WHITE_RGB,
                    align=PP_ALIGN.CENTER,
                    valign=MSO_ANCHOR.MIDDLE,
                )
                sp_heading = sp.get("slide_title") or sp.get("label", "Concept")
                _add_textbox(
                    slide,
                    MARGIN_X + 0.74,
                    y + 0.08,
                    8.9,
                    0.32,
                    sp_heading,
                    font_size=14,
                    bold=True,
                    color=TEXT_RGB,
                )
                _add_textbox(
                    slide,
                    MARGIN_X + 0.74,
                    y + 0.39,
                    8.9,
                    0.26,
                    f"Unit {unit.get('unit_number', '')}: {topic.get('title', '')}",
                    font_size=10,
                    color=MUTED_RGB,
                )
                _add_rect(
                    slide,
                    SLIDE_WIDTH_IN - MARGIN_X - 2.15,
                    y + 0.18,
                    2.0,
                    0.36,
                    GREEN_FILL_RGB,
                    line_color=GREEN_ACCENT_RGB,
                    line_pt=0.75,
                    rounded=True,
                )
                _add_textbox(
                    slide,
                    SLIDE_WIDTH_IN - MARGIN_X - 2.15,
                    y + 0.2,
                    2.0,
                    0.32,
                    sp.get("label", "Sub-point"),
                    font_size=10,
                    bold=True,
                    color=GREEN_DARK_RGB,
                    align=PP_ALIGN.CENTER,
                    valign=MSO_ANCHOR.MIDDLE,
                )
                agenda_notes_lines.append(f"{start_num + idx}. {sp_heading} ({topic.get('title', '')})")

            _set_speaker_notes(slide, "\n".join(agenda_notes_lines))
            slide_records.append((slide, primary_topic_name))

    # 3. Unit Divider + Sub-point Slides (with automatic overflow splitting)
    for unit in selected_units:
        topics = unit.get("topics", [])
        if not topics:
            continue
        unit_num = unit.get("unit_number", 1)
        unit_title = unit.get("title", "Unit")

        if include_unit_dividers:
            div_slide = prs.slides.add_slide(blank_layout)
            _add_content_chrome(div_slide, logo_path, inst_name, f"{course_code}  •  Unit {unit_num} Overview")
            _add_rect(
                div_slide,
                MARGIN_X,
                1.55,
                1.75,
                0.44,
                GREEN_FILL_RGB,
                line_color=GREEN_ACCENT_RGB,
                line_pt=1.0,
                rounded=True,
            )
            _add_textbox(
                div_slide,
                MARGIN_X,
                1.57,
                1.75,
                0.4,
                f"UNIT {unit_num}",
                font_size=13,
                bold=True,
                color=GREEN_DARK_RGB,
                align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE,
            )
            _add_textbox(
                div_slide,
                MARGIN_X,
                2.25,
                CONTENT_WIDTH,
                1.4,
                unit_title,
                font_size=32,
                bold=True,
                color=TEXT_RGB,
                font_name=FONT_HEADING,
            )
            topic_summary = "  •  ".join(t.get("title", "") for t in topics[:4])
            if len(topics) > 4:
                topic_summary += f"  (+{len(topics) - 4} more)"
            _add_callout_strip(
                div_slide,
                4.25,
                1.05,
                f"Topics in Unit {unit_num}",
                topic_summary,
            )
            _set_speaker_notes(
                div_slide,
                f"Unit {unit_num}: {unit_title}\nTopics covered: {', '.join(t.get('title', '') for t in topics)}",
            )
            slide_records.append((div_slide, topics[0].get("title", unit_title)))

        for topic in topics:
            topic_title = topic.get("title", "Topic")
            for sp in topic.get("subpoints", []):
                raw_bullets = sp.get("bullets") or ([sp["text"]] if sp.get("text") else [])
                formula_or_note = (sp.get("formula_or_note") or "").strip()
                show_callout = bool(formula_or_note) and include_details
                bullet_pages = _paginate_bullets(
                    raw_bullets,
                    max_bullets_per_slide=max_bullets_per_slide,
                    has_callout=show_callout,
                )

                base_title = (sp.get("slide_title") or sp.get("label") or topic_title).strip()
                sp_label = (sp.get("label") or "").strip()
                notes_parts = [f"Topic: {topic_title}", f"Sub-point: {sp_label or base_title}"]
                if formula_or_note:
                    notes_parts.append(f"Formula / Reference Note:\n{formula_or_note}")
                if topic.get("learning_objective"):
                    notes_parts.append(f"Learning Objective: {topic['learning_objective']}")
                full_speaker_notes = "\n\n".join(notes_parts)

                running_idx = 1
                for page_idx, b_chunk in enumerate(bullet_pages):
                    heading = base_title if page_idx == 0 else f"{base_title} (cont. {page_idx + 1}/{len(bullet_pages)})"
                    is_last_page = page_idx == len(bullet_pages) - 1
                    slide = _build_bullet_slide(
                        prs=prs,
                        blank_layout=blank_layout,
                        logo_path=logo_path,
                        institution_name=inst_name,
                        breadcrumb=f"{course_code}  •  Unit {unit_num}: {topic_title}",
                        slide_title=heading,
                        badge_label=sp_label,
                        bullets=b_chunk,
                        bullet_start_num=running_idx,
                        formula_or_note=formula_or_note if (show_callout and is_last_page) else "",
                        speaker_notes=full_speaker_notes,
                    )
                    running_idx += len(b_chunk)
                    slide_records.append((slide, topic_title))

    # 4. Optional Custom Bullets Slide(s)
    if cleaned_custom_bullets:
        custom_pages = _paginate_bullets(
            cleaned_custom_bullets,
            max_bullets_per_slide=max_bullets_per_slide,
            has_callout=bool(custom_notes.strip()),
        )
        running_idx = 1
        for page_idx, b_chunk in enumerate(custom_pages):
            heading = "Additional Faculty Points" if page_idx == 0 else f"Additional Faculty Points (cont. {page_idx + 1}/{len(custom_pages)})"
            is_last_page = page_idx == len(custom_pages) - 1
            slide = _build_bullet_slide(
                prs=prs,
                blank_layout=blank_layout,
                logo_path=logo_path,
                institution_name=inst_name,
                breadcrumb=f"{course_code}  •  Faculty Additions",
                slide_title=heading,
                badge_label="Custom Points",
                bullets=b_chunk,
                bullet_start_num=running_idx,
                formula_or_note=custom_notes.strip() if is_last_page else "",
                speaker_notes=f"Custom faculty bullets for {primary_topic_name}.\n\n{custom_notes.strip()}".strip(),
            )
            running_idx += len(b_chunk)
            slide_records.append((slide, primary_topic_name))

    # 5. Summary & Q&A Slide
    if include_summary:
        sum_slide = prs.slides.add_slide(blank_layout)
        _add_content_chrome(sum_slide, logo_path, inst_name, f"{course_code} — {course_title}  |  Lecture Summary")
        _add_textbox(
            sum_slide,
            MARGIN_X,
            1.02,
            CONTENT_WIDTH,
            0.5,
            "Key Takeaways & Discussion",
            font_size=23,
            bold=True,
            color=HEADER_BLUE_RGB,
            font_name=FONT_HEADING,
        )

        _add_rect(sum_slide, MARGIN_X, 1.68, 7.6, 4.95, WHITE_RGB, line_color=BORDER_RGB, rounded=True)
        _add_rect(sum_slide, MARGIN_X, 1.68, 7.6, 0.5, HEADER_BLUE_RGB)
        _add_textbox(
            sum_slide,
            MARGIN_X + 0.2,
            1.73,
            7.2,
            0.4,
            "Concepts Covered in This Session",
            font_size=14,
            bold=True,
            color=WHITE_RGB,
            valign=MSO_ANCHOR.MIDDLE,
        )

        topic_box = sum_slide.shapes.add_textbox(Inches(MARGIN_X + 0.22), Inches(2.32), Inches(7.15), Inches(4.1))
        tf = topic_box.text_frame
        tf.word_wrap = True
        for idx, item in enumerate(all_subpoints[:9]):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.space_after = Pt(7)
            r = p.add_run()
            sp = item["sp"]
            r.text = f"■  {sp.get('slide_title') or sp.get('label', '')}"
            r.font.name = FONT_BODY
            r.font.size = Pt(12)
            r.font.color.rgb = TEXT_RGB
        if len(all_subpoints) > 9:
            p = tf.add_paragraph()
            r = p.add_run()
            r.text = f"...and {len(all_subpoints) - 9} additional concept(s)."
            r.font.name = FONT_BODY
            r.font.size = Pt(11)
            r.font.italic = True
            r.font.color.rgb = MUTED_RGB

        _add_rect(
            sum_slide,
            MARGIN_X + 7.9,
            1.68,
            CONTENT_WIDTH - 7.9,
            4.95,
            GREEN_FILL_RGB,
            line_color=GREEN_ACCENT_RGB,
            line_pt=1.25,
            rounded=True,
        )
        _add_rect(sum_slide, MARGIN_X + 7.9, 1.68, 0.12, 4.95, GREEN_ACCENT_RGB)
        _add_textbox(
            sum_slide,
            MARGIN_X + 8.16,
            1.88,
            CONTENT_WIDTH - 8.32,
            0.4,
            "Faculty Notes & Next Steps",
            font_size=15,
            bold=True,
            color=GREEN_DARK_RGB,
        )
        notes_text = (custom_notes or "").strip() or (
            "• Review today's selected equations and key takeaways.\n"
            "• Complete tutorial exercises before the next lecture.\n"
            "• Office hours & Q&A available after session."
        )
        _add_textbox(
            sum_slide,
            MARGIN_X + 8.16,
            2.4,
            CONTENT_WIDTH - 8.32,
            3.95,
            notes_text,
            font_size=12,
            color=TEXT_RGB,
        )
        _set_speaker_notes(
            sum_slide,
            f"Summary Slide — {primary_topic_name}\n\n{notes_text}",
        )
        slide_records.append((sum_slide, primary_topic_name))

    # Apply locked footer & exact slide numbers across all slides
    total_slides = len(prs.slides)
    _add_locked_footer(title_slide, 1, total_slides, department, course_code, primary_topic_name, faculty_name)
    for idx, (slide, topic_name) in enumerate(slide_records, start=2):
        _add_locked_footer(slide, idx, total_slides, department, course_code, topic_name, faculty_name)

    output = BytesIO()
    prs.save(output)
    output.seek(0)
    return output


def compile_topic_pptx(
    selected_topic: dict[str, Any],
    faculty_name: str,
    selected_subpoints: list[dict[str, Any]],
    custom_bullets: list[str] | None = None,
    course: dict[str, Any] | None = None,
    institution: dict[str, Any] | None = None,
    unit_number: int = 1,
    unit_title: str = "Selected Unit",
    lecture_date: str = "",
    logo_path: Path | None = None,
    custom_notes: str = "",
) -> BytesIO:
    """Convenience entry point taking a selected topic, faculty name, sub-points, and custom bullets."""
    inst_cfg = institution or {"name": "Apex Institute of Engineering & Technology"}
    course_cfg = course or {
        "course_code": "ENG101",
        "title": selected_topic.get("title", "Engineering Lecture"),
        "semester": "Academic Term",
        "department": "Department of Engineering",
    }
    topic_payload = {**selected_topic, "subpoints": selected_subpoints}
    unit_payload = {"unit_number": unit_number, "title": unit_title, "topics": [topic_payload]}
    return compile_lecture_pptx(
        institution=inst_cfg,
        course=course_cfg,
        selected_units=[unit_payload],
        lecture_title=selected_topic.get("title", course_cfg.get("title", "Lecture")),
        instructor_name=faculty_name,
        lecture_date=lecture_date,
        logo_path=logo_path,
        custom_notes=custom_notes,
        custom_bullets=custom_bullets,
    )
