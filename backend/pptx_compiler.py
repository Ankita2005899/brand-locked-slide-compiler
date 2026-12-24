"""Brand-Locked PowerPoint (.pptx) Lecture Compiler.

Compiles a downloadable 16:9 .pptx deck with:
- Crisp white slide canvas (#FFFFFF)
- Clean blue header bar (#2563EB)
- Subtle faint-green accent strip (#ECFDF5 fill / #10B981 border) for callouts & formulas
- assets/college_logo.png centered on the Title Slide and in the exact top-right corner of content slides
- Clean system sans-serif typography (Calibri), consistent margins, slide numbers, and locked footer:
  Department | Course Code | Topic | Faculty Name
- Automatic overflow prevention via line-budget continuation slide splitting & long-bullet truncation
- Full formula_or_note / reference speaker notes on every slide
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

MARGIN_X = 0.6
CONTENT_WIDTH = SLIDE_WIDTH_IN - 2 * MARGIN_X  # 12.133 inches

FONT_HEADING = "Calibri"
FONT_BODY = "Calibri"

# Brand-locked palette
CANVAS_WHITE = RGBColor(255, 255, 255)      # #FFFFFF
HEADER_BLUE = RGBColor(37, 99, 235)         # #2563EB
HEADER_BLUE_DARK = RGBColor(29, 78, 216)    # #1D4ED8
CALLOUT_GREEN_BG = RGBColor(236, 253, 245)  # #ECFDF5
ACCENT_GREEN = RGBColor(16, 185, 129)       # #10B981
TEXT_DARK = RGBColor(15, 23, 42)            # #0F172A
TEXT_MUTED = RGBColor(100, 116, 139)        # #64748B
BORDER_LIGHT = RGBColor(226, 232, 240)      # #E2E8F0
SOFT_BLUE_BG = RGBColor(239, 246, 255)      # #EFF6FF

CHARS_PER_LINE = 92
MAX_BULLET_CHARS = 340
MAX_LINES_WITH_CALLOUT = 11
MAX_LINES_NO_CALLOUT = 14


def _fit_image_box(logo_path: Path, max_width: float, max_height: float) -> tuple[float, float]:
    """Return (width_inches, height_inches) preserving logo aspect ratio."""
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
    color: RGBColor = TEXT_DARK,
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
    """Attach speaker notes cleanly to any slide."""
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = (note_text or "").strip()


def _place_logo_in_box(
    slide: Any,
    logo_path: Path | None,
    box_left: float,
    box_top: float,
    box_width: float,
    box_height: float,
) -> None:
    if not logo_path or not logo_path.exists():
        return
    w, h = _fit_image_box(logo_path, box_width, box_height)
    x = box_left + (box_width - w) / 2
    y = box_top + (box_height - h) / 2
    slide.shapes.add_picture(str(logo_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))


def _place_top_right_logo(slide: Any, logo_path: Path | None) -> None:
    """Place college_logo.png in the exact top-right corner of every content slide."""
    if not logo_path or not logo_path.exists():
        return
    badge_size = 0.60
    badge_left = SLIDE_WIDTH_IN - MARGIN_X - badge_size
    badge_top = 0.12
    _add_rect(
        slide,
        badge_left,
        badge_top,
        badge_size,
        badge_size,
        CANVAS_WHITE,
        line_color=ACCENT_GREEN,
        line_pt=1.25,
        rounded=True,
    )
    _place_logo_in_box(slide, logo_path, badge_left + 0.05, badge_top + 0.05, badge_size - 0.10, badge_size - 0.10)


def _add_content_chrome(
    slide: Any,
    logo_path: Path | None,
    institution_name: str,
    breadcrumb: str,
) -> None:
    """Apply crisp white canvas, #2563EB header bar, #10B981 accent strip, and top-right logo."""
    _add_rect(slide, 0, 0, SLIDE_WIDTH_IN, SLIDE_HEIGHT_IN, CANVAS_WHITE)
    _add_rect(slide, 0, 0, SLIDE_WIDTH_IN, 0.84, HEADER_BLUE)
    _add_rect(slide, 0, 0.84, SLIDE_WIDTH_IN, 0.05, ACCENT_GREEN)

    _add_textbox(
        slide,
        MARGIN_X,
        0.11,
        10.8,
        0.26,
        institution_name.upper(),
        font_size=10,
        bold=True,
        color=CALLOUT_GREEN_BG,
        font_name=FONT_HEADING,
    )
    _add_textbox(
        slide,
        MARGIN_X,
        0.38,
        10.8,
        0.36,
        breadcrumb,
        font_size=13,
        bold=True,
        color=CANVAS_WHITE,
        font_name=FONT_HEADING,
    )
    _place_top_right_logo(slide, logo_path)


def _add_locked_footer(
    slide: Any,
    slide_num: int,
    total_slides: int,
    department: str,
    course_code: str,
    topic_label: str,
    faculty_name: str,
) -> None:
    """Locked footer: Department | Course Code | Topic | Faculty Name + slide number."""
    _add_rect(slide, MARGIN_X, 6.96, CONTENT_WIDTH, 0.02, ACCENT_GREEN)
    footer_line = f"{department} | {course_code} | {topic_label} | {faculty_name}"
    _add_textbox(
        slide,
        MARGIN_X,
        7.03,
        10.9,
        0.34,
        footer_line,
        font_size=9,
        color=TEXT_MUTED,
    )
    _add_textbox(
        slide,
        11.6,
        7.03,
        SLIDE_WIDTH_IN - MARGIN_X - 11.6,
        0.34,
        f"{slide_num} / {total_slides}",
        font_size=9,
        bold=True,
        color=HEADER_BLUE,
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
) -> Any:
    """Render a crisp white content slide with #2563EB header, bullets, optional bounded images, and #ECFDF5/#10B981 callout."""
    slide = prs.slides.add_slide(blank_layout)
    _add_content_chrome(slide, logo_path, institution_name, breadcrumb)

    valid_images = [Path(p) for p in (image_paths or []) if Path(p).exists()][:2]

    title_width = 9.6 if badge_label else CONTENT_WIDTH
    _add_textbox(
        slide,
        MARGIN_X,
        1.02,
        title_width,
        0.58,
        heading,
        font_size=22,
        bold=True,
        color=TEXT_DARK,
        font_name=FONT_HEADING,
        valign=MSO_ANCHOR.MIDDLE,
    )

    if badge_label:
        badge_w = 2.35
        badge_left = SLIDE_WIDTH_IN - MARGIN_X - badge_w
        _add_rect(
            slide,
            badge_left,
            1.11,
            badge_w,
            0.38,
            CALLOUT_GREEN_BG,
            line_color=ACCENT_GREEN,
            line_pt=1.0,
            rounded=True,
        )
        _add_textbox(
            slide,
            badge_left + 0.06,
            1.13,
            badge_w - 0.12,
            0.34,
            badge_label,
            font_size=10,
            bold=True,
            color=TEXT_DARK,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
        )

    has_callout = bool(callout_text.strip())
    card_top = 1.72
    callout_h = 0.94 if has_callout else 0.0
    callout_gap = 0.18 if has_callout else 0.0
    card_height = 6.80 - card_top - callout_h - callout_gap

    text_card_width = 7.45 if valid_images else CONTENT_WIDTH

    _add_rect(
        slide,
        MARGIN_X,
        card_top,
        text_card_width,
        card_height,
        CANVAS_WHITE,
        line_color=BORDER_LIGHT,
        line_pt=1.0,
        rounded=True,
    )
    _add_rect(slide, MARGIN_X, card_top, 0.09, card_height, HEADER_BLUE)

    count = max(1, len(bullets))
    inner_pad = 0.22
    row_gap = 0.12
    row_h = min(1.08, (card_height - 2 * inner_pad - row_gap * (count - 1)) / count)

    for b_idx, bullet_text in enumerate(bullets):
        by = card_top + inner_pad + b_idx * (row_h + row_gap)
        marker_size = 0.34
        _add_rect(
            slide,
            MARGIN_X + 0.28,
            by + (row_h - marker_size) / 2,
            marker_size,
            marker_size,
            SOFT_BLUE_BG,
            line_color=HEADER_BLUE,
            line_pt=0.85,
            rounded=True,
        )
        _add_textbox(
            slide,
            MARGIN_X + 0.28,
            by + (row_h - marker_size) / 2,
            marker_size,
            marker_size,
            str(start_index + b_idx),
            font_size=11,
            bold=True,
            color=HEADER_BLUE,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
        )
        _add_textbox(
            slide,
            MARGIN_X + 0.76,
            by,
            text_card_width - 0.96,
            row_h,
            bullet_text,
            font_size=14 if valid_images else 15,
            color=TEXT_DARK,
            valign=MSO_ANCHOR.MIDDLE,
        )

    # Render extracted images inside strictly bounded right-side content zone
    if valid_images:
        img_panel_left = MARGIN_X + text_card_width + 0.23
        img_panel_w = CONTENT_WIDTH - text_card_width - 0.23  # 4.453 inches
        _add_rect(
            slide,
            img_panel_left,
            card_top,
            img_panel_w,
            card_height,
            RGBColor(248, 250, 252),
            line_color=BORDER_LIGHT,
            line_pt=1.0,
            rounded=True,
        )
        pad = 0.18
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
        _add_rect(
            slide,
            MARGIN_X,
            cy,
            CONTENT_WIDTH,
            callout_h,
            CALLOUT_GREEN_BG,
            line_color=ACCENT_GREEN,
            line_pt=1.25,
            rounded=True,
        )
        _add_rect(slide, MARGIN_X, cy, 0.11, callout_h, ACCENT_GREEN)
        _add_textbox(
            slide,
            MARGIN_X + 0.26,
            cy + 0.08,
            CONTENT_WIDTH - 0.44,
            0.24,
            callout_title.upper(),
            font_size=9,
            bold=True,
            color=ACCENT_GREEN,
        )
        _add_textbox(
            slide,
            MARGIN_X + 0.26,
            cy + 0.34,
            CONTENT_WIDTH - 0.44,
            0.52,
            callout_text,
            font_size=13,
            bold=True,
            color=TEXT_DARK,
            valign=MSO_ANCHOR.MIDDLE,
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
    """Compile selected syllabus sub-points + optional custom bullets into a 16:9 .pptx BytesIO stream."""
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT
    blank_layout = prs.slide_layouts[6]

    inst_name = institution.get("name", "Institution Name")
    department = course.get("department") or institution.get("department", "Academic Department")
    course_code = course.get("course_code") or course.get("code", "COURSE")
    course_title = course.get("title", "Course Title")
    semester = course.get("semester", "")
    faculty_name = (instructor_name or "").strip() or "Faculty Member"
    deck_title = (lecture_title or "").strip() or course_title

    cleaned_custom_bullets = [b.strip() for b in (custom_bullets or []) if b and b.strip()]

    # Collect selected sub-points for stats, agenda, footer, and summary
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
    # 1. Title Slide (#FFFFFF canvas, #2563EB header bar, centered logo)
    # ------------------------------------------------------------------
    title_slide = prs.slides.add_slide(blank_layout)
    _add_rect(title_slide, 0, 0, SLIDE_WIDTH_IN, SLIDE_HEIGHT_IN, CANVAS_WHITE)
    _add_rect(title_slide, 0, 0, SLIDE_WIDTH_IN, 0.42, HEADER_BLUE)
    _add_rect(title_slide, 0, 0.42, SLIDE_WIDTH_IN, 0.06, ACCENT_GREEN)

    # Centered logo on Title Slide
    if logo_path and logo_path.exists():
        logo_box_w, logo_box_h = 1.65, 1.65
        logo_box_left = (SLIDE_WIDTH_IN - logo_box_w) / 2
        _add_rect(
            title_slide,
            logo_box_left,
            0.78,
            logo_box_w,
            logo_box_h,
            CANVAS_WHITE,
            line_color=BORDER_LIGHT,
            line_pt=1.0,
            rounded=True,
        )
        _place_logo_in_box(title_slide, logo_path, logo_box_left + 0.1, 0.88, logo_box_w - 0.2, logo_box_h - 0.2)
        text_top = 2.62
    else:
        text_top = 1.6

    _add_textbox(
        title_slide,
        1.0,
        text_top,
        SLIDE_WIDTH_IN - 2.0,
        0.34,
        inst_name.upper(),
        font_size=13,
        bold=True,
        color=HEADER_BLUE,
        align=PP_ALIGN.CENTER,
        font_name=FONT_HEADING,
    )
    _add_textbox(
        title_slide,
        1.0,
        text_top + 0.34,
        SLIDE_WIDTH_IN - 2.0,
        0.34,
        department,
        font_size=12,
        color=TEXT_MUTED,
        align=PP_ALIGN.CENTER,
    )

    pill_w = 3.4
    pill_left = (SLIDE_WIDTH_IN - pill_w) / 2
    _add_rect(
        title_slide,
        pill_left,
        text_top + 0.84,
        pill_w,
        0.42,
        CALLOUT_GREEN_BG,
        line_color=ACCENT_GREEN,
        line_pt=1.1,
        rounded=True,
    )
    _add_textbox(
        title_slide,
        pill_left,
        text_top + 0.86,
        pill_w,
        0.38,
        f"{course_code}  •  {semester}" if semester else course_code,
        font_size=11,
        bold=True,
        color=TEXT_DARK,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
    )

    _add_textbox(
        title_slide,
        0.9,
        text_top + 1.44,
        SLIDE_WIDTH_IN - 1.8,
        1.15,
        deck_title,
        font_size=32,
        bold=True,
        color=TEXT_DARK,
        align=PP_ALIGN.CENTER,
        font_name=FONT_HEADING,
        valign=MSO_ANCHOR.MIDDLE,
    )
    _add_textbox(
        title_slide,
        1.2,
        text_top + 2.58,
        SLIDE_WIDTH_IN - 2.4,
        0.42,
        f"{course_title}  •  {len(all_subpoints)} Sub-point(s)"
        + (f" + {len(cleaned_custom_bullets)} Custom Bullet(s)" if cleaned_custom_bullets else ""),
        font_size=15,
        color=TEXT_MUTED,
        align=PP_ALIGN.CENTER,
    )

    # Bottom title metadata strip
    _add_rect(title_slide, 0, 6.48, SLIDE_WIDTH_IN, 1.02, SOFT_BLUE_BG)
    _add_rect(title_slide, 0, 6.48, SLIDE_WIDTH_IN, 0.03, HEADER_BLUE)
    _add_textbox(
        title_slide,
        MARGIN_X,
        6.68,
        6.5,
        0.36,
        f"Faculty: {faculty_name}",
        font_size=13,
        bold=True,
        color=HEADER_BLUE,
    )
    _add_textbox(
        title_slide,
        7.5,
        6.68,
        SLIDE_WIDTH_IN - MARGIN_X - 7.5,
        0.36,
        f"Date: {lecture_date.strip() or 'Academic Term'}",
        font_size=12,
        color=TEXT_DARK,
        align=PP_ALIGN.RIGHT,
    )
    _add_textbox(
        title_slide,
        MARGIN_X,
        7.06,
        CONTENT_WIDTH,
        0.3,
        f"{department} | {course_code} | {primary_topic_label} | {faculty_name}",
        font_size=9,
        color=TEXT_MUTED,
        align=PP_ALIGN.CENTER,
    )
    _set_speaker_notes(
        title_slide,
        f"Title Slide Reference\n"
        f"Course: {course_code} — {course_title} ({semester})\n"
        f"Department: {department}\n"
        f"Topic(s): {', '.join(topic_titles) if topic_titles else deck_title}\n"
        f"Faculty: {faculty_name}\n"
        f"Covered Concepts: {', '.join((x['sp'].get('slide_title') or x['sp'].get('label', '')) for x in all_subpoints)}",
    )

    footer_slides: list[tuple[Any, str]] = []

    # ------------------------------------------------------------------
    # 2. Agenda Slide (optional)
    # ------------------------------------------------------------------
    if include_agenda and all_subpoints:
        agenda_chunks = _chunk_list(all_subpoints, 6)
        for chunk_idx, chunk in enumerate(agenda_chunks):
            slide = prs.slides.add_slide(blank_layout)
            _add_content_chrome(slide, logo_path, inst_name, f"{course_code} — {course_title}  |  Lecture Roadmap")

            title_suffix = f" ({chunk_idx + 1}/{len(agenda_chunks)})" if len(agenda_chunks) > 1 else ""
            _add_textbox(
                slide,
                MARGIN_X,
                1.02,
                CONTENT_WIDTH,
                0.5,
                f"Lecture Agenda & Covered Concepts{title_suffix}",
                font_size=22,
                bold=True,
                color=TEXT_DARK,
                font_name=FONT_HEADING,
            )

            start_num = chunk_idx * 6 + 1
            notes_lines = [f"Lecture Agenda ({chunk_idx + 1}/{len(agenda_chunks)}):"]
            for idx, item in enumerate(chunk):
                unit = item["unit"]
                topic = item["topic"]
                sp = item["sp"]
                y = 1.68 + idx * 0.84
                _add_rect(slide, MARGIN_X, y, CONTENT_WIDTH, 0.72, CANVAS_WHITE, line_color=BORDER_LIGHT, rounded=True)
                _add_rect(slide, MARGIN_X + 0.14, y + 0.14, 0.44, 0.44, HEADER_BLUE, rounded=True)
                _add_textbox(
                    slide,
                    MARGIN_X + 0.14,
                    y + 0.16,
                    0.44,
                    0.4,
                    f"{start_num + idx:02d}",
                    font_size=12,
                    bold=True,
                    color=CANVAS_WHITE,
                    align=PP_ALIGN.CENTER,
                    valign=MSO_ANCHOR.MIDDLE,
                )
                slide_t = sp.get("slide_title") or sp.get("label", "Slide")
                _add_textbox(
                    slide,
                    MARGIN_X + 0.74,
                    y + 0.08,
                    8.9,
                    0.32,
                    slide_t,
                    font_size=14,
                    bold=True,
                    color=TEXT_DARK,
                )
                _add_textbox(
                    slide,
                    MARGIN_X + 0.74,
                    y + 0.39,
                    8.9,
                    0.26,
                    f"Unit {unit.get('unit_number', '')}: {topic.get('title', '')}",
                    font_size=10,
                    color=TEXT_MUTED,
                )
                _add_rect(
                    slide,
                    SLIDE_WIDTH_IN - MARGIN_X - 2.05,
                    y + 0.18,
                    1.9,
                    0.36,
                    CALLOUT_GREEN_BG,
                    line_color=ACCENT_GREEN,
                    line_pt=0.9,
                    rounded=True,
                )
                _add_textbox(
                    slide,
                    SLIDE_WIDTH_IN - MARGIN_X - 2.0,
                    y + 0.2,
                    1.8,
                    0.32,
                    sp.get("label", "Concept"),
                    font_size=10,
                    bold=True,
                    color=TEXT_DARK,
                    align=PP_ALIGN.CENTER,
                    valign=MSO_ANCHOR.MIDDLE,
                )
                notes_lines.append(f"{start_num + idx}. {slide_t} — {sp.get('formula_or_note', '')}".strip())

            _set_speaker_notes(slide, "\n".join(notes_lines))
            footer_slides.append((slide, primary_topic_label))

    # ------------------------------------------------------------------
    # 3. Unit Divider + Sub-point Content Slides (with Continuation Splitting)
    # ------------------------------------------------------------------
    for unit in selected_units:
        topics = unit.get("topics", [])
        if not topics:
            continue
        unit_num = unit.get("unit_number", 1)
        unit_title = unit.get("title", "Unit")

        if include_unit_dividers:
            div_slide = prs.slides.add_slide(blank_layout)
            _add_content_chrome(div_slide, logo_path, inst_name, f"{course_code} — {course_title}  |  Unit Overview")

            _add_rect(
                div_slide,
                MARGIN_X,
                1.85,
                CONTENT_WIDTH,
                3.75,
                SOFT_BLUE_BG,
                line_color=HEADER_BLUE,
                line_pt=1.25,
                rounded=True,
            )
            _add_rect(div_slide, MARGIN_X, 1.85, 0.14, 3.75, HEADER_BLUE)

            _add_rect(
                div_slide,
                MARGIN_X + 0.45,
                2.22,
                1.65,
                0.44,
                CALLOUT_GREEN_BG,
                line_color=ACCENT_GREEN,
                line_pt=1.1,
                rounded=True,
            )
            _add_textbox(
                div_slide,
                MARGIN_X + 0.45,
                2.25,
                1.65,
                0.38,
                f"UNIT {unit_num}",
                font_size=13,
                bold=True,
                color=TEXT_DARK,
                align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE,
            )
            _add_textbox(
                div_slide,
                MARGIN_X + 0.45,
                2.85,
                CONTENT_WIDTH - 0.9,
                1.25,
                unit_title,
                font_size=30,
                bold=True,
                color=TEXT_DARK,
                font_name=FONT_HEADING,
            )
            topic_names = "  •  ".join(t.get("title", "") for t in topics[:4])
            if len(topics) > 4:
                topic_names += f"  (+{len(topics) - 4} more)"
            _add_textbox(
                div_slide,
                MARGIN_X + 0.45,
                4.25,
                CONTENT_WIDTH - 0.9,
                0.9,
                f"Topics in this unit ({len(topics)}): {topic_names}",
                font_size=13,
                color=TEXT_MUTED,
            )
            _set_speaker_notes(
                div_slide,
                f"Unit {unit_num}: {unit_title}\nTopics covered: {topic_names}",
            )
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
                    max_bullets_per_slide=max_bullets_per_slide,
                    has_callout=show_callout,
                    chars_per_line=54 if sp_images else CHARS_PER_LINE,
                )

                note_parts = [f"Topic: {topic_title}"]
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
                        callout_title="Formula / Key Reference",
                        callout_text=formula_or_note if (show_callout and is_last_page) else "",
                        speaker_notes=full_speaker_note,
                        image_paths=sp_images if page_idx == 0 else None,
                    )
                    running_idx += len(b_chunk)
                    footer_slides.append((slide, topic_title))

    # ------------------------------------------------------------------
    # 4. Optional Custom Bullets Slides (with continuation splitting)
    # ------------------------------------------------------------------
    if cleaned_custom_bullets:
        custom_callout = (custom_notes or "").strip()
        custom_pages, was_truncated = _paginate_bullets(
            cleaned_custom_bullets,
            max_bullets_per_slide=max_bullets_per_slide,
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
            )
            running_idx += len(b_chunk)
            footer_slides.append((slide, primary_topic_label))

    # ------------------------------------------------------------------
    # 5. Summary & Q&A Slide
    # ------------------------------------------------------------------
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
            font_size=22,
            bold=True,
            color=TEXT_DARK,
            font_name=FONT_HEADING,
        )

        # Left summary card
        _add_rect(sum_slide, MARGIN_X, 1.72, 7.45, 4.95, CANVAS_WHITE, line_color=BORDER_LIGHT, rounded=True)
        _add_rect(sum_slide, MARGIN_X, 1.72, 7.45, 0.50, HEADER_BLUE)
        _add_textbox(
            sum_slide,
            MARGIN_X + 0.2,
            1.78,
            7.0,
            0.38,
            "Concepts Covered in This Session",
            font_size=14,
            bold=True,
            color=CANVAS_WHITE,
            valign=MSO_ANCHOR.MIDDLE,
        )

        topic_box = sum_slide.shapes.add_textbox(Inches(MARGIN_X + 0.22), Inches(2.35), Inches(7.0), Inches(4.15))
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
            r.font.color.rgb = TEXT_DARK
        if len(all_subpoints) > 9:
            p = tf.add_paragraph()
            r = p.add_run()
            r.text = f"...and {len(all_subpoints) - 9} additional concept(s)."
            r.font.name = FONT_BODY
            r.font.size = Pt(11)
            r.font.italic = True
            r.font.color.rgb = TEXT_MUTED

        # Right faint-green Q&A / Faculty Notes card
        right_left = MARGIN_X + 7.72
        right_w = CONTENT_WIDTH - 7.72
        _add_rect(
            sum_slide,
            right_left,
            1.72,
            right_w,
            4.95,
            CALLOUT_GREEN_BG,
            line_color=ACCENT_GREEN,
            line_pt=1.25,
            rounded=True,
        )
        _add_rect(sum_slide, right_left, 1.72, 0.11, 4.95, ACCENT_GREEN)
        _add_textbox(
            sum_slide,
            right_left + 0.26,
            1.92,
            right_w - 0.42,
            0.40,
            "Faculty Notes & Next Steps",
            font_size=15,
            bold=True,
            color=TEXT_DARK,
        )
        notes_text = (custom_notes or "").strip() or (
            "• Review today's selected equations and concepts.\n"
            "• Complete tutorial exercises before the next lecture.\n"
            "• Office hours & Q&A available after session."
        )
        _add_textbox(
            sum_slide,
            right_left + 0.26,
            2.45,
            right_w - 0.42,
            3.9,
            notes_text,
            font_size=12,
            color=TEXT_DARK,
        )
        _set_speaker_notes(
            sum_slide,
            f"Summary Reference\nTopics: {', '.join(topic_titles)}\nNotes: {notes_text}",
        )
        footer_slides.append((sum_slide, primary_topic_label))

    # Apply locked footer & exact slide count across every content slide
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
    course_code: str = "COURSE",
    course_title: str = "",
    department: str = "Academic Department",
    semester: str = "",
    institution_name: str = "Apex Institute of Engineering & Technology",
    lecture_date: str = "",
    logo_path: Path | None = None,
    custom_notes: str = "",
) -> BytesIO:
    """Convenience entry point accepting a single topic, faculty name, selected sub-points, and custom bullets."""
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
        include_agenda=True,
        include_unit_dividers=False,
        include_summary=True,
        include_details=True,
        custom_notes=custom_notes,
        custom_bullets=custom_bullets,
    )
