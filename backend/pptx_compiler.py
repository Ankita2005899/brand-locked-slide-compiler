"""Brand-Locked PowerPoint (.pptx) Lecture Compiler.

Generates widescreen (16:9) institutional lecture decks strictly adhering to the
locked institutional color palette, typography, logo placement, and footer layout.
"""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Any

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)
FONT_HEADING = "Calibri"
FONT_BODY = "Calibri"


def _hex_to_rgb(hex_color: str, fallback: tuple[int, int, int] = (27, 54, 93)) -> RGBColor:
    cleaned = (hex_color or "").strip().lstrip("#")
    if len(cleaned) == 3:
        cleaned = "".join(ch * 2 for ch in cleaned)
    if len(cleaned) != 6:
        return RGBColor(*fallback)
    try:
        return RGBColor(int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16))
    except ValueError:
        return RGBColor(*fallback)


def _tint_rgb(rgb: RGBColor, mix_white: float = 0.88) -> RGBColor:
    r = int(rgb[0] + (255 - rgb[0]) * mix_white)
    g = int(rgb[1] + (255 - rgb[1]) * mix_white)
    b = int(rgb[2] + (255 - rgb[2]) * mix_white)
    return RGBColor(min(255, r), min(255, g), min(255, b))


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
    color: RGBColor = RGBColor(30, 41, 59),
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


def _add_footer(
    slide: Any,
    slide_num: int,
    total_slides: int,
    footer_text: str,
    course_label: str,
    primary_rgb: RGBColor,
    accent_rgb: RGBColor,
    muted_rgb: RGBColor,
) -> None:
    _add_rect(slide, 0.55, 7.0, 12.23, 0.018, accent_rgb)
    _add_textbox(
        slide,
        0.55,
        7.06,
        7.6,
        0.32,
        footer_text,
        font_size=9,
        color=muted_rgb,
    )
    _add_textbox(
        slide,
        8.25,
        7.06,
        3.55,
        0.32,
        course_label,
        font_size=9,
        bold=True,
        color=primary_rgb,
        align=PP_ALIGN.RIGHT,
    )
    _add_textbox(
        slide,
        11.9,
        7.06,
        0.88,
        0.32,
        f"{slide_num} / {total_slides}",
        font_size=9,
        bold=True,
        color=primary_rgb,
        align=PP_ALIGN.RIGHT,
    )


def _add_content_chrome(
    slide: Any,
    logo_path: Path | None,
    institution_name: str,
    breadcrumb: str,
    primary_rgb: RGBColor,
    accent_rgb: RGBColor,
) -> None:
    """Apply locked institutional top header bar and logo badge."""
    _add_rect(slide, 0, 0, 13.333, 0.72, primary_rgb)
    _add_rect(slide, 0, 0.72, 13.333, 0.055, accent_rgb)
    if logo_path and logo_path.exists():
        _add_rect(slide, 0.48, 0.09, 0.54, 0.54, RGBColor(255, 255, 255), rounded=True)
        _place_logo(slide, logo_path, 0.52, 0.13, 0.46, 0.46)
        text_left = 1.15
    else:
        text_left = 0.55
    _add_textbox(
        slide,
        text_left,
        0.11,
        8.5,
        0.28,
        institution_name.upper(),
        font_size=10,
        bold=True,
        color=accent_rgb,
    )
    _add_textbox(
        slide,
        text_left,
        0.36,
        11.2,
        0.28,
        breadcrumb,
        font_size=12,
        bold=True,
        color=RGBColor(255, 255, 255),
    )


def _chunk_list(items: list[Any], chunk_size: int) -> list[list[Any]]:
    size = max(1, chunk_size)
    return [items[i : i + size] for i in range(0, len(items), size)]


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
) -> BytesIO:
    """Compile selected syllabus sub-points into a brand-locked .pptx BytesIO stream."""
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT
    blank_layout = prs.slide_layouts[6]

    primary_rgb = _hex_to_rgb(institution.get("primary_color", "#1B365D"), (27, 54, 93))
    accent_rgb = _hex_to_rgb(institution.get("accent_color", "#C59B27"), (197, 155, 39))
    surface_rgb = _hex_to_rgb(institution.get("surface_color", "#F4F6FA"), (244, 246, 250))
    text_rgb = _hex_to_rgb(institution.get("text_color", "#1E293B"), (30, 41, 59))
    muted_rgb = RGBColor(100, 116, 139)
    white_rgb = RGBColor(255, 255, 255)
    soft_primary_rgb = _tint_rgb(primary_rgb, 0.91)
    soft_accent_rgb = _tint_rgb(accent_rgb, 0.87)

    inst_name = institution.get("name", "Institution Name")
    dept_name = course.get("department") or institution.get("department", "Academic Department")
    footer_text = course.get("footer_text") or institution.get("footer_text", f"{inst_name} | Official Lecture Deck")
    course_code = course.get("course_code") or course.get("code", "COURSE")
    course_title = course.get("title", "Course Title")
    semester = course.get("semester", "")
    course_label = f"{course_code} — {course_title}"

    # Flatten selected sub-points for stats, agenda, and summary
    all_subpoints: list[dict[str, Any]] = []
    topic_count = 0
    for unit in selected_units:
        for topic in unit.get("topics", []):
            subpoints = topic.get("subpoints", [])
            if subpoints:
                topic_count += 1
            for sp in subpoints:
                all_subpoints.append({"unit": unit, "topic": topic, "sp": sp})

    # 1. Title Slide
    title_slide = prs.slides.add_slide(blank_layout)
    _add_rect(title_slide, 0, 0, 13.333, 7.5, primary_rgb)
    _add_rect(title_slide, 0, 0, 0.32, 7.5, accent_rgb)
    _add_rect(title_slide, 9.65, 0, 3.683, 7.5, _tint_rgb(primary_rgb, 0.08))
    _add_rect(title_slide, 9.65, 0, 0.05, 7.5, accent_rgb)

    if logo_path and logo_path.exists():
        _add_rect(title_slide, 10.35, 1.45, 2.3, 2.3, white_rgb, line_color=accent_rgb, line_pt=2.0, rounded=True)
        _place_logo(title_slide, logo_path, 10.55, 1.65, 1.9, 1.9)

    _add_textbox(
        title_slide,
        9.85,
        4.05,
        3.25,
        0.95,
        f"{len(selected_units)} Unit(s)\n{topic_count} Topic(s)\n{len(all_subpoints)} Sub-point Slide(s)",
        font_size=13,
        bold=True,
        color=white_rgb,
        align=PP_ALIGN.CENTER,
    )

    _add_textbox(
        title_slide,
        0.85,
        0.85,
        8.4,
        0.4,
        inst_name.upper(),
        font_size=13,
        bold=True,
        color=accent_rgb,
        font_name=FONT_HEADING,
    )
    _add_textbox(
        title_slide,
        0.85,
        1.22,
        8.4,
        0.38,
        dept_name,
        font_size=13,
        color=_tint_rgb(primary_rgb, 0.72),
    )

    _add_rect(title_slide, 0.85, 1.9, 2.8, 0.44, accent_rgb, rounded=True)
    _add_textbox(
        title_slide,
        0.85,
        1.94,
        2.8,
        0.36,
        f"{course_code}  •  {semester}" if semester else course_code,
        font_size=12,
        bold=True,
        color=primary_rgb,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
    )

    _add_textbox(
        title_slide,
        0.85,
        2.55,
        8.45,
        1.6,
        lecture_title.strip() or course_title,
        font_size=34,
        bold=True,
        color=white_rgb,
        font_name=FONT_HEADING,
    )
    _add_textbox(
        title_slide,
        0.85,
        4.25,
        8.4,
        0.6,
        course_title,
        font_size=18,
        color=_tint_rgb(primary_rgb, 0.78),
    )

    _add_rect(title_slide, 0.85, 5.25, 8.2, 0.03, accent_rgb)
    meta_left = f"Instructor: {instructor_name.strip() or 'Faculty Member'}"
    meta_right = f"Date: {lecture_date.strip() or 'Academic Term'}"
    _add_textbox(title_slide, 0.85, 5.48, 4.8, 0.4, meta_left, font_size=13, bold=True, color=white_rgb)
    _add_textbox(title_slide, 5.8, 5.48, 3.2, 0.4, meta_right, font_size=13, color=_tint_rgb(primary_rgb, 0.78), align=PP_ALIGN.RIGHT)
    _add_textbox(title_slide, 0.85, 6.72, 8.4, 0.35, footer_text, font_size=10, color=_tint_rgb(primary_rgb, 0.6))

    content_slides: list[Any] = []

    # 2. Agenda Slide (6 items per page)
    if include_agenda and all_subpoints:
        agenda_chunks = _chunk_list(all_subpoints, 6)
        for chunk_idx, chunk in enumerate(agenda_chunks):
            slide = prs.slides.add_slide(blank_layout)
            _add_rect(slide, 0, 0, 13.333, 7.5, surface_rgb)
            _add_content_chrome(
                slide,
                logo_path,
                inst_name,
                f"{course_label}  |  Lecture Roadmap",
                primary_rgb,
                accent_rgb,
            )
            title_suffix = f" ({chunk_idx + 1}/{len(agenda_chunks)})" if len(agenda_chunks) > 1 else ""
            _add_textbox(
                slide,
                0.55,
                0.96,
                12.2,
                0.5,
                f"Lecture Agenda & Covered Concepts{title_suffix}",
                font_size=24,
                bold=True,
                color=primary_rgb,
                font_name=FONT_HEADING,
            )

            start_num = chunk_idx * 6 + 1
            for idx, item in enumerate(chunk):
                unit = item["unit"]
                topic = item["topic"]
                sp = item["sp"]
                y = 1.62 + idx * 0.84
                _add_rect(slide, 0.55, y, 12.23, 0.72, white_rgb, line_color=_tint_rgb(primary_rgb, 0.78), rounded=True)
                _add_rect(slide, 0.68, y + 0.14, 0.44, 0.44, primary_rgb, rounded=True)
                _add_textbox(
                    slide,
                    0.68,
                    y + 0.16,
                    0.44,
                    0.4,
                    f"{start_num + idx:02d}",
                    font_size=12,
                    bold=True,
                    color=white_rgb,
                    align=PP_ALIGN.CENTER,
                    valign=MSO_ANCHOR.MIDDLE,
                )
                _add_textbox(
                    slide,
                    1.28,
                    y + 0.08,
                    9.3,
                    0.32,
                    sp.get("slide_title") or sp.get("label", "Slide"),
                    font_size=14,
                    bold=True,
                    color=text_rgb,
                )
                _add_textbox(
                    slide,
                    1.28,
                    y + 0.39,
                    9.3,
                    0.26,
                    f"Unit {unit.get('unit_number', '')}: {topic.get('title', '')}",
                    font_size=10,
                    color=muted_rgb,
                )
                _add_rect(slide, 10.75, y + 0.18, 1.85, 0.36, soft_accent_rgb, rounded=True)
                _add_textbox(
                    slide,
                    10.75,
                    y + 0.2,
                    1.85,
                    0.32,
                    sp.get("label", "Topic"),
                    font_size=10,
                    bold=True,
                    color=primary_rgb,
                    align=PP_ALIGN.CENTER,
                    valign=MSO_ANCHOR.MIDDLE,
                )

            content_slides.append(slide)

    # 3. Unit Divider + Per-Subpoint Brand-Locked Slides
    for unit in selected_units:
        topics = unit.get("topics", [])
        if not topics:
            continue
        unit_num = unit.get("unit_number", 1)
        unit_title = unit.get("title", "Unit")

        if include_unit_dividers:
            div_slide = prs.slides.add_slide(blank_layout)
            _add_rect(div_slide, 0, 0, 13.333, 7.5, primary_rgb)
            _add_rect(div_slide, 0, 6.25, 13.333, 0.12, accent_rgb)
            if logo_path and logo_path.exists():
                _add_rect(div_slide, 11.45, 0.55, 1.25, 1.25, white_rgb, line_color=accent_rgb, line_pt=1.5, rounded=True)
                _place_logo(div_slide, logo_path, 11.57, 0.67, 1.0, 1.0)

            _add_rect(div_slide, 0.85, 1.55, 1.85, 0.48, accent_rgb, rounded=True)
            _add_textbox(
                div_slide,
                0.85,
                1.58,
                1.85,
                0.42,
                f"UNIT {unit_num}",
                font_size=14,
                bold=True,
                color=primary_rgb,
                align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE,
            )
            _add_textbox(
                div_slide,
                0.85,
                2.3,
                10.3,
                1.6,
                unit_title,
                font_size=34,
                bold=True,
                color=white_rgb,
                font_name=FONT_HEADING,
            )
            topic_names = "  •  ".join(t.get("title", "") for t in topics[:4])
            if len(topics) > 4:
                topic_names += f"  (+{len(topics) - 4} more)"
            _add_textbox(
                div_slide,
                0.85,
                4.2,
                10.8,
                0.9,
                f"Topics ({len(topics)}): {topic_names}",
                font_size=14,
                color=_tint_rgb(primary_rgb, 0.78),
            )
            _add_textbox(
                div_slide,
                0.85,
                6.65,
                11.0,
                0.35,
                f"{inst_name}  |  {course_label}",
                font_size=10,
                color=_tint_rgb(primary_rgb, 0.65),
            )
            content_slides.append(div_slide)

        for topic in topics:
            topic_title = topic.get("title", "Topic")
            for sp in topic.get("subpoints", []):
                bullets = sp.get("bullets") or ([sp["text"]] if sp.get("text") else [])
                bullet_chunks = _chunk_list(bullets, max_bullets_per_slide) if bullets else [[]]
                formula_or_note = (sp.get("formula_or_note") or "").strip() if include_details else ""
                slide_heading = (sp.get("slide_title") or sp.get("label") or topic_title).strip()
                sp_label = (sp.get("label") or "").strip()

                for page_idx, b_chunk in enumerate(bullet_chunks):
                    slide = prs.slides.add_slide(blank_layout)
                    _add_rect(slide, 0, 0, 13.333, 7.5, surface_rgb)
                    _add_content_chrome(
                        slide,
                        logo_path,
                        inst_name,
                        f"{course_code}  •  Unit {unit_num}: {unit_title}  •  {topic_title}",
                        primary_rgb,
                        accent_rgb,
                    )

                    heading = slide_heading
                    if len(bullet_chunks) > 1:
                        heading += f" ({page_idx + 1}/{len(bullet_chunks)})"

                    # Exact sub-point slide_title
                    _add_textbox(
                        slide,
                        0.55,
                        0.92,
                        9.9,
                        0.58,
                        heading,
                        font_size=23,
                        bold=True,
                        color=primary_rgb,
                        font_name=FONT_HEADING,
                        valign=MSO_ANCHOR.MIDDLE,
                    )

                    if sp_label:
                        _add_rect(slide, 10.55, 0.99, 2.23, 0.38, soft_accent_rgb, line_color=accent_rgb, line_pt=1.0, rounded=True)
                        _add_textbox(
                            slide,
                            10.6,
                            1.01,
                            2.13,
                            0.34,
                            sp_label,
                            font_size=10,
                            bold=True,
                            color=primary_rgb,
                            align=PP_ALIGN.CENTER,
                            valign=MSO_ANCHOR.MIDDLE,
                        )

                    has_callout = bool(formula_or_note) and page_idx == len(bullet_chunks) - 1
                    card_top = 1.62
                    callout_height = 0.88 if has_callout else 0.0
                    callout_gap = 0.18 if has_callout else 0.0
                    card_height = 6.82 - card_top - callout_height - callout_gap

                    _add_rect(
                        slide,
                        0.55,
                        card_top,
                        12.23,
                        card_height,
                        white_rgb,
                        line_color=_tint_rgb(primary_rgb, 0.78),
                        rounded=True,
                    )
                    _add_rect(slide, 0.55, card_top, 0.1, card_height, primary_rgb)

                    # Render concise textbook bullet rows cleanly inside card
                    count = max(1, len(b_chunk))
                    inner_pad = 0.22
                    row_gap = 0.12
                    row_h = min(1.05, (card_height - 2 * inner_pad - row_gap * (count - 1)) / count)

                    for b_idx, bullet_text in enumerate(b_chunk):
                        by = card_top + inner_pad + b_idx * (row_h + row_gap)
                        marker_size = 0.32
                        _add_rect(
                            slide,
                            0.88,
                            by + (row_h - marker_size) / 2,
                            marker_size,
                            marker_size,
                            accent_rgb,
                            rounded=True,
                        )
                        _add_textbox(
                            slide,
                            0.88,
                            by + (row_h - marker_size) / 2,
                            marker_size,
                            marker_size,
                            str(page_idx * max_bullets_per_slide + b_idx + 1),
                            font_size=11,
                            bold=True,
                            color=primary_rgb,
                            align=PP_ALIGN.CENTER,
                            valign=MSO_ANCHOR.MIDDLE,
                        )
                        _add_textbox(
                            slide,
                            1.36,
                            by,
                            11.2,
                            row_h,
                            bullet_text,
                            font_size=15,
                            color=text_rgb,
                            valign=MSO_ANCHOR.MIDDLE,
                        )

                    if has_callout:
                        cy = card_top + card_height + callout_gap
                        _add_rect(
                            slide,
                            0.55,
                            cy,
                            12.23,
                            callout_height,
                            soft_primary_rgb,
                            line_color=accent_rgb,
                            line_pt=1.25,
                            rounded=True,
                        )
                        _add_rect(slide, 0.55, cy, 0.12, callout_height, accent_rgb)
                        _add_textbox(
                            slide,
                            0.82,
                            cy + 0.06,
                            11.8,
                            0.26,
                            "FORMULA / KEY NOTE",
                            font_size=9,
                            bold=True,
                            color=primary_rgb,
                        )
                        _add_textbox(
                            slide,
                            0.82,
                            cy + 0.31,
                            11.8,
                            0.5,
                            formula_or_note,
                            font_size=13,
                            bold=True,
                            color=text_rgb,
                            valign=MSO_ANCHOR.MIDDLE,
                        )

                    content_slides.append(slide)

    # 4. Summary & Q&A Slide
    if include_summary:
        sum_slide = prs.slides.add_slide(blank_layout)
        _add_rect(sum_slide, 0, 0, 13.333, 7.5, surface_rgb)
        _add_content_chrome(
            sum_slide,
            logo_path,
            inst_name,
            f"{course_label}  |  Lecture Summary",
            primary_rgb,
            accent_rgb,
        )
        _add_textbox(
            sum_slide,
            0.55,
            0.96,
            12.23,
            0.5,
            "Key Takeaways & Discussion",
            font_size=24,
            bold=True,
            color=primary_rgb,
            font_name=FONT_HEADING,
        )

        _add_rect(sum_slide, 0.55, 1.65, 7.7, 4.95, white_rgb, line_color=_tint_rgb(primary_rgb, 0.78), rounded=True)
        _add_rect(sum_slide, 0.55, 1.65, 7.7, 0.52, primary_rgb)
        _add_textbox(
            sum_slide,
            0.75,
            1.71,
            7.3,
            0.4,
            "Concepts Covered in This Session",
            font_size=14,
            bold=True,
            color=white_rgb,
            valign=MSO_ANCHOR.MIDDLE,
        )

        topic_box = sum_slide.shapes.add_textbox(Inches(0.78), Inches(2.3), Inches(7.25), Inches(4.1))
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
            r.font.color.rgb = text_rgb
        if len(all_subpoints) > 9:
            p = tf.add_paragraph()
            r = p.add_run()
            r.text = f"...and {len(all_subpoints) - 9} additional concept(s)."
            r.font.name = FONT_BODY
            r.font.size = Pt(11)
            r.font.italic = True
            r.font.color.rgb = muted_rgb

        _add_rect(sum_slide, 8.55, 1.65, 4.23, 4.95, soft_primary_rgb, line_color=accent_rgb, line_pt=1.5, rounded=True)
        _add_textbox(
            sum_slide,
            8.8,
            1.88,
            3.7,
            0.42,
            "Faculty Notes & Next Steps",
            font_size=15,
            bold=True,
            color=primary_rgb,
        )
        notes_text = (custom_notes or "").strip() or (
            "• Review today's selected equations and concepts.\n"
            "• Complete tutorial exercises before the next lecture.\n"
            "• Office hours & Q&A available after session."
        )
        _add_textbox(
            sum_slide,
            8.8,
            2.42,
            3.73,
            3.9,
            notes_text,
            font_size=12,
            color=text_rgb,
        )
        content_slides.append(sum_slide)

    # Apply footers with exact slide numbers
    total_slides = len(prs.slides)
    for idx, slide in enumerate(prs.slides, start=1):
        if idx == 1:
            continue
        if slide in content_slides:
            first_fill = slide.shapes[0].fill.fore_color.rgb if slide.shapes else None
            if first_fill == primary_rgb:
                _add_textbox(
                    slide,
                    11.9,
                    6.65,
                    0.88,
                    0.35,
                    f"{idx} / {total_slides}",
                    font_size=10,
                    bold=True,
                    color=accent_rgb,
                    align=PP_ALIGN.RIGHT,
                )
            else:
                _add_footer(slide, idx, total_slides, footer_text, course_label, primary_rgb, accent_rgb, muted_rgb)

    output = BytesIO()
    prs.save(output)
    output.seek(0)
    return output
