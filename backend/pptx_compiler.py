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
        7.5,
        0.32,
        footer_text,
        font_size=9,
        color=muted_rgb,
    )
    _add_textbox(
        slide,
        8.2,
        7.06,
        3.6,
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
        6.5,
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
        9.5,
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
    max_subpoints_per_slide: int = 4,
    custom_notes: str = "",
) -> BytesIO:
    """Compile selected syllabus items into a brand-locked .pptx BytesIO stream."""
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
    dept_name = institution.get("department", "Academic Department")
    footer_text = institution.get("footer_text", f"{inst_name} | Official Lecture Deck")
    course_code = course.get("code", "COURSE")
    course_title = course.get("title", "Course Title")
    semester = course.get("semester", "")
    course_label = f"{course_code} — {course_title}"

    # Pre-collect flattened stats and slide plan so slide numbers (N / Total) are exact.
    all_topics: list[dict[str, Any]] = []
    total_subpoints = 0
    for unit in selected_units:
        for topic in unit.get("topics", []):
            subpoints = topic.get("subpoints", [])
            total_subpoints += len(subpoints)
            all_topics.append({"unit": unit, "topic": topic})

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
        0.9,
        f"{len(selected_units)} Unit(s)\n{len(all_topics)} Topic(s)\n{total_subpoints} Key Point(s)",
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

    # Course badge pill
    _add_rect(title_slide, 0.85, 1.9, 2.4, 0.44, accent_rgb, rounded=True)
    _add_textbox(
        title_slide,
        0.85,
        1.94,
        2.4,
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

    # 2. Agenda Slide (paginated if many topics)
    if include_agenda and all_topics:
        agenda_chunks = _chunk_list(all_topics, 6)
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
                f"Lecture Agenda & Learning Scope{title_suffix}",
                font_size=24,
                bold=True,
                color=primary_rgb,
                font_name=FONT_HEADING,
            )

            start_num = chunk_idx * 6 + 1
            for idx, item in enumerate(chunk):
                unit = item["unit"]
                topic = item["topic"]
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
                    7.9,
                    0.32,
                    topic.get("title", "Topic"),
                    font_size=14,
                    bold=True,
                    color=text_rgb,
                )
                _add_textbox(
                    slide,
                    1.28,
                    y + 0.39,
                    9.4,
                    0.26,
                    topic.get("learning_objective") or f"Unit {unit.get('unit_number', '')}: {unit.get('title', '')}",
                    font_size=10,
                    color=muted_rgb,
                )
                sp_count = len(topic.get("subpoints", []))
                _add_rect(slide, 10.95, y + 0.18, 1.62, 0.36, soft_accent_rgb, rounded=True)
                _add_textbox(
                    slide,
                    10.95,
                    y + 0.2,
                    1.62,
                    0.32,
                    f"Unit {unit.get('unit_number', '')} • {sp_count} pts",
                    font_size=10,
                    bold=True,
                    color=primary_rgb,
                    align=PP_ALIGN.CENTER,
                    valign=MSO_ANCHOR.MIDDLE,
                )

            content_slides.append(slide)

    # 3. Unit Divider + Topic Slides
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
                f"Covered Topics ({len(topics)}): {topic_names}",
                font_size=14,
                color=_tint_rgb(primary_rgb, 0.78),
            )
            _add_textbox(
                div_slide,
                0.85,
                6.65,
                11.6,
                0.35,
                f"{inst_name}  |  {course_label}",
                font_size=10,
                color=_tint_rgb(primary_rgb, 0.65),
            )
            content_slides.append(div_slide)

        for topic in topics:
            subpoints = topic.get("subpoints", [])
            chunks = _chunk_list(subpoints, max_subpoints_per_slide) if subpoints else [[]]
            objective = topic.get("learning_objective", "").strip()

            for page_idx, sp_chunk in enumerate(chunks):
                slide = prs.slides.add_slide(blank_layout)
                _add_rect(slide, 0, 0, 13.333, 7.5, surface_rgb)
                _add_content_chrome(
                    slide,
                    logo_path,
                    inst_name,
                    f"{course_code}  •  Unit {unit_num}: {unit_title}",
                    primary_rgb,
                    accent_rgb,
                )

                title_text = topic.get("title", "Topic")
                if len(chunks) > 1:
                    title_text += f" (Part {page_idx + 1}/{len(chunks)})"

                _add_textbox(
                    slide,
                    0.55,
                    0.94,
                    12.23,
                    0.52,
                    title_text,
                    font_size=24,
                    bold=True,
                    color=primary_rgb,
                    font_name=FONT_HEADING,
                )

                content_top = 1.54
                if objective and page_idx == 0:
                    _add_rect(slide, 0.55, 1.52, 12.23, 0.56, soft_primary_rgb, line_color=_tint_rgb(primary_rgb, 0.75), rounded=True)
                    _add_rect(slide, 0.55, 1.52, 0.1, 0.56, accent_rgb)
                    _add_textbox(
                        slide,
                        0.78,
                        1.57,
                        11.85,
                        0.46,
                        f"Learning Objective: {objective}",
                        font_size=11,
                        bold=True,
                        color=primary_rgb,
                        valign=MSO_ANCHOR.MIDDLE,
                    )
                    content_top = 2.24

                available_height = 6.78 - content_top
                count = max(1, len(sp_chunk))
                gap = 0.16
                card_height = min(1.38, (available_height - gap * (count - 1)) / count)

                start_sp_num = page_idx * max_subpoints_per_slide + 1
                for idx, sp in enumerate(sp_chunk):
                    y = content_top + idx * (card_height + gap)
                    _add_rect(
                        slide,
                        0.55,
                        y,
                        12.23,
                        card_height,
                        white_rgb,
                        line_color=_tint_rgb(primary_rgb, 0.78),
                        rounded=True,
                    )
                    badge_size = min(0.46, card_height - 0.24)
                    _add_rect(slide, 0.75, y + (card_height - badge_size) / 2, badge_size, badge_size, primary_rgb, rounded=True)
                    _add_textbox(
                        slide,
                        0.75,
                        y + (card_height - badge_size) / 2,
                        badge_size,
                        badge_size,
                        str(start_sp_num + idx),
                        font_size=13,
                        bold=True,
                        color=white_rgb,
                        align=PP_ALIGN.CENTER,
                        valign=MSO_ANCHOR.MIDDLE,
                    )

                    sp_text = sp.get("text", "")
                    sp_detail = sp.get("detail", "").strip() if include_details else ""

                    if sp_detail:
                        _add_textbox(
                            slide,
                            1.42,
                            y + 0.1,
                            11.15,
                            0.38,
                            sp_text,
                            font_size=15,
                            bold=True,
                            color=text_rgb,
                        )
                        _add_textbox(
                            slide,
                            1.42,
                            y + 0.48,
                            11.15,
                            max(0.38, card_height - 0.56),
                            sp_detail,
                            font_size=12,
                            color=muted_rgb,
                        )
                    else:
                        _add_textbox(
                            slide,
                            1.42,
                            y + 0.08,
                            11.15,
                            card_height - 0.16,
                            sp_text,
                            font_size=15,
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

        # Left summary card
        _add_rect(sum_slide, 0.55, 1.65, 7.7, 4.95, white_rgb, line_color=_tint_rgb(primary_rgb, 0.78), rounded=True)
        _add_rect(sum_slide, 0.55, 1.65, 7.7, 0.52, primary_rgb)
        _add_textbox(
            sum_slide,
            0.75,
            1.71,
            7.3,
            0.4,
            "Topics Covered in This Session",
            font_size=14,
            bold=True,
            color=white_rgb,
            valign=MSO_ANCHOR.MIDDLE,
        )

        topic_box = sum_slide.shapes.add_textbox(Inches(0.78), Inches(2.3), Inches(7.25), Inches(4.1))
        tf = topic_box.text_frame
        tf.word_wrap = True
        for idx, item in enumerate(all_topics[:8]):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.space_after = Pt(8)
            r = p.add_run()
            r.text = f"■  {item['topic'].get('title', '')}  ({len(item['topic'].get('subpoints', []))} key points)"
            r.font.name = FONT_BODY
            r.font.size = Pt(13)
            r.font.color.rgb = text_rgb
        if len(all_topics) > 8:
            p = tf.add_paragraph()
            r = p.add_run()
            r.text = f"...and {len(all_topics) - 8} additional topic(s)."
            r.font.name = FONT_BODY
            r.font.size = Pt(12)
            r.font.italic = True
            r.font.color.rgb = muted_rgb

        # Right instructor note / Q&A card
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
            "• Review today's selected syllabus sub-points.\n"
            "• Attempt practice problems before the next tutorial.\n"
            "• Office hours & Q&A available after lecture."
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

    # Apply consistent footers with exact total slide count to non-divider content slides
    total_slides = len(prs.slides)
    for idx, slide in enumerate(prs.slides, start=1):
        if idx == 1:
            continue
        # Unit divider slides already have a custom dark footer
        if slide in content_slides:
            # Skip footer on full-navy divider slides (check background fill via first shape color)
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
