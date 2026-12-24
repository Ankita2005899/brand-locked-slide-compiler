"""Offline Pillow generator for the Point -> Direct Sub-points Visual Map PNG."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw, ImageFont


def _load_font(size: int, bold: bool = False) -> ImageFont.ImageFont | ImageFont.FreeTypeFont:
    candidates = (
        ["calibrib.ttf", "arialbd.ttf", "segoeuib.ttf", "DejaVuSans-Bold.ttf"]
        if bold
        else ["calibri.ttf", "arial.ttf", "segoeui.ttf", "DejaVuSans.ttf"]
    )
    for name in candidates:
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            continue
    return ImageFont.load_default()


def _clip(text: str, max_chars: int) -> str:
    cleaned = " ".join((text or "").split())
    if len(cleaned) <= max_chars:
        return cleaned
    return cleaned[: max_chars - 3].rstrip(" ,;:") + "..."


def render_point_map_png(
    main_title: str,
    subpoints: list[dict[str, Any]],
    save_path: Path | None = None,
) -> bytes:
    """Generate a crisp PNG tree diagram showing how many direct sub-points belong to a point."""
    width = 680
    shown = subpoints[:10]
    overflow = max(0, len(subpoints) - len(shown))
    row_h = 46
    gap = 10
    header_h = 112
    footer_h = 38 if overflow > 0 else 20
    height = max(240, header_h + max(1, len(shown)) * (row_h + gap) + footer_h)

    img = Image.new("RGBA", (width, height), "#F8FAFC")
    draw = ImageDraw.Draw(img)

    font_title = _load_font(19, bold=True)
    font_badge = _load_font(14, bold=True)
    font_sub = _load_font(15, bold=True)
    font_meta = _load_font(12, bold=False)

    # Subtle outer frame
    draw.rounded_rectangle([6, 6, width - 6, height - 6], radius=14, fill="#F8FAFC", outline="#CBD5E1", width=2)

    # Top Main Point Card (#0F294A navy)
    draw.rounded_rectangle([20, 18, width - 20, 92], radius=12, fill="#0F294A")
    draw.rounded_rectangle([20, 18, 28, 92], radius=4, fill="#1D4ED8")

    draw.text((40, 27), "SELECTED MAIN POINT", fill="#A7F3D0", font=font_meta)
    draw.text((40, 48), _clip(main_title or "No Point Selected", 38), fill="#FFFFFF", font=font_title)

    # Direct Sub-points count pill on right side of Main Point card
    count_label = f"{len(subpoints)} Sub-point{'s' if len(subpoints) != 1 else ''}"
    pill_w = 136
    draw.rounded_rectangle([width - 34 - pill_w, 34, width - 34, 74], radius=18, fill="#ECFDF5", outline="#10B981", width=2)
    bbox = draw.textbbox((0, 0), count_label, font=font_badge)
    tw = bbox[2] - bbox[0]
    th = bbox[3] - bbox[1]
    draw.text((width - 34 - pill_w / 2 - tw / 2, 54 - th / 2 - 2), count_label, fill="#064E3B", font=font_badge)

    if not shown:
        draw.text((44, 134), "No direct sub-points linked to this point yet.", fill="#64748B", font=font_sub)
    else:
        trunk_x = 48
        trunk_top = 92
        last_center_y = header_h + (len(shown) - 1) * (row_h + gap) + row_h // 2
        draw.line([(trunk_x, trunk_top), (trunk_x, last_center_y)], fill="#94A3B8", width=3)

        for idx, sp in enumerate(shown):
            y0 = header_h + idx * (row_h + gap)
            y1 = y0 + row_h
            cy = (y0 + y1) // 2
            selected = bool(sp.get("selected", True))

            branch_color = "#10B981" if selected else "#CBD5E1"
            card_fill = "#ECFDF5" if selected else "#FFFFFF"
            card_border = "#10B981" if selected else "#CBD5E1"
            num_fill = "#059669" if selected else "#64748B"

            # Horizontal connector branch
            draw.line([(trunk_x, cy), (82, cy)], fill=branch_color, width=3)
            draw.ellipse([trunk_x - 4, cy - 4, trunk_x + 4, cy + 4], fill=branch_color)

            # Sub-point node card
            draw.rounded_rectangle([82, y0, width - 24, y1], radius=10, fill=card_fill, outline=card_border, width=2)
            draw.rounded_rectangle([94, y0 + 9, 122, y1 - 9], radius=7, fill=num_fill)
            num_str = str(idx + 1)
            nb = draw.textbbox((0, 0), num_str, font=font_meta)
            draw.text((108 - (nb[2] - nb[0]) / 2, cy - (nb[3] - nb[1]) / 2 - 2), num_str, fill="#FFFFFF", font=font_meta)

            sp_label = _clip(sp.get("label") or sp.get("slide_title") or f"Sub-point {idx + 1}", 42)
            draw.text((134, y0 + 13), sp_label, fill="#0F172A", font=font_sub)

            b_cnt = int(sp.get("bullets_count", 0) or 0)
            status_txt = f"{b_cnt}b" if b_cnt else ("ON" if selected else "OFF")
            sb = draw.textbbox((0, 0), status_txt, font=font_meta)
            draw.text((width - 40 - (sb[2] - sb[0]), y0 + 15), status_txt, fill="#047857" if selected else "#64748B", font=font_meta)

    if overflow > 0:
        draw.text((82, height - 30), f"+ {overflow} more sub-point(s) directly linked...", fill="#1D4ED8", font=font_meta)

    buf = BytesIO()
    img.save(buf, format="PNG")
    raw = buf.getvalue()
    if save_path is not None:
        save_path.parent.mkdir(parents=True, exist_ok=True)
        save_path.write_bytes(raw)
    return raw
