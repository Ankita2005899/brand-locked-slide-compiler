"""Self-contained single-file Interactive HTML Deck generator for SlideVault.

Zero external CDNs, zero Google Fonts, and 100% offline: embeds the background-removed
institutional logo and selected local document media as inline base64 data URIs.
Features clickable topic/section jump navigation, expandable sub-point drawers,
formula/takeaway toggles, diagram lightbox zoom, keyboard shortcuts, and print CSS.
"""

from __future__ import annotations

import base64
import html
import json
import mimetypes
from datetime import datetime
from pathlib import Path
from typing import Any

from backend.pptx_compiler import PRESET_THEMES, _prepare_transparent_logo, normalize_preset


def _file_to_data_uri(path: Path) -> str:
    if not path.exists() or not path.is_file():
        return ""
    mime, _ = mimetypes.guess_type(str(path))
    mime = mime or "image/png"
    b64 = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:{mime};base64,{b64}"


def _logo_data_uri(logo_path: Path | None) -> str:
    if not logo_path or not logo_path.exists():
        return ""
    prepared = _prepare_transparent_logo(logo_path)
    if prepared is not None:
        stream, _, _ = prepared
        b64 = base64.b64encode(stream.getvalue()).decode("ascii")
        return f"data:image/png;base64,{b64}"
    return _file_to_data_uri(logo_path)


def _rgb_hex(rgb_obj: Any) -> str:
    return f"#{str(rgb_obj)}"


def compile_interactive_html(
    institution: dict[str, Any],
    course: dict[str, Any],
    selected_units: list[dict[str, Any]],
    lecture_title: str,
    instructor_name: str,
    lecture_date: str,
    logo_path: Path | None = None,
    deck_preset: str = "lecture",
    custom_notes: str = "",
    custom_bullets: list[str] | None = None,
) -> str:
    """Build a self-contained single-file HTML interactive presentation."""
    preset = normalize_preset(deck_preset)
    theme = PRESET_THEMES[preset]

    palette = {
        "canvas": _rgb_hex(theme["canvas_bg"]),
        "primary": _rgb_hex(theme["primary"]),
        "dark": _rgb_hex(theme["dark_heading"]),
        "soft": _rgb_hex(theme["soft_tint"]),
        "pill": _rgb_hex(theme.get("pill_bg", theme["soft_tint"])),
        "footer": _rgb_hex(theme.get("footer_bg", theme["soft_tint"])),
        "border": _rgb_hex(theme.get("callout_border") or theme["primary"]),
        "label": str(theme["label"]),
        "theme_name": str(theme["theme_name"]),
    }

    inst_name = institution.get("name", "SlideVault Institution")
    department = course.get("department") or institution.get("department", "Academic Department")
    course_code = course.get("course_code") or course.get("code", "COURSE")
    chapter_name = (course.get("title") or "").strip() or (
        selected_units[0].get("title", "Lecture Chapter") if selected_units else "Lecture Chapter"
    )
    faculty_name = (instructor_name or "").strip() or "Faculty Member"
    today_display = (lecture_date or "").strip() or datetime.now().strftime("%d %B %Y")
    logo_uri = _logo_data_uri(logo_path)

    cleaned_custom_bullets = [b.strip() for b in (custom_bullets or []) if b and b.strip()]

    slides_data: list[dict[str, Any]] = []
    topic_items: list[dict[str, Any]] = []
    subtopic_items: list[dict[str, Any]] = []

    # Collect content slides cleanly first (Cover at index 0 is inserted once targets are known)
    content_slides: list[dict[str, Any]] = []
    for unit in selected_units:
        for topic in unit.get("topics", []):
            topic_title = (topic.get("title") or "Topic").strip()
            objective = (topic.get("learning_objective") or "").strip()
            sps = topic.get("subpoints", [])
            if sps and not any(t["title"] == topic_title for t in topic_items):
                topic_items.append({"title": topic_title, "slide_idx": len(content_slides) + 1})

            for sp in sps:
                sp_title = (sp.get("slide_title") or sp.get("label") or topic_title).strip()
                bullets = [b.strip() for b in (sp.get("bullets") or []) if b and b.strip()] or [sp_title]
                note = (sp.get("formula_or_note") or "").strip()
                imgs: list[dict[str, str]] = []
                for idx_im, im_path_raw in enumerate(sp.get("image_paths", []) or [], start=1):
                    im_path = Path(im_path_raw)
                    data_uri = _file_to_data_uri(im_path)
                    if data_uri:
                        imgs.append(
                            {
                                "src": data_uri,
                                "caption": f"Figure {idx_im}: {sp_title[:46]}",
                            }
                        )

                slide_idx = len(content_slides) + 1
                subtopic_items.append({"title": sp_title, "slide_idx": slide_idx, "note": note})
                content_slides.append(
                    {
                        "kind": "content",
                        "title": sp_title,
                        "section": topic_title,
                        "objective": objective,
                        "bullets": bullets,
                        "formula_or_note": note,
                        "images": imgs,
                    }
                )

    if cleaned_custom_bullets:
        slide_idx = len(content_slides) + 1
        subtopic_items.append({"title": "Instructor Additional Notes", "slide_idx": slide_idx, "note": custom_notes})
        content_slides.append(
            {
                "kind": "content",
                "title": "Instructor Additional Notes & Custom Points",
                "section": "Faculty Additions",
                "objective": "",
                "bullets": cleaned_custom_bullets,
                "formula_or_note": (custom_notes or "").strip(),
                "images": [],
            }
        )

    closing_idx = len(content_slides) + 1
    hero_title = (lecture_title or "").strip() or chapter_name
    if len(subtopic_items) == 1 and hero_title.lower() == chapter_name.lower():
        hero_title = subtopic_items[0]["title"]

    slides_data.append(
        {
            "kind": "cover",
            "title": hero_title,
            "chapter": chapter_name,
            "topics": topic_items,
            "subtopics": subtopic_items,
            "closing_idx": closing_idx,
        }
    )
    slides_data.extend(content_slides)

    default_closing = {
        "lecture": [
            "Review today's selected concepts and key mechanisms.",
            "Attempt tutorial problems before the next lecture.",
            "Use the slide-jump chips on the left to revisit any concept.",
        ],
        "revision": [
            "Drill every highlighted takeaway and formula toggle.",
            "Compare core differences & edge cases across sections.",
            "Review zoomed diagrams prior to timed exam practice.",
        ],
        "practical": [
            "Verify every step locally against sample test inputs.",
            "Cross-check network/algorithm diagrams with your output.",
            "Submit screenshots and lab notes before the deadline.",
        ],
    }[preset]
    closing_notes = [ln.strip("• ").strip() for ln in (custom_notes or "").splitlines() if ln.strip()] or default_closing

    slides_data.append(
        {
            "kind": "closing",
            "title": {
                "lecture": "Key Takeaways & Discussion",
                "revision": "Exam Rapid-Recall & Summary",
                "practical": "Hands-On Lab Checklist & Wrap-Up",
            }[preset],
            "subtopics": subtopic_items,
            "notes": closing_notes,
        }
    )

    payload_json = json.dumps(
        {
            "inst_name": inst_name,
            "department": department,
            "course_code": course_code,
            "chapter_name": chapter_name,
            "faculty_name": faculty_name,
            "today_display": today_display,
            "preset": preset,
            "palette": palette,
            "logo_uri": logo_uri,
            "slides": slides_data,
        },
        ensure_ascii=False,
    ).replace("</", "<\\/")

    safe_doc_title = html.escape(f"{hero_title} — Interactive Deck ({palette['label']})")

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>{safe_doc_title}</title>
  <style>
    :root {{
      --canvas: {palette['canvas']};
      --primary: {palette['primary']};
      --dark: {palette['dark']};
      --soft: {palette['soft']};
      --pill: {palette['pill']};
      --footer: {palette['footer']};
      --border: {palette['border']};
      --text: #1E293B;
      --muted: #64748B;
      --rule: #CBD5E1;
    }}
    * {{ box-sizing: border-box; margin: 0; padding: 0; }}
    body {{
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Calibri, Arial, sans-serif;
      background: #E2E8F0;
      color: var(--text);
      min-height: 100vh;
      display: flex;
      flex-direction: column;
      align-items: center;
      padding: 1rem 1rem 4.25rem;
    }}
    .deck-stage {{
      width: 100%;
      max-width: 1200px;
      background: var(--canvas);
      border-radius: 14px;
      box-shadow: 0 18px 42px rgba(15, 23, 42, 0.14);
      overflow: hidden;
      border-left: 10px solid var(--dark);
      border-top: 6px solid var(--primary);
      display: flex;
      flex-direction: column;
      min-height: 675px;
    }}
    .slide-top {{
      display: flex;
      align-items: flex-start;
      justify-content: space-between;
      gap: 1rem;
      padding: 1.25rem 2.25rem 0.65rem;
    }}
    .inst-name {{
      font-size: 0.78rem;
      font-weight: 800;
      letter-spacing: 0.05em;
      color: var(--dark);
      text-transform: uppercase;
    }}
    .inst-dept {{
      font-size: 0.78rem;
      color: var(--muted);
      margin-top: 0.18rem;
    }}
    .corner-logo {{
      max-height: 64px;
      max-width: 130px;
      object-fit: contain;
      flex-shrink: 0;
    }}
    .slide-body {{
      flex: 1;
      padding: 0.35rem 2.25rem 1.35rem;
      display: flex;
      flex-direction: column;
      gap: 0.9rem;
    }}
    .eyebrow {{
      font-size: 0.75rem;
      font-weight: 800;
      letter-spacing: 0.06em;
      color: var(--primary);
      text-transform: uppercase;
    }}
    h1.slide-title {{
      font-size: clamp(1.45rem, 2.5vw, 2.05rem);
      line-height: 1.18;
      color: var(--dark);
      font-weight: 800;
    }}
    .meta-row {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 0.65rem;
      font-size: 0.88rem;
      color: var(--muted);
      font-weight: 600;
    }}
    .mode-pill {{
      display: inline-flex;
      align-items: center;
      padding: 0.24rem 0.75rem;
      border-radius: 999px;
      font-size: 0.74rem;
      font-weight: 800;
      background: var(--pill);
      color: var(--dark);
      border: 1px solid var(--border);
    }}
    .split-grid {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 1.5rem;
      flex: 1;
      border-top: 1px solid var(--rule);
      padding-top: 1rem;
    }}
    .col-pane {{
      display: flex;
      flex-direction: column;
      gap: 0.65rem;
    }}
    .col-pane.has-divider {{
      border-left: 1px solid var(--rule);
      padding-left: 1.5rem;
    }}
    .section-head {{
      font-size: 0.95rem;
      font-weight: 800;
      color: var(--primary);
      display: flex;
      align-items: center;
      gap: 0.45rem;
    }}
    .drawer-list {{
      display: flex;
      flex-direction: column;
      gap: 0.55rem;
    }}
    .concept-drawer {{
      background: #FFFFFF;
      border: 1px solid #E2E8F0;
      border-left: 4px solid var(--primary);
      border-radius: 10px;
      padding: 0.65rem 0.85rem;
      cursor: pointer;
      transition: transform 0.14s ease, box-shadow 0.16s ease, border-color 0.16s ease;
    }}
    .concept-drawer:hover {{
      transform: translateY(-1px);
      box-shadow: 0 4px 12px rgba(15, 23, 42, 0.07);
      border-color: var(--primary);
    }}
    .concept-head {{
      display: flex;
      align-items: flex-start;
      justify-content: space-between;
      gap: 0.6rem;
      font-size: 0.95rem;
      line-height: 1.45;
      color: var(--text);
      font-weight: 500;
    }}
    .drawer-toggle-tag {{
      font-size: 0.72rem;
      font-weight: 700;
      color: var(--primary);
      white-space: nowrap;
      padding-top: 0.12rem;
    }}
    .concept-extra {{
      display: none;
      margin-top: 0.45rem;
      padding-top: 0.45rem;
      border-top: 1px dashed #E2E8F0;
      font-size: 0.84rem;
      color: var(--muted);
    }}
    .concept-drawer.open .concept-extra {{
      display: block;
    }}
    .diagram-frame {{
      background: #FFFFFF;
      border: 1px solid #E2E8F0;
      border-radius: 12px;
      padding: 0.75rem;
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      flex: 1;
      min-height: 280px;
    }}
    .diagram-img {{
      max-width: 100%;
      max-height: 360px;
      object-fit: contain;
      cursor: zoom-in;
      border-radius: 6px;
    }}
    .diagram-caption {{
      margin-top: 0.45rem;
      font-size: 0.78rem;
      color: var(--muted);
      font-style: italic;
      text-align: center;
    }}
    .callout-box {{
      background: var(--soft);
      border: 1px solid var(--border);
      border-left: 5px solid var(--primary);
      border-radius: 10px;
      padding: 0.65rem 0.95rem;
    }}
    .callout-bar {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 0.6rem;
    }}
    .callout-title {{
      font-size: 0.74rem;
      font-weight: 800;
      letter-spacing: 0.04em;
      color: var(--primary);
      text-transform: uppercase;
    }}
    .callout-text {{
      margin-top: 0.3rem;
      font-size: 0.9rem;
      font-weight: 700;
      color: var(--dark);
    }}
    .callout-box.collapsed .callout-text {{
      display: none;
    }}
    .jump-card {{
      background: var(--soft);
      border: 1px solid var(--border);
      border-left: 5px solid var(--primary);
      border-radius: 12px;
      padding: 1rem 1.1rem;
      display: flex;
      flex-direction: column;
      gap: 0.5rem;
    }}
    .jump-btn {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      width: 100%;
      text-align: left;
      padding: 0.5rem 0.75rem;
      border-radius: 8px;
      border: 1px solid #E2E8F0;
      background: #FFFFFF;
      color: var(--dark);
      font-family: inherit;
      font-size: 0.86rem;
      font-weight: 600;
      cursor: pointer;
      transition: background-color 0.14s ease, border-color 0.14s ease;
    }}
    .jump-btn:hover {{
      background: var(--pill);
      border-color: var(--primary);
    }}
    .action-row {{
      display: flex;
      flex-wrap: wrap;
      gap: 0.65rem;
      margin-top: 0.25rem;
    }}
    .btn {{
      padding: 0.5rem 0.95rem;
      border-radius: 999px;
      border: 1px solid var(--border);
      background: #FFFFFF;
      color: var(--dark);
      font-family: inherit;
      font-size: 0.82rem;
      font-weight: 700;
      cursor: pointer;
    }}
    .btn.primary {{
      background: var(--primary);
      border-color: var(--primary);
      color: #FFFFFF;
    }}
    .slide-footer {{
      background: var(--footer);
      border-top: 1px solid var(--rule);
      padding: 0.65rem 2.25rem;
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 0.5rem;
      font-size: 0.78rem;
      color: var(--muted);
    }}
    .slide-footer strong {{
      color: var(--dark);
    }}
    .dock {{
      position: fixed;
      bottom: 0.75rem;
      left: 50%;
      transform: translateX(-50%);
      background: rgba(15, 23, 42, 0.92);
      color: #FFFFFF;
      padding: 0.45rem 0.85rem;
      border-radius: 999px;
      display: flex;
      align-items: center;
      gap: 0.55rem;
      box-shadow: 0 10px 26px rgba(15, 23, 42, 0.28);
      z-index: 40;
    }}
    .dock button {{
      background: rgba(255, 255, 255, 0.14);
      color: #FFFFFF;
      border: 0;
      border-radius: 999px;
      padding: 0.36rem 0.78rem;
      font-family: inherit;
      font-size: 0.78rem;
      font-weight: 700;
      cursor: pointer;
    }}
    .dock button:hover {{ background: var(--primary); }}
    .dock button:disabled {{ opacity: 0.4; cursor: not-allowed; }}
    .index-drawer, .lightbox {{
      display: none;
      position: fixed;
      inset: 0;
      background: rgba(15, 23, 42, 0.72);
      z-index: 60;
      align-items: center;
      justify-content: center;
      padding: 1.5rem;
    }}
    .index-drawer.open, .lightbox.open {{ display: flex; }}
    .index-modal {{
      background: #FFFFFF;
      color: var(--text);
      width: 100%;
      max-width: 680px;
      max-height: 82vh;
      overflow-y: auto;
      border-radius: 14px;
      padding: 1.25rem;
      display: flex;
      flex-direction: column;
      gap: 0.65rem;
    }}
    .lightbox img {{
      max-width: 92vw;
      max-height: 88vh;
      border-radius: 10px;
      background: #FFFFFF;
      padding: 0.5rem;
      box-shadow: 0 18px 40px rgba(0, 0, 0, 0.45);
    }}
    @media (max-width: 860px) {{
      .split-grid {{ grid-template-columns: 1fr; }}
      .col-pane.has-divider {{ border-left: 0; border-top: 1px solid var(--rule); padding-left: 0; padding-top: 1rem; }}
    }}
    @media print {{
      body {{ background: #FFFFFF; padding: 0; }}
      .dock, .index-drawer, .lightbox, .action-row, .drawer-toggle-tag {{ display: none !important; }}
      .deck-stage {{ box-shadow: none; max-width: none; border-radius: 0; min-height: auto; page-break-after: always; }}
    }}
  </style>
</head>
<body>
  <main class="deck-stage" id="deck-stage"></main>

  <nav class="dock" aria-label="Slide Navigation">
    <button type="button" id="nav-home" title="Cover Slide (Home)">Cover</button>
    <button type="button" id="nav-prev" title="Previous Slide (ArrowLeft)">&larr; Prev</button>
    <span id="nav-counter" style="font-size:0.78rem;font-weight:700;padding:0 0.35rem;">1 / 1</span>
    <button type="button" id="nav-next" title="Next Slide (ArrowRight)">Next &rarr;</button>
    <button type="button" id="nav-index">Jump Index</button>
    <button type="button" id="nav-print" onclick="window.print()">Print / PDF</button>
  </nav>

  <div class="index-drawer" id="index-drawer" role="dialog" aria-modal="true" aria-label="Slide Jump Index">
    <div class="index-modal">
      <div style="display:flex;justify-content:space-between;align-items:center;">
        <strong style="font-size:1rem;color:var(--dark);">Jump to Any Slide</strong>
        <button type="button" class="btn" id="close-index">Close (Esc)</button>
      </div>
      <div id="index-list" style="display:flex;flex-direction:column;gap:0.45rem;"></div>
    </div>
  </div>

  <div class="lightbox" id="lightbox" role="dialog" aria-modal="true" aria-label="Zoomed Diagram">
    <img id="lightbox-img" src="" alt="Zoomed Diagram" />
  </div>

  <script id="deck-data" type="application/json">{payload_json}</script>
  <script>
    const DATA = JSON.parse(document.getElementById("deck-data").textContent);
    let current = 0;

    function esc(s) {{
      return String(s || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
    }}

    function topHeaderHtml() {{
      return `
        <header class="slide-top">
          <div>
            <div class="inst-name">${{esc(DATA.inst_name)}}</div>
            <div class="inst-dept">${{esc(DATA.department)}}</div>
          </div>
          ${{DATA.logo_uri ? `<img class="corner-logo" src="${{DATA.logo_uri}}" alt="College Logo" />` : ""}}
        </header>
      `;
    }}

    function footerHtml(topicLabel, idx) {{
      return `
        <footer class="slide-footer">
          <span>${{esc(DATA.faculty_name)}} &nbsp;|&nbsp; ${{esc(DATA.department)}}</span>
          <span>${{esc(topicLabel)}} &mdash; ${{esc(DATA.palette.label)}}</span>
          <strong>Date: ${{esc(DATA.today_display)}} &nbsp;|&nbsp; Slide ${{idx + 1}} of ${{DATA.slides.length}}</strong>
        </footer>
      `;
    }}

    function renderSlide(idx) {{
      current = Math.max(0, Math.min(idx, DATA.slides.length - 1));
      const s = DATA.slides[current];
      const stage = document.getElementById("deck-stage");
      let body = "";

      if (s.kind === "cover") {{
        body = `
          <div class="slide-body">
            <div class="eyebrow">CHAPTER: ${{esc(s.chapter)}}</div>
            <h1 class="slide-title">${{esc(s.title)}}</h1>
            <div class="meta-row">
              <span>Professor: ${{esc(DATA.faculty_name)}}</span>
              <span>&bull;</span>
              <span>Date: ${{esc(DATA.today_display)}}</span>
              <span class="mode-pill">${{esc(DATA.palette.label)}} &bull; ${{esc(DATA.course_code)}}</span>
            </div>
            <div class="action-row">
              ${{DATA.slides.length > 1 ? `<button type="button" class="btn primary" data-jump="1">&#9654; Start Presentation</button>` : ""}}
              <button type="button" class="btn" id="cover-open-index">&#9776; Slide Index (${{DATA.slides.length}})</button>
              <button type="button" class="btn" data-jump="${{s.closing_idx}}">Key Takeaways &rarr;</button>
            </div>
            <div class="split-grid">
              <div class="jump-card">
                <div class="section-head">&#9679; TOPICS COVERED TODAY</div>
                ${{(s.topics || []).map((t, i) => `
                  <button type="button" class="jump-btn" data-jump="${{t.slide_idx}}">
                    <span>${{i + 1}}. ${{esc(t.title)}}</span>
                    <span style="color:var(--primary);">Slide ${{t.slide_idx + 1}} &rarr;</span>
                  </button>
                `).join("") || `<div class="inst-dept">${{esc(s.title)}}</div>`}}
              </div>
              <div class="jump-card" style="background:#FFFFFF;">
                <div class="section-head">&#9679; SUBTOPICS WE ARE LEARNING TODAY</div>
                ${{(s.subtopics || []).map((sp) => `
                  <button type="button" class="jump-btn" data-jump="${{sp.slide_idx}}">
                    <span>&#9656; ${{esc(sp.title)}}</span>
                    <span style="color:var(--primary);">Slide ${{sp.slide_idx + 1}} &rarr;</span>
                  </button>
                `).join("")}}
              </div>
            </div>
          </div>
        `;
      }} else if (s.kind === "closing") {{
        body = `
          <div class="slide-body">
            <h1 class="slide-title">${{esc(s.title)}}</h1>
            <div class="meta-row">
              <span>${{esc(DATA.faculty_name)}} &nbsp;|&nbsp; ${{esc(DATA.palette.label)}}</span>
              <span class="mode-pill">WRAP-UP &amp; NOTES</span>
            </div>
            <div class="split-grid">
              <div class="col-pane">
                <div class="section-head">&#9679; Concepts Covered (Click to Revisit)</div>
                <div class="drawer-list">
                  ${{(s.subtopics || []).map((sp) => `
                    <button type="button" class="jump-btn" data-jump="${{sp.slide_idx}}">
                      <span>${{esc(sp.title)}}</span>
                      <span style="color:var(--primary);">Slide ${{sp.slide_idx + 1}} &rarr;</span>
                    </button>
                  `).join("")}}
                </div>
              </div>
              <div class="col-pane has-divider">
                <div class="jump-card" style="height:100%;">
                  <div class="section-head">&#9679; Faculty Notes &amp; Next Steps</div>
                  <div class="drawer-list">
                    ${{(s.notes || []).map((n) => `<div style="font-size:0.94rem;line-height:1.5;color:var(--dark);">&bull; ${{esc(n)}}</div>`).join("")}}
                  </div>
                </div>
              </div>
            </div>
          </div>
        `;
      }} else {{
        const hasImgs = (s.images || []).length > 0;
        const leftBullets = hasImgs ? s.bullets : s.bullets.slice(0, Math.ceil(s.bullets.length / 2));
        const rightBullets = hasImgs ? [] : s.bullets.slice(Math.ceil(s.bullets.length / 2));
        const renderDrawers = (list, offset) => list.map((b, i) => `
          <div class="concept-drawer" role="button" tabindex="0">
            <div class="concept-head">
              <span><strong style="color:var(--primary);">${{offset + i + 1}}.</strong> ${{esc(b)}}</span>
              <span class="drawer-toggle-tag">Expand</span>
            </div>
            <div class="concept-extra">
              Section: <strong>${{esc(s.section)}}</strong>${{s.objective ? ` &mdash; ${{esc(s.objective)}}` : ""}}
            </div>
          </div>
        `).join("");

        body = `
          <div class="slide-body">
            <h1 class="slide-title">${{esc(s.title)}}</h1>
            <div class="meta-row">
              <span>${{esc(DATA.faculty_name)}} &nbsp;|&nbsp; ${{esc(s.section)}}</span>
              <span class="mode-pill">${{esc(DATA.preset.toUpperCase())}} &bull; ${{esc(DATA.course_code)}}</span>
            </div>
            <div class="split-grid" style="${{(!hasImgs && !rightBullets.length) ? 'grid-template-columns:1fr;' : ''}}">
              <div class="col-pane">
                <div class="section-head">&#9679; Core Concepts</div>
                <div class="drawer-list">${{renderDrawers(leftBullets, 0)}}</div>
              </div>
              ${{hasImgs ? `
                <div class="col-pane has-divider">
                  <div class="section-head">&#9679; Visual Diagram <span style="font-size:0.75rem;color:var(--muted);font-weight:600;">(Click image to zoom)</span></div>
                  <div class="diagram-frame">
                    ${{s.images.map((im) => `
                      <img class="diagram-img" src="${{im.src}}" alt="${{esc(im.caption)}}" title="Click to zoom diagram" />
                      <div class="diagram-caption">${{esc(im.caption)}}</div>
                    `).join("")}}
                  </div>
                </div>
              ` : (rightBullets.length ? `
                <div class="col-pane has-divider">
                  <div class="section-head">&#9679; Key Details &amp; Application</div>
                  <div class="drawer-list">${{renderDrawers(rightBullets, leftBullets.length)}}</div>
                </div>
              ` : "")}}
            </div>
            ${{s.formula_or_note ? `
              <div class="callout-box" id="slide-callout">
                <div class="callout-bar">
                  <span class="callout-title">KEY TAKEAWAY / FORMULA</span>
                  <button type="button" class="btn" id="toggle-callout" style="padding:0.2rem 0.65rem;font-size:0.74rem;">Hide Note</button>
                </div>
                <div class="callout-text">${{esc(s.formula_or_note)}}</div>
              </div>
            ` : ""}}
          </div>
        `;
      }}

      stage.innerHTML = topHeaderHtml() + body + footerHtml(DATA.chapter_name, current);
      document.getElementById("nav-counter").textContent = `${{current + 1}} / ${{DATA.slides.length}}`;
      document.getElementById("nav-prev").disabled = current === 0;
      document.getElementById("nav-next").disabled = current === DATA.slides.length - 1;

      stage.querySelectorAll("[data-jump]").forEach((btn) => {{
        btn.addEventListener("click", () => renderSlide(parseInt(btn.dataset.jump, 10)));
      }});
      const coverIdxBtn = document.getElementById("cover-open-index");
      if (coverIdxBtn) coverIdxBtn.addEventListener("click", openIndexDrawer);

      stage.querySelectorAll(".concept-drawer").forEach((dr) => {{
        const toggle = () => {{
          dr.classList.toggle("open");
          const tag = dr.querySelector(".drawer-toggle-tag");
          if (tag) tag.textContent = dr.classList.contains("open") ? "Hide" : "Expand";
        }};
        dr.addEventListener("click", toggle);
        dr.addEventListener("keydown", (e) => {{ if (e.key === "Enter" || e.key === " ") {{ e.preventDefault(); toggle(); }} }});
      }});

      const toggleCalloutBtn = document.getElementById("toggle-callout");
      if (toggleCalloutBtn) {{
        toggleCalloutBtn.addEventListener("click", () => {{
          const box = document.getElementById("slide-callout");
          box.classList.toggle("collapsed");
          toggleCalloutBtn.textContent = box.classList.contains("collapsed") ? "Show Note" : "Hide Note";
        }});
      }}

      stage.querySelectorAll(".diagram-img").forEach((img) => {{
        img.addEventListener("click", () => {{
          document.getElementById("lightbox-img").src = img.src;
          document.getElementById("lightbox").classList.add("open");
        }});
      }});
    }}

    function openIndexDrawer() {{
      const list = document.getElementById("index-list");
      list.innerHTML = DATA.slides.map((s, i) => `
        <button type="button" class="jump-btn" data-idx="${{i}}">
          <span>${{i + 1}}. ${{esc(s.title)}}</span>
          <span style="color:var(--primary);">${{i === current ? "Current" : "Jump &rarr;"}}</span>
        </button>
      `).join("");
      list.querySelectorAll("[data-idx]").forEach((b) => {{
        b.addEventListener("click", () => {{
          document.getElementById("index-drawer").classList.remove("open");
          renderSlide(parseInt(b.dataset.idx, 10));
        }});
      }});
      document.getElementById("index-drawer").classList.add("open");
    }}

    document.getElementById("nav-home").addEventListener("click", () => renderSlide(0));
    document.getElementById("nav-prev").addEventListener("click", () => renderSlide(current - 1));
    document.getElementById("nav-next").addEventListener("click", () => renderSlide(current + 1));
    document.getElementById("nav-index").addEventListener("click", openIndexDrawer);
    document.getElementById("close-index").addEventListener("click", () => document.getElementById("index-drawer").classList.remove("open"));
    document.getElementById("lightbox").addEventListener("click", () => document.getElementById("lightbox").classList.remove("open"));

    document.addEventListener("keydown", (e) => {{
      if (e.key === "Escape") {{
        document.getElementById("index-drawer").classList.remove("open");
        document.getElementById("lightbox").classList.remove("open");
      }} else if (e.key === "ArrowRight") {{
        renderSlide(current + 1);
      }} else if (e.key === "ArrowLeft") {{
        renderSlide(current - 1);
      }} else if (e.key === "Home") {{
        renderSlide(0);
      }} else if (e.key === "End") {{
        renderSlide(DATA.slides.length - 1);
      }}
    }});

    renderSlide(0);
  </script>
</body>
</html>
"""
