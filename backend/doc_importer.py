"""Offline-first document-to-checkbox parser and local temp/session cache.

Supports .pptx, .pdf, .docx, and .md files without any network or cloud API calls.
Parses slide titles / headings into Main Points and bullets / paragraphs into Sub-points,
saves extracted images under media/<doc_id>/ linked to their corresponding nodes,
and persists parsed sections under a local temp cache keyed by doc_id.
"""

from __future__ import annotations

import json
import re
import tempfile
import uuid
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path
from typing import Any

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pypdf import PdfReader

BASE_DIR = Path(__file__).resolve().parent.parent
CACHE_ROOT = Path(tempfile.gettempdir()) / "slidevault_doc_cache"
MEDIA_ROOT = BASE_DIR / "media"
BANK_STORE_PATH = BASE_DIR / "data" / "bank_store.json"
SUPPORTED_EXTENSIONS = {".pptx", ".pdf", ".docx", ".md"}
MAX_IMPORT_BYTES = 25 * 1024 * 1024  # 25 MB local safety limit

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"


def _clean_line(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "")).strip()


def _short_label(text: str, max_len: int = 58) -> str:
    cleaned = _clean_line(text)
    if len(cleaned) <= max_len:
        return cleaned
    cut = cleaned[: max_len - 3].rsplit(" ", 1)[0].rstrip(" ,;:-")
    return f"{cut or cleaned[: max_len - 3]}..."


def _split_into_concise_bullets(text: str, max_bullets: int = 5) -> list[str]:
    """Split a long paragraph into 1-5 concise bullets; keep short text as a single bullet."""
    cleaned = _clean_line(text)
    if not cleaned:
        return []
    if len(cleaned) <= 130:
        return [cleaned]
    sentences = [s.strip() for s in re.split(r"(?<=[.!?])\s+", cleaned) if s.strip()]
    if len(sentences) > 1:
        return sentences[:max_bullets]
    parts = [p.strip() for p in re.split(r"[;]\s+", cleaned) if p.strip()]
    return parts[:max_bullets] if len(parts) > 1 else [cleaned]


def _make_subpoint(
    mp_id: str,
    idx: int,
    label_source: str,
    bullets: list[str],
    formula_or_note: str = "",
    default_selected: bool = True,
    images: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    clean_bullets = [_clean_line(b) for b in bullets if _clean_line(b)]
    if not clean_bullets and _clean_line(label_source):
        clean_bullets = [_clean_line(label_source)]
    return {
        "id": f"{mp_id}-sp-{idx}",
        "label": _short_label(label_source or (clean_bullets[0] if clean_bullets else f"Point {idx}")),
        "slide_title": _clean_line(label_source) or f"Point {idx}",
        "bullets": clean_bullets[:5],
        "formula_or_note": _clean_line(formula_or_note),
        "images": images or [],
        "default_selected": default_selected,
    }


def _save_media_bytes(
    media_dir: Path,
    doc_id: str,
    filename: str,
    raw: bytes,
    page_or_slide: int,
) -> dict[str, Any] | None:
    """Save extracted image under media/<doc_id>/ and normalize unsupported raster formats to PNG."""
    if not raw:
        return None
    media_dir.mkdir(parents=True, exist_ok=True)
    safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", filename) or f"img_{uuid.uuid4().hex[:6]}.png"
    out_path = media_dir / safe_name
    width, height = 0, 0
    try:
        with Image.open(BytesIO(raw)) as im:
            width, height = im.size
            if width < 12 or height < 12:
                return None
            ext = Path(safe_name).suffix.lower()
            if ext not in {".png", ".jpg", ".jpeg"}:
                safe_name = f"{Path(safe_name).stem}.png"
                out_path = media_dir / safe_name
                im.convert("RGBA").save(out_path, format="PNG")
            else:
                out_path.write_bytes(raw)
    except Exception:
        return None

    return {
        "id": f"img-{uuid.uuid4().hex[:8]}",
        "name": safe_name,
        "url": f"/api/import-doc/{doc_id}/media/{safe_name}",
        "page_or_slide": page_or_slide,
        "width": width,
        "height": height,
        "enabled": True,
    }


# ---------------------------------------------------------------------------
# Format Parsers
# ---------------------------------------------------------------------------

def _parse_pptx(raw_bytes: bytes, doc_id: str, media_dir: Path) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    prs = Presentation(BytesIO(raw_bytes))
    main_points: list[dict[str, Any]] = []
    raw_sections: list[dict[str, Any]] = []
    media_list: list[dict[str, Any]] = []

    for s_idx, slide in enumerate(prs.slides, start=1):
        mp_id = f"mp-{s_idx}"
        title_text = ""
        if slide.shapes.title and slide.shapes.title.has_text_frame:
            title_text = _clean_line(slide.shapes.title.text_frame.text)

        notes_text = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes_text = _clean_line(slide.notes_slide.notes_text_frame.text)

        paragraphs: list[tuple[int, str]] = []
        slide_images: list[dict[str, Any]] = []
        img_counter = 0

        for shape in slide.shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                img_counter += 1
                ext = shape.image.ext or "png"
                m_info = _save_media_bytes(
                    media_dir,
                    doc_id,
                    f"slide_{s_idx}_img_{img_counter}.{ext}",
                    shape.image.blob,
                    s_idx,
                )
                if m_info:
                    media_list.append(m_info)
                    slide_images.append(m_info)
                continue

            if shape.has_text_frame:
                if slide.shapes.title is not None and shape == slide.shapes.title:
                    continue
                for p in shape.text_frame.paragraphs:
                    txt = _clean_line(p.text)
                    if not txt:
                        continue
                    if not title_text and len(txt) <= 95:
                        title_text = txt
                    else:
                        paragraphs.append((p.level or 0, txt))

            if shape.has_table:
                for row in shape.table.rows:
                    cells = [_clean_line(c.text) for c in row.cells if _clean_line(c.text)]
                    if cells:
                        paragraphs.append((0, " | ".join(cells)))

        if not title_text:
            title_text = f"Slide {s_idx}"

        subpoints: list[dict[str, Any]] = []
        current_head: str | None = None
        current_children: list[str] = []

        def flush_sp() -> None:
            if current_head is None:
                return
            bullets = current_children if current_children else _split_into_concise_bullets(current_head)
            subpoints.append(
                _make_subpoint(
                    mp_id=mp_id,
                    idx=len(subpoints) + 1,
                    label_source=current_head,
                    bullets=bullets,
                    formula_or_note=notes_text if len(subpoints) == 0 else "",
                    default_selected=True,
                )
            )

        for lvl, txt in paragraphs:
            if lvl == 0 or current_head is None:
                flush_sp()
                current_head = txt
                current_children = []
            else:
                current_children.append(txt)
        flush_sp()

        if not subpoints and (notes_text or slide_images):
            subpoints.append(
                _make_subpoint(
                    mp_id=mp_id,
                    idx=1,
                    label_source=title_text,
                    bullets=_split_into_concise_bullets(notes_text or f"Visual slide: {title_text}"),
                    formula_or_note=notes_text,
                    default_selected=True,
                )
            )

        # Link slide's extracted images to its first Sub-point node (and Main Point metadata)
        if slide_images and subpoints:
            subpoints[0]["images"] = slide_images

        if subpoints:
            main_points.append(
                {
                    "id": mp_id,
                    "title": title_text,
                    "source_ref": f"Slide {s_idx}",
                    "notes": notes_text,
                    "images": slide_images,
                    "subpoints": subpoints,
                }
            )

        raw_sections.append(
            {
                "index": s_idx,
                "heading": title_text,
                "text": "\n".join(txt for _, txt in paragraphs),
                "notes": notes_text,
            }
        )

    return main_points, raw_sections, media_list


def _parse_docx(raw_bytes: bytes, doc_id: str, media_dir: Path) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    main_points: list[dict[str, Any]] = []
    raw_sections: list[dict[str, Any]] = []
    media_list: list[dict[str, Any]] = []
    rid_to_media: dict[str, dict[str, Any]] = {}
    used_media_names: set[str] = set()

    with zipfile.ZipFile(BytesIO(raw_bytes)) as zf:
        rels_map: dict[str, str] = {}
        if "word/_rels/document.xml.rels" in zf.namelist():
            rels_root = ET.fromstring(zf.read("word/_rels/document.xml.rels"))
            for rel in rels_root.iter(f"{REL_NS}Relationship"):
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "")
                if rid and target:
                    rels_map[rid] = target.lstrip("/")

        # Save all word/media/* assets under media/<doc_id>/
        media_by_zip_path: dict[str, dict[str, Any]] = {}
        for idx, member in enumerate(zf.namelist(), start=1):
            if member.startswith("word/media/") and not member.endswith("/"):
                m_info = _save_media_bytes(media_dir, doc_id, Path(member).name, zf.read(member), idx)
                if m_info:
                    media_list.append(m_info)
                    media_by_zip_path[member] = m_info
                    media_by_zip_path[member.replace("word/", "")] = m_info

        for rid, target in rels_map.items():
            if target in media_by_zip_path:
                rid_to_media[rid] = media_by_zip_path[target]
            elif f"word/{target}" in media_by_zip_path:
                rid_to_media[rid] = media_by_zip_path[f"word/{target}"]

        doc_xml = zf.read("word/document.xml")

    root = ET.fromstring(doc_xml)
    body = root.find(f"{W_NS}body")
    if body is None:
        return main_points, raw_sections, media_list

    # (is_heading, is_list_item, text, linked_images)
    blocks: list[tuple[bool, bool, str, list[dict[str, Any]]]] = []
    for child in body:
        tag = child.tag
        if tag == f"{W_NS}p":
            texts = [t.text or "" for t in child.iter(f"{W_NS}t")]
            line = _clean_line("".join(texts))

            para_images: list[dict[str, Any]] = []
            for blip in child.iter(f"{A_NS}blip"):
                rid = blip.attrib.get(f"{R_NS}embed") or blip.attrib.get("embed")
                if rid and rid in rid_to_media:
                    m_obj = dict(rid_to_media[rid])
                    used_media_names.add(m_obj["name"])
                    para_images.append(m_obj)

            if not line and not para_images:
                continue

            ppr = child.find(f"{W_NS}pPr")
            style_val = ""
            has_num = False
            if ppr is not None:
                pstyle = ppr.find(f"{W_NS}pStyle")
                if pstyle is not None:
                    style_val = (pstyle.attrib.get(f"{W_NS}val") or "").lower()
                has_num = ppr.find(f"{W_NS}numPr") is not None

            is_heading = bool(line) and style_val.startswith(("heading", "title", "subtitle"))
            is_list = has_num or "list" in style_val
            blocks.append((is_heading, is_list, line, para_images))
        elif tag == f"{W_NS}tbl":
            for tr in child.iter(f"{W_NS}tr"):
                row_cells = []
                for tc in tr.iter(f"{W_NS}tc"):
                    cell_text = _clean_line("".join(t.text or "" for t in tc.iter(f"{W_NS}t")))
                    if cell_text:
                        row_cells.append(cell_text)
                if row_cells:
                    blocks.append((False, True, " | ".join(row_cells), []))

    sections: list[dict[str, Any]] = []
    current_sec: dict[str, Any] | None = None

    for is_heading, is_list, line, para_images in blocks:
        if is_heading or current_sec is None:
            if is_heading:
                current_sec = {"title": line, "items": [], "images": list(para_images)}
                sections.append(current_sec)
            else:
                title_guess = _short_label(line, 65) if line else "Document Visual"
                current_sec = {"title": title_guess, "items": [], "images": []}
                sections.append(current_sec)
                if line and (len(line) > 65 or is_list) or para_images:
                    current_sec["items"].append({"text": line or title_guess, "images": para_images})
        else:
            if not line and para_images:
                # Attach standalone image paragraph to previous item in section or create visual item
                if current_sec["items"]:
                    current_sec["items"][-1]["images"].extend(para_images)
                else:
                    current_sec["items"].append({"text": f"Figure: {current_sec['title']}", "images": para_images})
            else:
                current_sec["items"].append({"text": line, "images": para_images})

    if len(sections) == 1 and len(sections[0]["items"]) > 8:
        sole = sections[0]
        chunked: list[dict[str, Any]] = []
        for c_idx in range(0, len(sole["items"]), 5):
            chunk_items = sole["items"][c_idx : c_idx + 5]
            part_num = c_idx // 5 + 1
            chunked.append({"title": f"{sole['title']} (Section {part_num})", "items": chunk_items, "images": []})
        sections = chunked

    for idx, sec in enumerate(sections, start=1):
        mp_id = f"mp-{idx}"
        items = sec["items"] or [{"text": sec["title"], "images": sec.get("images", [])}]
        subpoints = [
            _make_subpoint(
                mp_id=mp_id,
                idx=sp_idx,
                label_source=item["text"],
                bullets=_split_into_concise_bullets(item["text"]),
                formula_or_note=f"Source: {sec['title']}",
                default_selected=True,
                images=item.get("images", []),
            )
            for sp_idx, item in enumerate(items, start=1)
        ]
        # Attach any heading-level or unlinked media on first section/subpoint
        extra_imgs = [dict(m) for m in media_list if m["name"] not in used_media_names] if idx == 1 else []
        if sec.get("images"):
            subpoints[0]["images"].extend(sec["images"])
        if extra_imgs:
            subpoints[0]["images"].extend(extra_imgs)
            for m in extra_imgs:
                used_media_names.add(m["name"])

        mp_images = [img for sp in subpoints for img in sp.get("images", [])]
        main_points.append(
            {
                "id": mp_id,
                "title": sec["title"],
                "source_ref": f"Section {idx}",
                "notes": "",
                "images": mp_images,
                "subpoints": subpoints,
            }
        )
        raw_sections.append({"index": idx, "heading": sec["title"], "text": "\n".join(it["text"] for it in items)})

    return main_points, raw_sections, media_list


def _looks_like_heading(line: str) -> bool:
    if len(line) > 85 or len(line) < 3:
        return False
    if line.startswith(("-", "*", "•", "▪", "–")):
        return False
    if line.endswith((".", ",", ";")) and not re.match(r"^\d+(\.\d+)*\s+[A-Z]", line):
        return False
    if re.match(r"^(unit|chapter|module|section|part|slide|topic)\s+\d+", line, re.IGNORECASE):
        return True
    if re.match(r"^\d+(\.\d+)*[.:)]?\s+[A-Z]", line):
        return True
    words = line.split()
    if 1 <= len(words) <= 9 and (line.isupper() or line == line.title()):
        return True
    return False


def _merge_pdf_lines_to_items(lines: list[str]) -> list[str]:
    """Merge PDF line-wrapped fragments into coherent paragraphs/points instead of 1-line stubs."""
    merged: list[str] = []
    buf = ""
    for ln in lines:
        cleaned = re.sub(r"^[•▪\-*–]+\s*", "", _clean_line(ln)).strip()
        if not cleaned:
            continue
        is_explicit_bullet = bool(re.match(r"^([•▪\-*–]|\d+[.)]|\([a-z0-9]+\))\s+", _clean_line(ln), re.I))
        if is_explicit_bullet and buf:
            merged.append(buf.strip())
            buf = cleaned
            continue
        if not buf:
            buf = cleaned
        else:
            joiner = "" if buf.endswith("-") else " "
            if buf.endswith("-"):
                buf = buf[:-1] + cleaned
            else:
                buf = f"{buf}{joiner}{cleaned}"
        if buf.endswith((".", "!", "?", ":")) and not re.search(r"\b(?:fig|eq|dr|prof|mr|ms|no|vs|e\.g|i\.e|etc)\.$", buf, re.I) and len(buf) >= 75:
            merged.append(buf.strip())
            buf = ""
    if buf.strip():
        merged.append(buf.strip())
    return merged


def _parse_pdf(raw_bytes: bytes, doc_id: str, media_dir: Path) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    reader = PdfReader(BytesIO(raw_bytes))
    main_points: list[dict[str, Any]] = []
    raw_sections: list[dict[str, Any]] = []
    media_list: list[dict[str, Any]] = []

    for p_idx, page in enumerate(reader.pages, start=1):
        page_images: list[dict[str, Any]] = []
        try:
            for img_idx, img_obj in enumerate(page.images, start=1):
                m_info = _save_media_bytes(
                    media_dir,
                    doc_id,
                    f"page_{p_idx}_{img_idx}_{img_obj.name}",
                    img_obj.data,
                    p_idx,
                )
                if m_info:
                    media_list.append(m_info)
                    page_images.append(m_info)
        except Exception:
            pass

        raw_text = page.extract_text() or ""
        lines = [_clean_line(ln) for ln in raw_text.splitlines() if _clean_line(ln)]
        raw_sections.append({"index": p_idx, "heading": f"Page {p_idx}", "text": "\n".join(lines)})

        if not lines and not page_images:
            continue

        if not lines and page_images:
            mp_id = f"mp-{len(main_points) + 1}"
            sp = _make_subpoint(
                mp_id=mp_id,
                idx=1,
                label_source=f"Page {p_idx} Embedded Visual",
                bullets=[f"Visual diagram extracted from Page {p_idx} showing core architecture and signal flow."],
                formula_or_note=f"PDF Page {p_idx}",
                default_selected=True,
                images=page_images,
            )
            main_points.append(
                {
                    "id": mp_id,
                    "title": f"Page {p_idx} Visual",
                    "source_ref": f"Page {p_idx}",
                    "notes": "",
                    "images": page_images,
                    "subpoints": [sp],
                }
            )
            continue

        groups: list[dict[str, Any]] = []
        for ln in lines:
            clean_bullet = re.sub(r"^[•▪\-*–]+\s*", "", ln).strip()
            if _looks_like_heading(ln) and (not groups or groups[-1]["raw_lines"]):
                groups.append({"title": ln, "raw_lines": []})
            else:
                if not groups:
                    first_title = clean_bullet if len(clean_bullet) <= 72 else f"Page {p_idx}"
                    groups.append({"title": first_title, "raw_lines": []})
                    if first_title != clean_bullet:
                        groups[-1]["raw_lines"].append(ln)
                else:
                    groups[-1]["raw_lines"].append(ln)

        for g_idx, grp in enumerate(groups, start=1):
            mp_id = f"mp-{len(main_points) + 1}"
            items = _merge_pdf_lines_to_items(grp["raw_lines"]) or [grp["title"]]
            subpoints = [
                _make_subpoint(
                    mp_id=mp_id,
                    idx=sp_idx,
                    label_source=item,
                    bullets=_split_into_concise_bullets(item),
                    formula_or_note=f"PDF Page {p_idx} — {grp['title']}",
                    default_selected=True,
                )
                for sp_idx, item in enumerate(items[:10], start=1)
            ]
            attached_imgs = page_images if g_idx == 1 else []
            if attached_imgs and subpoints:
                subpoints[0]["images"] = attached_imgs
            main_points.append(
                {
                    "id": mp_id,
                    "title": grp["title"],
                    "source_ref": f"Page {p_idx}",
                    "notes": "",
                    "images": attached_imgs,
                    "subpoints": subpoints,
                }
            )

    return main_points, raw_sections, media_list


def _parse_markdown(raw_bytes: bytes) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    text = raw_bytes.decode("utf-8", errors="replace")
    main_points: list[dict[str, Any]] = []
    raw_sections: list[dict[str, Any]] = []

    sections: list[dict[str, Any]] = []
    current_sec: dict[str, Any] | None = None
    in_code = False
    code_buf: list[str] = []

    def ensure_sec(default_title: str = "Document Overview") -> dict[str, Any]:
        nonlocal current_sec
        if current_sec is None:
            current_sec = {"title": default_title, "subpoints": [], "notes": []}
            sections.append(current_sec)
        return current_sec

    for raw_line in text.splitlines():
        stripped = raw_line.strip()

        if stripped.startswith("```"):
            if not in_code:
                in_code = True
                code_buf = []
            else:
                in_code = False
                sec = ensure_sec()
                if code_buf:
                    sec["notes"].append("Code: " + " ; ".join(code_buf[:4]))
            continue

        if in_code:
            if stripped:
                code_buf.append(stripped)
            continue

        if not stripped:
            continue

        h_match = re.match(r"^(#{1,6})\s+(.+)$", stripped)
        if h_match:
            level = len(h_match.group(1))
            heading_text = _clean_line(h_match.group(2))
            if level <= 2 or current_sec is None:
                current_sec = {"title": heading_text, "subpoints": [], "notes": []}
                sections.append(current_sec)
            else:
                current_sec["subpoints"].append({"head": heading_text, "bullets": [], "note": ""})
            continue

        sec = ensure_sec()

        if stripped.startswith(">"):
            note_line = _clean_line(stripped.lstrip(">").strip())
            if sec["subpoints"]:
                prev_note = sec["subpoints"][-1]["note"]
                sec["subpoints"][-1]["note"] = f"{prev_note} {note_line}".strip()
            else:
                sec["notes"].append(note_line)
            continue

        indent = len(raw_line) - len(raw_line.lstrip(" \t"))
        b_match = re.match(r"^(?:[-*+]|\d+[.)])\s+(.+)$", stripped)
        if b_match:
            bullet_text = _clean_line(b_match.group(1))
            if indent >= 2 and sec["subpoints"]:
                sec["subpoints"][-1]["bullets"].append(bullet_text)
            else:
                sec["subpoints"].append({"head": bullet_text, "bullets": [], "note": ""})
            continue

        sec["subpoints"].append({"head": _clean_line(stripped), "bullets": [], "note": ""})

    for idx, sec in enumerate(sections, start=1):
        mp_id = f"mp-{idx}"
        sec_note = " ".join(sec["notes"]).strip()
        subpoints: list[dict[str, Any]] = []
        for sp_idx, sp in enumerate(sec["subpoints"], start=1):
            bullets = sp["bullets"] if sp["bullets"] else _split_into_concise_bullets(sp["head"])
            note = sp["note"] or (sec_note if sp_idx == 1 else "")
            subpoints.append(
                _make_subpoint(
                    mp_id=mp_id,
                    idx=sp_idx,
                    label_source=sp["head"],
                    bullets=bullets,
                    formula_or_note=note,
                    default_selected=True,
                )
            )

        if not subpoints:
            subpoints.append(
                _make_subpoint(
                    mp_id=mp_id,
                    idx=1,
                    label_source=sec["title"],
                    bullets=[sec["title"]],
                    formula_or_note=sec_note,
                    default_selected=True,
                )
            )

        main_points.append(
            {
                "id": mp_id,
                "title": sec["title"],
                "source_ref": f"Heading {idx}",
                "notes": sec_note,
                "images": [],
                "subpoints": subpoints,
            }
        )
        raw_sections.append(
            {
                "index": idx,
                "heading": sec["title"],
                "text": "\n".join(s["head"] for s in sec["subpoints"]),
                "notes": sec_note,
            }
        )

    return main_points, raw_sections, []


# ---------------------------------------------------------------------------
# Public Import, Media Lookup & Search API
# ---------------------------------------------------------------------------

def import_document_to_cache(filename: str, raw_bytes: bytes) -> dict[str, Any]:
    """Parse a local .pptx/.pdf/.docx/.md file and persist parsed sections + media/<doc_id>/."""
    ext = Path(filename or "").suffix.lower()
    if ext not in SUPPORTED_EXTENSIONS:
        raise ValueError(f"Unsupported file type '{ext}'. Allowed: .pptx, .pdf, .docx, .md")
    if not raw_bytes:
        raise ValueError("Uploaded document is empty.")
    if len(raw_bytes) > MAX_IMPORT_BYTES:
        raise ValueError("Document exceeds 25 MB limit.")

    doc_id = f"doc-{uuid.uuid4().hex[:8]}"
    session_dir = CACHE_ROOT / doc_id
    media_dir = MEDIA_ROOT / doc_id
    session_dir.mkdir(parents=True, exist_ok=True)
    (session_dir / f"source{ext}").write_bytes(raw_bytes)

    if ext == ".pptx":
        main_points, raw_sections, media_list = _parse_pptx(raw_bytes, doc_id, media_dir)
    elif ext == ".docx":
        main_points, raw_sections, media_list = _parse_docx(raw_bytes, doc_id, media_dir)
    elif ext == ".pdf":
        main_points, raw_sections, media_list = _parse_pdf(raw_bytes, doc_id, media_dir)
    else:
        main_points, raw_sections, media_list = _parse_markdown(raw_bytes)

    doc_record: dict[str, Any] = {
        "doc_id": doc_id,
        "filename": Path(filename).name,
        "doc_type": ext.lstrip("."),
        "title": Path(filename).stem.replace("_", " ").strip() or "Imported Document",
        "created_at": datetime.now(timezone.utc).isoformat(),
        "main_points_count": len(main_points),
        "subpoints_count": sum(len(mp.get("subpoints", [])) for mp in main_points),
        "media_dir": f"media/{doc_id}",
        "media": media_list,
        "main_points": main_points,
        "raw_sections": raw_sections,
    }

    (session_dir / "parsed.json").write_text(
        json.dumps(doc_record, indent=2, ensure_ascii=False),
        encoding="utf-8",
    )
    return doc_record


def _load_bank_store() -> dict[str, Any]:
    if not BANK_STORE_PATH.exists():
        return {"documents": []}
    try:
        data = json.loads(BANK_STORE_PATH.read_text(encoding="utf-8"))
        if isinstance(data, dict) and isinstance(data.get("documents"), list):
            return data
    except Exception:
        pass
    return {"documents": []}


def _save_bank_store(store: dict[str, Any]) -> None:
    BANK_STORE_PATH.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = BANK_STORE_PATH.with_suffix(".json.tmp")
    tmp_path.write_text(json.dumps(store, indent=2, ensure_ascii=False), encoding="utf-8")
    tmp_path.replace(BANK_STORE_PATH)


def save_doc_to_bank_store(
    filename: str,
    raw_bytes: bytes,
    course_code: str = "",
    department: str = "",
    custom_title: str = "",
) -> dict[str, Any]:
    """Parse a document offline, store media under media/<doc_id>/, and persist permanently in data/bank_store.json."""
    record = import_document_to_cache(filename, raw_bytes)
    if course_code.strip():
        record["course_code"] = course_code.strip().upper()
    if department.strip():
        record["department"] = department.strip()
    if custom_title.strip():
        record["title"] = custom_title.strip()
    record["persisted"] = True

    store = _load_bank_store()
    store["documents"].insert(0, record)
    _save_bank_store(store)

    # Permanently archive raw uploaded document bytes under data/uploads/<doc_id>/
    uploads_dir = BASE_DIR / "data" / "uploads" / record["doc_id"]
    uploads_dir.mkdir(parents=True, exist_ok=True)
    safe_orig = re.sub(r"[^A-Za-z0-9._-]+", "_", Path(record["filename"]).name).strip("_") or f"document.{record['doc_type']}"
    (uploads_dir / safe_orig).write_bytes(raw_bytes)
    record["file_size"] = len(raw_bytes)
    _save_bank_store(store)
    return record


def list_bank_docs() -> list[dict[str, Any]]:
    return _load_bank_store().get("documents", [])


def delete_bank_doc(doc_id: str) -> bool:
    import shutil

    store = _load_bank_store()
    before = len(store["documents"])
    store["documents"] = [d for d in store["documents"] if d.get("doc_id") != doc_id]
    if len(store["documents"]) == before:
        return False
    _save_bank_store(store)
    shutil.rmtree(MEDIA_ROOT / doc_id, ignore_errors=True)
    shutil.rmtree(CACHE_ROOT / doc_id, ignore_errors=True)
    shutil.rmtree(BASE_DIR / "data" / "uploads" / doc_id, ignore_errors=True)
    return True


def load_cached_document(doc_id: str) -> dict[str, Any] | None:
    if not re.match(r"^doc-[a-f0-9]{8}$", doc_id or ""):
        return None
    for doc in _load_bank_store().get("documents", []):
        if doc.get("doc_id") == doc_id:
            return doc
    parsed_path = CACHE_ROOT / doc_id / "parsed.json"
    if not parsed_path.exists():
        return None
    return json.loads(parsed_path.read_text(encoding="utf-8"))


def get_cached_media_path(doc_id: str, media_name: str) -> Path | None:
    if not re.match(r"^doc-[a-f0-9]{8}$", doc_id or ""):
        return None
    safe_name = Path(media_name).name
    for root in (MEDIA_ROOT, CACHE_ROOT):
        candidate = root / doc_id / safe_name if root == MEDIA_ROOT else root / doc_id / "media" / safe_name
        if candidate.exists() and candidate.is_file():
            return candidate
    return None


def find_points_in_cached_doc(doc_id: str, query: str) -> dict[str, Any] | None:
    """Search cached sections, headings, notes, and source text for missing points matching query."""
    record = load_cached_document(doc_id)
    if record is None:
        return None

    q_clean = _clean_line(query).lower()
    if not q_clean:
        return {"doc_id": doc_id, "query": query, "matches_count": 0, "candidates": []}

    tokens = [t for t in re.findall(r"[a-z0-9_]+", q_clean) if len(t) >= 2]
    if not tokens:
        tokens = [q_clean]

    def score_text(text: str) -> int:
        low = (text or "").lower()
        if not low:
            return 0
        score = 0
        if q_clean in low:
            score += 10
        hits = sum(1 for tok in tokens if tok in low)
        if hits == len(tokens):
            score += 5
        elif hits > 0:
            score += hits
        return score

    raw_candidates: list[tuple[int, dict[str, Any]]] = []
    seen_fingerprints: set[str] = set()

    def add_candidate(
        score: int,
        title_text: str,
        bullets: list[str],
        source_ref: str,
        note_text: str = "",
        images: list[dict[str, Any]] | None = None,
    ) -> None:
        clean_title = _clean_line(title_text)
        clean_bullets = [_clean_line(b) for b in bullets if _clean_line(b)][:5]
        if not clean_title and not clean_bullets:
            return
        if not clean_bullets:
            clean_bullets = [clean_title]
        fingerprint = f"{clean_title.lower()}::{'|'.join(b.lower() for b in clean_bullets)}"
        if fingerprint in seen_fingerprints:
            return
        seen_fingerprints.add(fingerprint)
        cand_id = f"pulled-{uuid.uuid4().hex[:8]}"
        raw_candidates.append(
            (
                score,
                {
                    "id": cand_id,
                    "label": _short_label(clean_title or clean_bullets[0], 58),
                    "slide_title": clean_title or _short_label(clean_bullets[0], 72),
                    "bullets": clean_bullets,
                    "formula_or_note": _clean_line(note_text) or f"Pulled from {source_ref}",
                    "source_ref": source_ref,
                    "images": [dict(im) for im in (images or [])],
                    "pulled": True,
                    "default_selected": True,
                },
            )
        )

    for sec in record.get("raw_sections", []):
        sec_idx = sec.get("index", 1)
        heading = _clean_line(sec.get("heading", ""))
        sec_text = sec.get("text", "") or ""
        notes = _clean_line(sec.get("notes", ""))
        source_ref = f"{record.get('doc_type', 'doc').upper()} Section {sec_idx}"

        lines = [_clean_line(ln) for ln in sec_text.splitlines() if _clean_line(ln)]

        h_score = score_text(heading)
        if h_score > 0:
            bullets = lines[:5] if lines else ([notes] if notes else [heading])
            add_candidate(h_score + 2, heading, bullets, source_ref, notes or f"Matched heading in {source_ref}")

        for idx, ln in enumerate(lines):
            l_score = score_text(ln)
            if l_score > 0:
                context_bullets = _split_into_concise_bullets(ln)
                if len(context_bullets) == 1 and idx + 1 < len(lines) and len(lines[idx + 1]) <= 140:
                    context_bullets.append(lines[idx + 1])
                add_candidate(l_score, ln, context_bullets, source_ref, f"{source_ref}: {heading}" if heading else source_ref)

        n_score = score_text(notes)
        if n_score > 0:
            add_candidate(n_score, f"{heading or source_ref} — Note", _split_into_concise_bullets(notes), source_ref, notes)

    for mp in record.get("main_points", []):
        mp_title = mp.get("title", "")
        src_ref = mp.get("source_ref", "Document")
        for sp in mp.get("subpoints", []):
            combined = " ".join(
                [
                    mp_title,
                    sp.get("label", ""),
                    sp.get("slide_title", ""),
                    " ".join(sp.get("bullets", [])),
                    sp.get("formula_or_note", ""),
                ]
            )
            s_score = score_text(combined)
            if s_score > 0:
                add_candidate(
                    s_score,
                    sp.get("slide_title") or sp.get("label") or mp_title,
                    sp.get("bullets") or [sp.get("label", "")],
                    src_ref,
                    sp.get("formula_or_note") or f"Matched in {src_ref}: {mp_title}",
                    images=sp.get("images", []),
                )

    raw_candidates.sort(key=lambda pair: pair[0], reverse=True)
    top_candidates = [cand for _, cand in raw_candidates[:8]]

    return {
        "doc_id": doc_id,
        "query": query,
        "matches_count": len(top_candidates),
        "candidates": top_candidates,
    }


def _extract_page_num(text: str) -> int | None:
    m = re.search(r"\b(?:page|slide|section)\s+(\d+)\b", text or "", re.IGNORECASE)
    return int(m.group(1)) if m else None


def _strip_heading_prefix(text: str) -> str:
    return re.sub(r"^(?:\d+(?:\.\d+)*[.):]?\s+|unit\s+[ivx0-9]+[:\-\s]+)", "", _clean_line(text), flags=re.I).strip()


def _simplify_sentences_to_bullets(sentences: list[str], limit: int = 4, max_chars: int = 128, skip_title: str = "") -> list[str]:
    """Produce concise, student-friendly bullet points from merged prose sentences."""
    clean_out: list[str] = []
    seen: set[str] = set()
    skip_low = _strip_heading_prefix(skip_title).lower()
    raw_candidates: list[str] = []

    for s in sentences:
        txt = _clean_line(s)
        if not txt or len(txt) < 16:
            continue
        if re.search(r"\bpage\s*\|\s*\d+\b", txt, re.IGNORECASE):
            continue
        # Skip institutional course-header admin lines (Course Code: ..., Class: ..., Dept of ...)
        if re.search(r"\b(?:course\s+code\s*:|class\s*:\s*(?:ty|sy|fy|be|b\.?tech)|department\s+of\s+artificial)\b", txt, re.IGNORECASE):
            continue
        # Strip leading numbered heading like '4. Error Performance in Hopfield Networks ' if stuck onto prose
        txt = re.sub(r"^\d+(?:\.\d+)*[.)]\s+", "", txt).strip()
        if skip_low and txt.lower().startswith(skip_low) and len(txt) > len(skip_low) + 15:
            txt = txt[len(skip_low) :].lstrip(" :.-–—").strip()
        if skip_low and txt.lower() == skip_low:
            continue

        raw_parts = re.split(
            r"(?<!\b\d\.)(?<!\b\d\d\.)(?<!\bFig\.)(?<!\bEq\.)(?<!\bDr\.)(?<!\bProf\.)(?<!\be\.g\.)(?<!\bi\.e\.)(?<=[.!?])\s+",
            txt,
        )
        for part in raw_parts:
            p = part.strip()
            if not p or len(p) < 18:
                continue
            if skip_low and p.lower() == skip_low:
                continue
            raw_candidates.append(p)

    # Merge tiny (< 40 char) lead-in sentences with the next sentence so no sparse filler bullet appears alone
    coalesced: list[str] = []
    i = 0
    while i < len(raw_candidates):
        cur = raw_candidates[i]
        if len(cur) < 40 and i + 1 < len(raw_candidates):
            coalesced.append(f"{cur} {raw_candidates[i + 1]}")
            i += 2
        else:
            coalesced.append(cur)
            i += 1

    effective_max = max(max_chars, 210)
    for p in coalesced:
        p = re.sub(r"\s+Reading the figure\.?$", "", p, flags=re.IGNORECASE).strip()
        if not p or len(p) < 18:
            continue
        if len(p) > effective_max:
            sub_parts = [sp.strip() for sp in re.split(r";\s+|,\s+(?=(?:where|which|while|because|and therefore|so that|whereas)\b)", p) if len(sp.strip()) >= 22]
            pieces = sub_parts if sub_parts else [p]
        else:
            pieces = [p]

        for cand in pieces:
            cand = re.sub(r"\s+Reading the figure\.?$", "", cand, flags=re.IGNORECASE).strip()
            if len(cand) > effective_max:
                cand = cand[: effective_max - 3].rsplit(" ", 1)[0].rstrip(" ,;:") + "..."
            key = cand.lower()
            if key in seen or any(existing.startswith(key[:40]) or key.startswith(existing[:40]) for existing in seen):
                continue
            seen.add(key)
            clean_out.append(cand)
            if len(clean_out) >= limit:
                return clean_out
    return clean_out


def _looks_like_chopped_fragment(text: str) -> bool:
    t = _clean_line(text)
    if not t:
        return True
    if re.search(r"\b(?:from|to|of|in|on|at|by|for|with|and|or|the|a|an|is|are|was|were|that|which)$", t, re.I):
        return True
    return len(t) > 62 and not t.endswith((".", "!", "?"))


def enrich_subpoints_for_deck(
    cached_doc: dict[str, Any],
    doc_id: str,
    mp: dict[str, Any],
    chosen_sps: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    """Consolidate 1-line PDF fragments and enrich thin points with simple bullets + related page media."""
    if not chosen_sps:
        return []

    media_catalog = cached_doc.get("media", []) or []
    media_by_page: dict[int, list[dict[str, Any]]] = {}
    for im in media_catalog:
        pg = im.get("page_or_slide")
        if isinstance(pg, int):
            media_by_page.setdefault(pg, []).append(im)

    # Locate the cached Main Point sibling context (even if user only checked 1 subpoint)
    cached_mp = next((m for m in cached_doc.get("main_points", []) if m.get("id") == mp.get("id")), mp)
    mp_title = _clean_line(mp.get("title") or cached_mp.get("title") or "Concept")
    mp_page = _extract_page_num(mp.get("source_ref") or cached_mp.get("source_ref") or "")

    # Step 1: Merge consecutive single-line wrapped prose subpoints under the same Main Point
    consolidated: list[dict[str, Any]] = []
    prose_buf: list[dict[str, Any]] = []

    def flush_prose_buf() -> None:
        if not prose_buf:
            return
        if len(prose_buf) == 1:
            consolidated.append(dict(prose_buf[0]))
            prose_buf.clear()
            return
        raw_lines = []
        combined_imgs: list[dict[str, Any]] = []
        seen_img_names: set[str] = set()
        any_opted_out = False
        for item in prose_buf:
            raw_lines.extend(item.get("bullets") or [item.get("label", "")])
            for im in item.get("images", []):
                if im.get("enabled", True) is False:
                    any_opted_out = True
                elif im.get("name") and im["name"] not in seen_img_names:
                    seen_img_names.add(im["name"])
                    combined_imgs.append(dict(im))

        merged_items = _merge_pdf_lines_to_items(raw_lines)
        bullets = _simplify_sentences_to_bullets(merged_items, limit=5) or [_clean_line(" ".join(raw_lines))]
        first_sp = prose_buf[0]
        consolidated.append(
            {
                "id": first_sp.get("id"),
                "label": mp_title[:58],
                "slide_title": mp_title,
                "bullets": bullets,
                "formula_or_note": first_sp.get("formula_or_note", ""),
                "images": combined_imgs,
                "_opted_out_images": any_opted_out and not combined_imgs,
            }
        )
        prose_buf.clear()

    for sp in chosen_sps:
        b_list = [_clean_line(b) for b in (sp.get("bullets") or []) if _clean_line(b)]
        lbl = _clean_line(sp.get("slide_title") or sp.get("label") or "")
        looks_numbered_topic = bool(re.match(r"^(?:\d+(?:\.\d+)*[.)]\s+|unit\s+\d+)", lbl, re.I))
        is_thin_prose_fragment = len(b_list) <= 1 and len(" ".join(b_list)) <= 125 and not looks_numbered_topic
        if is_thin_prose_fragment:
            prose_buf.append(sp)
        else:
            flush_prose_buf()
            consolidated.append(dict(sp))
    flush_prose_buf()

    # Step 2: Enrich any thin subpoint (< 3 bullets) with simplest explanation + related diagram
    all_raw_sections = cached_doc.get("raw_sections", []) or []
    all_cached_mps = cached_doc.get("main_points", []) or []

    enriched_out: list[dict[str, Any]] = []
    for sp in consolidated:
        bullets = [_clean_line(b) for b in (sp.get("bullets") or []) if _clean_line(b)]
        heading = _clean_line(sp.get("slide_title") or sp.get("label") or mp_title)
        if _looks_like_chopped_fragment(heading) and mp_title and not _looks_like_chopped_fragment(mp_title):
            heading = mp_title
        clean_heading = _strip_heading_prefix(heading)
        note_text = _clean_line(sp.get("formula_or_note", ""))
        sp_page = _extract_page_num(note_text) or mp_page
        opted_out_imgs = bool(sp.get("_opted_out_images")) or (
            bool(sp.get("images")) and all(im.get("enabled", True) is False for im in sp.get("images", []))
        )

        # Resolve user-enabled explicit images first
        chosen_img_paths: list[Path] = []
        for im in sp.get("images", []):
            if im.get("enabled", True) and im.get("name"):
                resolved = get_cached_media_path(doc_id, str(im["name"]))
                if resolved is not None and resolved not in chosen_img_paths:
                    chosen_img_paths.append(resolved)

        matched_page: int | None = sp_page

        # If bullets are sparse (< 3 points or chopped fragment), expand offline from sibling/topic context
        if len(bullets) < 3 or sum(len(b) for b in bullets) < 150 or any(_looks_like_chopped_fragment(b) for b in bullets):
            candidate_lines: list[str] = []

            # Special handling if user checked "UNIT CONTENTS": show actual unit topics clearly
            if "unit contents" in heading.lower():
                topic_titles = [
                    _clean_line(m.get("title", ""))
                    for m in all_cached_mps[:10]
                    if m.get("title") and "unit contents" not in m.get("title", "").lower() and "page |" not in m.get("title", "").lower()
                ]
                for idx_t, t_name in enumerate(topic_titles[:4], start=1):
                    candidate_lines.append(f"Topic {idx_t}: {t_name}")
            else:
                # 2a) Sibling sub-points in the same Main Point (merged into full complete sentences)
                sib_lines = []
                for sib in cached_mp.get("subpoints", []):
                    sib_lines.extend(sib.get("bullets") or [])
                merged_sib = _merge_pdf_lines_to_items(sib_lines)
                candidate_lines.extend(merged_sib)

                # 2b) Search deeper pages/sections matching clean_heading (skipping page 1 TOC lines)
                if len(candidate_lines) < 3 and clean_heading and len(clean_heading) >= 4:
                    tokens = [t.lower() for t in re.findall(r"[a-z0-9]+", clean_heading) if len(t) >= 3]
                    for m in all_cached_mps:
                        m_head = _clean_line(m.get("title", ""))
                        if m.get("id") == cached_mp.get("id"):
                            continue
                        low_m = m_head.lower()
                        if clean_heading.lower() in low_m or (tokens and all(tok in low_m for tok in tokens)):
                            m_lines = []
                            for ssp in m.get("subpoints", []):
                                m_lines.extend(ssp.get("bullets") or [])
                            if len(m_lines) >= 2:
                                candidate_lines.extend(_merge_pdf_lines_to_items(m_lines))
                                m_pg = _extract_page_num(m.get("source_ref", ""))
                                if m_pg and not matched_page:
                                    matched_page = m_pg
                                if m.get("images") and not chosen_img_paths and not opted_out_imgs:
                                    for im in m["images"]:
                                        if im.get("name"):
                                            p = get_cached_media_path(doc_id, str(im["name"]))
                                            if p and p not in chosen_img_paths:
                                                chosen_img_paths.append(p)

                    if len(candidate_lines) < 3:
                        for sec in sorted(all_raw_sections, key=lambda s: (s.get("index", 0) == 1, s.get("index", 0))):
                            sec_text = sec.get("text", "") or ""
                            low_sec = sec_text.lower()
                            if clean_heading.lower() in low_sec or (tokens and all(tok in low_sec for tok in tokens)):
                                sec_lines = [_clean_line(ln) for ln in sec_text.splitlines() if _clean_line(ln)]
                                merged_sec = _merge_pdf_lines_to_items(sec_lines)
                                hit_idx = next(
                                    (i for i, ln in enumerate(merged_sec) if any(tok in ln.lower() for tok in tokens)),
                                    0,
                                )
                                candidate_lines.extend(merged_sec[hit_idx : hit_idx + 12])
                                if isinstance(sec.get("index"), int):
                                    matched_page = sec["index"]
                                if len(candidate_lines) >= 6:
                                    break

            # Prefer merged complete sentences over raw broken fragment stubs
            pool = candidate_lines if candidate_lines else bullets
            max_b_chars = 112 if (chosen_img_paths or matched_page in media_by_page or (cached_mp.get("images") and not opted_out_imgs)) else 138
            simplified = _simplify_sentences_to_bullets(pool, limit=4, max_chars=max_b_chars, skip_title=heading)
            if simplified:
                bullets = simplified

        # Auto-attach related diagram from MP or matched page if none selected and user did not disable it
        if not chosen_img_paths and not opted_out_imgs:
            candidate_imgs: list[dict[str, Any]] = list(cached_mp.get("images") or [])
            if not candidate_imgs and matched_page and matched_page in media_by_page:
                candidate_imgs = media_by_page[matched_page]
            elif not candidate_imgs and sp_page and sp_page in media_by_page:
                candidate_imgs = media_by_page[sp_page]
            for im in candidate_imgs[:2]:
                if im.get("name"):
                    p = get_cached_media_path(doc_id, str(im["name"]))
                    if p and p not in chosen_img_paths:
                        chosen_img_paths.append(p)

        # Clean PDF running page headers and format concise non-redundant takeaway
        clean_heading_str = re.sub(r"\s*Page\s*\|\s*\d+.*$", "", heading, flags=re.IGNORECASE).strip() or heading
        clean_note = note_text
        if not clean_note or clean_note.startswith(("PDF Page", "Source:")):
            takeaway_src = bullets[-1] if len(bullets) >= 2 else (clean_heading or clean_heading_str)
            clean_note = re.sub(r"^\s*Key Takeaway:\s*", "", takeaway_src, flags=re.IGNORECASE).strip()

        enriched_out.append(
            {
                "id": sp.get("id"),
                "label": sp.get("label", clean_heading_str[:58]),
                "slide_title": clean_heading_str if "unit contents" not in clean_heading_str.lower() else f"Core Topics — {cached_doc.get('title', 'Unit Overview')}",
                "bullets": bullets[:4] or [clean_heading_str],
                "formula_or_note": clean_note,
                "image_paths": chosen_img_paths,
            }
        )

    return enriched_out
