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
                bullets=[f"Extracted embedded figure from PDF Page {p_idx}."],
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
            if _looks_like_heading(ln) and (not groups or groups[-1]["items"]):
                groups.append({"title": ln, "items": []})
            else:
                if not groups:
                    first_title = clean_bullet if len(clean_bullet) <= 72 else f"Page {p_idx}"
                    groups.append({"title": first_title, "items": []})
                    if first_title != clean_bullet:
                        groups[-1]["items"].append(clean_bullet)
                else:
                    groups[-1]["items"].append(clean_bullet)

        for g_idx, grp in enumerate(groups, start=1):
            mp_id = f"mp-{len(main_points) + 1}"
            items = grp["items"] or [grp["title"]]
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
