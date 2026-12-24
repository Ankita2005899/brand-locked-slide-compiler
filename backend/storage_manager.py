"""Persistent Storage manager for generated PPTX decks and uploaded documents."""

from __future__ import annotations

import base64
import json
import os
import re
import shutil
import sys
import uuid
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path
from typing import Any

from pptx import Presentation

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
GENERATED_PPTS_DIR = DATA_DIR / "generated_ppts"
UPLOADED_DOCS_DIR = DATA_DIR / "uploads"
STORAGE_INDEX_PATH = DATA_DIR / "storage_index.json"

_PPT_ID_RE = re.compile(r"^ppt-[a-f0-9]{8}$")
_DOC_ID_RE = re.compile(r"^doc-[a-f0-9]{8}$")


def _load_index() -> dict[str, Any]:
    if not STORAGE_INDEX_PATH.exists():
        return {"ppts": []}
    try:
        data = json.loads(STORAGE_INDEX_PATH.read_text(encoding="utf-8"))
        if isinstance(data, dict) and isinstance(data.get("ppts"), list):
            return data
    except Exception:
        pass
    return {"ppts": []}


def _save_index(index: dict[str, Any]) -> None:
    STORAGE_INDEX_PATH.parent.mkdir(parents=True, exist_ok=True)
    tmp = STORAGE_INDEX_PATH.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(index, indent=2, ensure_ascii=False), encoding="utf-8")
    tmp.replace(STORAGE_INDEX_PATH)


def save_generated_ppt(
    pptx_bytes: bytes,
    filename: str,
    title: str,
    chapter: str = "",
    faculty_name: str = "",
    course_code: str = "",
    department: str = "",
    preset: str = "lecture",
    theme_name: str = "",
    source_doc_id: str = "",
    source_doc_name: str = "",
) -> dict[str, Any]:
    """Persist a generated .pptx file on local disk and record its metadata in storage_index.json."""
    ppt_id = f"ppt-{uuid.uuid4().hex[:8]}"
    safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", Path(filename or "Lecture_Deck.pptx").name).strip("_")
    if not safe_name.lower().endswith(".pptx"):
        safe_name = f"{safe_name or 'Lecture_Deck'}.pptx"

    ppt_dir = GENERATED_PPTS_DIR / ppt_id
    ppt_dir.mkdir(parents=True, exist_ok=True)
    target_path = ppt_dir / safe_name
    target_path.write_bytes(pptx_bytes)

    slide_count = 0
    try:
        prs = Presentation(BytesIO(pptx_bytes))
        slide_count = len(prs.slides)
    except Exception:
        slide_count = 0

    record: dict[str, Any] = {
        "ppt_id": ppt_id,
        "filename": safe_name,
        "title": (title or Path(safe_name).stem).strip(),
        "chapter": (chapter or "").strip(),
        "faculty_name": (faculty_name or "Faculty Member").strip(),
        "course_code": (course_code or "").strip(),
        "department": (department or "").strip(),
        "preset": preset,
        "theme_name": theme_name,
        "slide_count": slide_count,
        "source_doc_id": (source_doc_id or "").strip(),
        "source_doc_name": (source_doc_name or "").strip(),
        "created_at": datetime.now(timezone.utc).isoformat(),
        "file_size": len(pptx_bytes),
        "rel_path": f"data/generated_ppts/{ppt_id}/{safe_name}",
    }

    index = _load_index()
    index["ppts"].insert(0, record)
    _save_index(index)
    return record


def list_stored_ppts() -> list[dict[str, Any]]:
    """Return all persisted generated PPT entries whose files still exist on disk."""
    index = _load_index()
    valid: list[dict[str, Any]] = []
    changed = False
    for rec in index.get("ppts", []):
        ppt_id = str(rec.get("ppt_id") or "")
        if not _PPT_ID_RE.match(ppt_id):
            changed = True
            continue
        rel = str(rec.get("rel_path") or "")
        candidate = (BASE_DIR / rel).resolve() if rel else None
        if candidate is None or not str(candidate).startswith(str(GENERATED_PPTS_DIR.resolve())) or not candidate.is_file():
            changed = True
            continue
        enriched = dict(rec)
        enriched["open_url"] = f"/api/storage/ppt/{ppt_id}/open"
        enriched["download_url"] = f"/api/storage/ppt/{ppt_id}/open?download=1"
        enriched["slides_url"] = f"/api/storage/ppt/{ppt_id}/slides"
        enriched["launch_url"] = f"/api/storage/ppt/{ppt_id}/launch"
        valid.append(enriched)
    if changed:
        _save_index({"ppts": [ {k: v for k, v in r.items() if k not in ("open_url", "download_url", "slides_url", "launch_url")} for r in valid ]})
    return valid


def get_ppt_record_and_path(ppt_id: str) -> tuple[dict[str, Any], Path] | None:
    if not _PPT_ID_RE.match(ppt_id or ""):
        return None
    for rec in _load_index().get("ppts", []):
        if rec.get("ppt_id") == ppt_id:
            rel = str(rec.get("rel_path") or "")
            candidate = (BASE_DIR / rel).resolve() if rel else None
            if candidate and str(candidate).startswith(str(GENERATED_PPTS_DIR.resolve())) and candidate.is_file():
                return rec, candidate
    return None


def delete_stored_ppt(ppt_id: str) -> bool:
    if not _PPT_ID_RE.match(ppt_id or ""):
        return False
    index = _load_index()
    before = len(index.get("ppts", []))
    index["ppts"] = [r for r in index.get("ppts", []) if r.get("ppt_id") != ppt_id]
    if len(index["ppts"]) == before:
        return False
    _save_index(index)
    shutil.rmtree(GENERATED_PPTS_DIR / ppt_id, ignore_errors=True)
    return True


def resolve_uploaded_doc_file(doc_id: str, doc_record: dict[str, Any], cache_root: Path) -> Path | None:
    """Resolve the stored raw uploaded file in data/uploads/<doc_id>/ or fallback cache dir."""
    if not _DOC_ID_RE.match(doc_id or ""):
        return None

    upload_dir = (UPLOADED_DOCS_DIR / doc_id).resolve()
    if upload_dir.is_dir():
        for p in sorted(upload_dir.iterdir()):
            if p.is_file():
                return p

    ext = str(doc_record.get("doc_type") or "").strip().lstrip(".")
    if ext:
        cached_raw = (cache_root / doc_id / f"source.{ext}").resolve()
        if str(cached_raw).startswith(str(cache_root.resolve())) and cached_raw.is_file():
            return cached_raw
    return None


def launch_local_file(file_path: Path) -> bool:
    """Open a verified stored file using the OS default application (Windows Explorer / PowerPoint / PDF viewer)."""
    if not file_path.is_file():
        return False
    if sys.platform.startswith("win") and hasattr(os, "startfile"):
        os.startfile(str(file_path))
        return True
    return False


def _rgb_to_hex(rgb: Any, fallback: str = "#F8FAFC") -> str:
    try:
        return f"#{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"
    except Exception:
        return fallback


def extract_ppt_slides_preview(pptx_path: Path) -> list[dict[str, Any]]:
    """Parse every slide of a stored .pptx for complete 100%-offline visual preview in the UI."""
    prs = Presentation(str(pptx_path))
    slide_w_in = prs.slide_width / 914400.0
    slide_h_in = prs.slide_height / 914400.0
    total = len(prs.slides)
    slides_out: list[dict[str, Any]] = []

    for idx, slide in enumerate(prs.slides, start=1):
        bg_hex = "#F8FAFC"
        try:
            fill = slide.background.fill
            if fill.type is not None:
                bg_hex = _rgb_to_hex(fill.fore_color.rgb, bg_hex)
        except Exception:
            pass

        text_items: list[dict[str, Any]] = []
        picture_items: list[dict[str, Any]] = []
        accent_hex = "#1D4ED8"

        for sh in slide.shapes:
            left_in = round(sh.left / 914400.0, 3)
            top_in = round(sh.top / 914400.0, 3)
            width_in = round(sh.width / 914400.0, 3)
            height_in = round(sh.height / 914400.0, 3)

            # Capture top accent rule color as accent hint
            if sh.shape_type == 1 and height_in <= 0.12 and width_in >= 2.0 and top_in <= 0.20:
                try:
                    accent_hex = _rgb_to_hex(sh.fill.fore_color.rgb, accent_hex)
                except Exception:
                    pass

            if sh.shape_type == 13:  # PICTURE
                try:
                    blob = sh.image.blob
                    ctype = sh.image.content_type or "image/png"
                    b64 = base64.b64encode(blob).decode("ascii")
                    picture_items.append(
                        {
                            "left_pct": round((left_in / slide_w_in) * 100.0, 2),
                            "top_pct": round((top_in / slide_h_in) * 100.0, 2),
                            "width_pct": round((width_in / slide_w_in) * 100.0, 2),
                            "height_pct": round((height_in / slide_h_in) * 100.0, 2),
                            "data_url": f"data:{ctype};base64,{b64}",
                            "is_logo": (top_in <= 0.45 and left_in >= 7.0 and height_in <= 1.90),
                        }
                    )
                except Exception:
                    pass
                continue

            if sh.has_text_frame:
                raw_txt = (sh.text_frame.text or "").strip()
                if not raw_txt:
                    continue
                first_pt = 14
                is_bold = False
                col_hex = "#0F172A"
                try:
                    for p in sh.text_frame.paragraphs:
                        if p.runs:
                            r0 = p.runs[0]
                            if r0.font.size:
                                first_pt = round(r0.font.size.pt, 1)
                            is_bold = bool(r0.font.bold)
                            if r0.font.color and r0.font.color.rgb:
                                col_hex = _rgb_to_hex(r0.font.color.rgb, col_hex)
                            break
                except Exception:
                    pass
                text_items.append(
                    {
                        "left_in": left_in,
                        "top_in": top_in,
                        "width_in": width_in,
                        "font_pt": first_pt,
                        "bold": is_bold,
                        "color_hex": col_hex,
                        "text": raw_txt,
                    }
                )

        text_items.sort(key=lambda t: (t["top_in"], t["left_in"]))

        notes_text = ""
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                notes_text = (slide.notes_slide.notes_text_frame.text or "").strip()
        except Exception:
            notes_text = ""

        # Derive readable structural sections alongside exact visual layout items
        main_title = ""
        header_meta = ""
        bullets: list[str] = []
        footer_parts: list[str] = []
        for ti in text_items:
            if ti["top_in"] >= 6.95:
                footer_parts.append(ti["text"])
            elif ti["top_in"] <= 0.80 and not main_title:
                header_meta = (header_meta + " • " if header_meta else "") + ti["text"]
            elif not main_title and ti["font_pt"] >= 22:
                main_title = ti["text"]
            else:
                bullets.append(ti["text"])

        if not main_title and text_items:
            main_title = text_items[0]["text"]

        slides_out.append(
            {
                "slide_number": idx,
                "total_slides": total,
                "title": main_title,
                "header_meta": header_meta,
                "bullets": bullets,
                "footer": "  |  ".join(footer_parts),
                "speaker_notes": notes_text,
                "background_hex": bg_hex,
                "accent_hex": accent_hex,
                "text_blocks": text_items,
                "images": picture_items,
            }
        )

    return slides_out
