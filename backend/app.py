"""FastAPI offline server for the Brand-Locked Lecture & Slide Compiler."""

from __future__ import annotations

import base64
import json
import re
import tempfile
import uuid
from datetime import datetime
from email.parser import BytesParser
from email.policy import default as email_policy
from io import BytesIO
from pathlib import Path
from typing import Any, Literal

from fastapi import BackgroundTasks, FastAPI, HTTPException, Request
from fastapi.responses import FileResponse, JSONResponse, Response, StreamingResponse
from fastapi.staticfiles import StaticFiles
from PIL import Image, UnidentifiedImageError
from pydantic import BaseModel, Field

from assets.generate_logo import generate_college_logo
from backend.doc_importer import (
    CACHE_ROOT,
    delete_bank_doc,
    enrich_subpoints_for_deck,
    find_points_in_cached_doc,
    get_cached_media_path,
    import_document_to_cache,
    list_bank_docs,
    load_cached_document,
    save_doc_to_bank_store,
)
from backend.interactive_deck import compile_interactive_html
from backend.point_map import render_point_map_png
from backend.pptx_compiler import compile_lecture_pptx, compile_topic_pptx, resolve_preset_diagnostics
from backend.storage_manager import (
    delete_stored_ppt,
    extract_ppt_slides_preview,
    get_ppt_record_and_path,
    launch_local_file,
    list_stored_ppts,
    resolve_uploaded_doc_file,
    save_generated_ppt,
)

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_PATH = BASE_DIR / "data" / "syllabus_bank.json"
ASSETS_DIR = BASE_DIR / "assets"
LOGO_PATH = ASSETS_DIR / "college_logo.png"
POINT_MAP_PATH = ASSETS_DIR / "point_map_preview.png"
FRONTEND_DIR = BASE_DIR / "frontend"

MAX_LOGO_BYTES = 2 * 1024 * 1024  # 2 MB
ALLOWED_LOGO_MIMES = {"image/png", "image/jpeg", "image/jpg"}
ALLOWED_PIL_FORMATS = {"PNG", "JPEG"}

app = FastAPI(
    title="Brand-Locked Lecture & Slide Compiler",
    description="100% offline FastAPI + python-pptx lecture slide compiler",
    version="1.2.0",
)


# ---------------------------------------------------------------------------
# Data persistence & lookup helpers
# ---------------------------------------------------------------------------

DEFAULT_EMPTY_BANK: dict[str, Any] = {
    "institution": {
        "name": "SlideVault Institution",
        "department": "Academic Department",
        "tagline": "Brand-Locked Academic Slide System",
        "primary_color": "#1D4ED8",
        "accent_color": "#059669",
        "surface_color": "#F8FAFC",
        "text_color": "#0F294A",
        "footer_text": "Official Lecture Material",
    },
    "courses": [],
}


def _load_bank() -> dict[str, Any]:
    if not DATA_PATH.exists():
        empty_bank = json.loads(json.dumps(DEFAULT_EMPTY_BANK))
        _save_bank(empty_bank)
        return empty_bank
    with DATA_PATH.open("r", encoding="utf-8") as f:
        return json.load(f)


def _save_bank(bank: dict[str, Any]) -> None:
    DATA_PATH.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = DATA_PATH.with_suffix(".json.tmp")
    with tmp_path.open("w", encoding="utf-8") as f:
        json.dump(bank, f, indent=2, ensure_ascii=False)
    tmp_path.replace(DATA_PATH)


def _slug_id(prefix: str) -> str:
    return f"{prefix}-{uuid.uuid4().hex[:8]}"


def _find_course(bank: dict[str, Any], course_id: str) -> dict[str, Any]:
    for course in bank.get("courses", []):
        if course.get("id") == course_id:
            return course
    raise HTTPException(status_code=404, detail=f"Course '{course_id}' not found.")


def _find_unit(course: dict[str, Any], unit_id: str) -> dict[str, Any]:
    for unit in course.get("units", []):
        if unit.get("id") == unit_id:
            return unit
    raise HTTPException(status_code=404, detail=f"Unit '{unit_id}' not found.")


def _find_topic(unit: dict[str, Any], topic_id: str) -> dict[str, Any]:
    for topic in unit.get("topics", []):
        if topic.get("id") == topic_id:
            return topic
    raise HTTPException(status_code=404, detail=f"Topic '{topic_id}' not found.")


def _locate_topic_anywhere(bank: dict[str, Any], topic_id: str) -> tuple[dict[str, Any], dict[str, Any], dict[str, Any]]:
    for course in bank.get("courses", []):
        for unit in course.get("units", []):
            for topic in unit.get("topics", []):
                if topic.get("id") == topic_id:
                    return course, unit, topic
    raise HTTPException(status_code=404, detail=f"Topic '{topic_id}' not found.")


def _cleanup_file(path: Path) -> None:
    try:
        path.unlink(missing_ok=True)
    except OSError:
        pass


# ---------------------------------------------------------------------------
# Pydantic schemas
# ---------------------------------------------------------------------------

class SubpointIn(BaseModel):
    id: str | None = None
    label: str = Field(..., min_length=1, max_length=160)
    slide_title: str = Field(..., min_length=1, max_length=220)
    bullets: list[str] = Field(..., min_length=1, max_length=10)
    formula_or_note: str = Field("", max_length=400)
    default_selected: bool = False


class TopicIn(BaseModel):
    title: str = Field(..., min_length=1, max_length=200)
    learning_objective: str = Field("", max_length=400)
    subpoints: list[SubpointIn] = Field(default_factory=list)


class AdminTopicCreateIn(BaseModel):
    """Add a new topic (optionally creating course/unit inline) or append sub-point(s) to topic_id."""
    course_id: str | None = None
    unit_id: str | None = None
    topic_id: str | None = None
    # Optional inline new course fields (used when course_id is omitted or '__new__')
    course_code: str | None = Field(None, max_length=30)
    course_title: str | None = Field(None, max_length=200)
    semester: str = Field("", max_length=80)
    department: str = Field("", max_length=180)
    footer_text: str = Field("", max_length=220)
    # Optional inline new unit fields (used when unit_id is omitted or '__new__')
    unit_number: int = Field(1, ge=1, le=50)
    unit_title: str | None = Field(None, max_length=200)
    # Topic fields
    title: str | None = Field(None, max_length=200)
    learning_objective: str = Field("", max_length=400)
    subpoints: list[SubpointIn] = Field(default_factory=list)
    subpoint: SubpointIn | None = None


class UnitIn(BaseModel):
    unit_number: int = Field(1, ge=1, le=50)
    title: str = Field(..., min_length=1, max_length=200)


class CourseIn(BaseModel):
    course_code: str = Field(..., min_length=1, max_length=30)
    title: str = Field(..., min_length=1, max_length=200)
    semester: str = Field("", max_length=80)
    department: str = Field("", max_length=180)
    footer_text: str = Field("", max_length=220)


class InstitutionIn(BaseModel):
    name: str = Field(..., min_length=1, max_length=180)
    department: str = Field("", max_length=180)
    tagline: str = Field("", max_length=180)
    primary_color: str = Field("#2563EB", pattern=r"^#[0-9A-Fa-f]{6}$")
    accent_color: str = Field("#10B981", pattern=r"^#[0-9A-Fa-f]{6}$")
    surface_color: str = Field("#FFFFFF", pattern=r"^#[0-9A-Fa-f]{6}$")
    text_color: str = Field("#0F172A", pattern=r"^#[0-9A-Fa-f]{6}$")
    footer_text: str = Field("", max_length=220)


class ImportedSubpointIn(BaseModel):
    id: str
    label: str = Field(..., min_length=1, max_length=180)
    slide_title: str = Field("", max_length=240)
    bullets: list[str] = Field(default_factory=list)
    formula_or_note: str = Field("", max_length=500)
    images: list[dict[str, Any]] = Field(default_factory=list)


class ImportedMainPointIn(BaseModel):
    id: str
    title: str = Field(..., min_length=1, max_length=220)
    subpoints: list[ImportedSubpointIn] = Field(default_factory=list)


class FindPointRequest(BaseModel):
    doc_id: str = Field(..., min_length=1)
    query: str = Field(..., min_length=1, max_length=200)


class GenerateDeckRequest(BaseModel):
    topic_id: str | None = None
    doc_id: str | None = None
    faculty_name: str = Field("Faculty Member", min_length=1, max_length=120)
    selected_point_ids: list[str] = Field(default_factory=list)
    imported_main_points: list[ImportedMainPointIn] = Field(default_factory=list)
    course_code: str = Field("", max_length=30)
    department: str = Field("", max_length=180)
    custom_title: str = Field("", max_length=200)
    custom_bullets: list[str] = Field(default_factory=list)
    deck_preset: Literal[
        "full_lecture",
        "revision",
        "lab_briefing",
        "practical",
        "standard",
        "compact",
        "detailed",
        "full",
        "quick",
        "lecture",
    ] = "full_lecture"
    lecture_date: str = Field("", max_length=60)
    custom_notes: str = Field("", max_length=800)
    include_slide_jumps: bool = False
    save_to_storage: bool = True


class CompileRequest(BaseModel):
    course_id: str
    selected_subpoint_ids: list[str] = Field(..., min_length=1)
    lecture_title: str = Field(..., min_length=1, max_length=200)
    instructor_name: str = Field("Faculty Member", max_length=120)
    lecture_date: str = Field("", max_length=60)
    include_agenda: bool = True
    include_unit_dividers: bool = True
    include_summary: bool = True
    include_details: bool = True
    max_bullets_per_slide: int = Field(5, ge=3, le=6)
    custom_bullets: list[str] = Field(default_factory=list)
    custom_notes: str = Field("", max_length=800)


def _serialize_subpoints(topic_id: str, items: list[SubpointIn]) -> list[dict[str, Any]]:
    serialized: list[dict[str, Any]] = []
    for sp in items:
        bullets = [b.strip() for b in sp.bullets if b.strip()]
        if not sp.label.strip() or not bullets:
            continue
        serialized.append(
            {
                "id": sp.id or _slug_id(f"{topic_id}-s"),
                "label": sp.label.strip(),
                "slide_title": sp.slide_title.strip() or sp.label.strip(),
                "bullets": bullets,
                "formula_or_note": sp.formula_or_note.strip(),
                "default_selected": sp.default_selected,
            }
        )
    return serialized


def _extract_logo_payload(content_type: str, body: bytes) -> tuple[bytes, str | None]:
    """Extract raw image bytes & declared MIME from multipart/form-data, JSON data URL, or raw image body."""
    ct_lower = (content_type or "").lower()

    if "multipart/form-data" in ct_lower:
        raw_msg = f"Content-Type: {content_type}\r\nMIME-Version: 1.0\r\n\r\n".encode("latin-1") + body
        parsed = BytesParser(policy=email_policy).parsebytes(raw_msg)
        if not parsed.is_multipart():
            raise HTTPException(status_code=400, detail="Malformed multipart/form-data payload.")
        for part in parsed.iter_parts():
            if part.get_filename() or (part.get_content_type() or "").startswith("image/"):
                payload_bytes = part.get_payload(decode=True) or b""
                return payload_bytes, (part.get_content_type() or "").lower()
        raise HTTPException(status_code=400, detail="No image file part found in multipart upload.")

    if "application/json" in ct_lower:
        try:
            obj = json.loads(body.decode("utf-8"))
        except Exception as exc:
            raise HTTPException(status_code=400, detail="Invalid JSON payload.") from exc
        data_url = str(obj.get("data_url", "")).strip()
        if not data_url:
            raise HTTPException(status_code=400, detail="Missing 'data_url' field.")
        declared_mime: str | None = None
        if "," in data_url:
            header, b64_part = data_url.split(",", 1)
            match = re.match(r"^data:([^;]+);base64$", header.strip(), re.IGNORECASE)
            if match:
                declared_mime = match.group(1).lower()
        else:
            b64_part = data_url
        try:
            return base64.b64decode(b64_part, validate=True), declared_mime
        except Exception as exc:
            raise HTTPException(status_code=400, detail="Invalid base64 image data.") from exc

    # Direct binary upload (e.g. Content-Type: image/png or image/jpeg)
    base_ct = ct_lower.split(";", 1)[0].strip()
    return body, base_ct or None


def _save_validated_logo(raw_bytes: bytes, declared_mime: str | None) -> tuple[int, int]:
    if not raw_bytes:
        raise HTTPException(status_code=400, detail="Empty logo upload.")
    if len(raw_bytes) > MAX_LOGO_BYTES:
        raise HTTPException(status_code=413, detail="Logo file exceeds the 2 MB maximum limit.")
    if declared_mime and declared_mime not in ALLOWED_LOGO_MIMES:
        raise HTTPException(status_code=415, detail="Only PNG and JPG/JPEG logos are allowed.")

    try:
        with Image.open(BytesIO(raw_bytes)) as img:
            if (img.format or "").upper() not in ALLOWED_PIL_FORMATS:
                raise HTTPException(status_code=415, detail="Only PNG and JPG/JPEG image formats are supported.")
            rgba = img.convert("RGBA")
            rgba.thumbnail((800, 800), Image.Resampling.LANCZOS)
            LOGO_PATH.parent.mkdir(parents=True, exist_ok=True)
            rgba.save(LOGO_PATH, format="PNG")
            return rgba.size
    except HTTPException:
        raise
    except UnidentifiedImageError as exc:
        raise HTTPException(status_code=415, detail="Uploaded file is not a valid PNG or JPG image.") from exc


# ---------------------------------------------------------------------------
# Requested Offline API Endpoints
# ---------------------------------------------------------------------------

@app.get("/api/health")
def health_check() -> dict[str, Any]:
    bank = _load_bank()
    return {
        "status": "ok",
        "offline": True,
        "courses_count": len(bank.get("courses", [])),
        "saved_docs_count": len(list_bank_docs()),
        "logo_exists": LOGO_PATH.exists(),
    }


@app.get("/api/catalog")
def get_catalog() -> dict[str, Any]:
    """Return institutional brand info, courses, and permanently saved bank documents."""
    bank = _load_bank()
    return {
        **bank,
        "saved_docs": list_bank_docs(),
    }


@app.get("/api/bank")
def get_bank_documents() -> dict[str, Any]:
    """Return all permanently stored documents from data/bank_store.json."""
    return {"documents": list_bank_docs()}


@app.delete("/api/bank/{doc_id}")
def remove_bank_document(doc_id: str) -> JSONResponse:
    """Delete a persisted document from data/bank_store.json and remove its media/<doc_id>/ folder."""
    if not delete_bank_doc(doc_id):
        raise HTTPException(status_code=404, detail=f"Bank document '{doc_id}' not found.")
    return JSONResponse({"status": "deleted", "doc_id": doc_id})


@app.get("/api/syllabus")
def get_syllabus() -> dict[str, Any]:
    """Alias for /api/catalog."""
    return _load_bank()


@app.get("/api/topics/{topic_id}")
def get_topic_subpoints(topic_id: str) -> dict[str, Any]:
    """Return all selectable checkbox sub-points and parent metadata for a given topic_id."""
    bank = _load_bank()
    course, unit, topic = _locate_topic_anywhere(bank, topic_id)
    return {
        "course_id": course.get("id"),
        "course_code": course.get("course_code") or course.get("code"),
        "course_title": course.get("title"),
        "semester": course.get("semester", ""),
        "department": course.get("department") or bank.get("institution", {}).get("department", ""),
        "footer_text": course.get("footer_text") or bank.get("institution", {}).get("footer_text", ""),
        "unit_id": unit.get("id"),
        "unit_number": unit.get("unit_number"),
        "unit_title": unit.get("title"),
        "topic_id": topic.get("id"),
        "title": topic.get("title"),
        "learning_objective": topic.get("learning_objective", ""),
        "subpoints": topic.get("subpoints", []),
    }


class PointMapSubpointIn(BaseModel):
    label: str = Field(..., max_length=180)
    slide_title: str = Field("", max_length=220)
    bullets_count: int = 0
    selected: bool = True


class PointMapRequest(BaseModel):
    title: str = Field("No Point Selected", max_length=220)
    subpoints: list[PointMapSubpointIn] = Field(default_factory=list)


@app.post("/api/point-map-image")
def generate_point_map_image(payload: PointMapRequest) -> Response:
    """Generate and store a live PNG diagram showing a point and all its directly linked sub-points."""
    png_bytes = render_point_map_png(
        main_title=payload.title,
        subpoints=[sp.model_dump() for sp in payload.subpoints],
        save_path=POINT_MAP_PATH,
    )
    return Response(
        content=png_bytes,
        media_type="image/png",
        headers={"Cache-Control": "no-store, max-age=0"},
    )


@app.get("/assets/point_map_preview.png")
def serve_point_map_preview() -> FileResponse:
    if not POINT_MAP_PATH.exists():
        render_point_map_png("No Point Selected", [], save_path=POINT_MAP_PATH)
    return FileResponse(
        POINT_MAP_PATH,
        media_type="image/png",
        headers={"Cache-Control": "no-store, max-age=0"},
    )


def _extract_uploaded_doc_with_fields(content_type: str, body: bytes) -> tuple[str, bytes, dict[str, str]]:
    """Extract (filename, raw_bytes, meta_fields) from multipart/form-data or JSON base64 without python-multipart."""
    ct_lower = (content_type or "").lower()
    fields: dict[str, str] = {}

    if "multipart/form-data" in ct_lower:
        raw_msg = f"Content-Type: {content_type}\r\nMIME-Version: 1.0\r\n\r\n".encode("latin-1") + body
        parsed = BytesParser(policy=email_policy).parsebytes(raw_msg)
        if not parsed.is_multipart():
            raise HTTPException(status_code=400, detail="Malformed multipart/form-data payload.")
        file_name = ""
        file_bytes = b""
        for part in parsed.iter_parts():
            fname = part.get_filename()
            disp_name = part.get_param("name", header="content-disposition") or ""
            if fname:
                file_name = fname
                file_bytes = part.get_payload(decode=True) or b""
            elif disp_name:
                val = part.get_payload(decode=True)
                fields[disp_name] = (val.decode("utf-8", errors="replace") if isinstance(val, bytes) else str(val or "")).strip()
        if not file_name:
            raise HTTPException(status_code=400, detail="No document file found in multipart upload.")
        return file_name, file_bytes, fields

    if "application/json" in ct_lower:
        try:
            obj = json.loads(body.decode("utf-8"))
        except Exception as exc:
            raise HTTPException(status_code=400, detail="Invalid JSON payload.") from exc
        fname = str(obj.get("filename", "")).strip()
        data_b64 = str(obj.get("content_base64") or obj.get("data_url") or "").strip()
        if "," in data_b64:
            _, data_b64 = data_b64.split(",", 1)
        if not fname or not data_b64:
            raise HTTPException(status_code=400, detail="Provide 'filename' and 'content_base64'.")
        for key in ("course_code", "department", "title"):
            if obj.get(key):
                fields[key] = str(obj[key]).strip()
        try:
            return fname, base64.b64decode(data_b64, validate=True), fields
        except Exception as exc:
            raise HTTPException(status_code=400, detail="Invalid base64 document payload.") from exc

    raise HTTPException(status_code=415, detail="Use multipart/form-data or JSON base64 to upload a document.")


def _extract_uploaded_doc(content_type: str, body: bytes) -> tuple[str, bytes]:
    fname, raw_bytes, _ = _extract_uploaded_doc_with_fields(content_type, body)
    return fname, raw_bytes


@app.post("/api/admin/import-to-bank", status_code=201)
async def admin_import_to_bank(request: Request) -> dict[str, Any]:
    """Single-step permanent upload: parse .pptx/.pdf/.docx/.md, extract media/<doc_id>/, and save to data/bank_store.json."""
    content_type = request.headers.get("content-type", "")
    body = await request.body()
    filename, raw_bytes, fields = _extract_uploaded_doc_with_fields(content_type, body)
    try:
        record = save_doc_to_bank_store(
            filename=filename,
            raw_bytes=raw_bytes,
            course_code=fields.get("course_code", ""),
            department=fields.get("department", ""),
            custom_title=fields.get("title", ""),
        )
        return {"status": "saved_to_bank", "document": record}
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=422, detail=f"Failed to parse and save document: {exc}") from exc


@app.post("/api/import-doc")
async def import_document(request: Request) -> dict[str, Any]:
    """Parse .pptx, .pdf, .docx, or .md offline and cache sections + media under doc_id."""
    content_type = request.headers.get("content-type", "")
    body = await request.body()
    filename, raw_bytes = _extract_uploaded_doc(content_type, body)
    try:
        return import_document_to_cache(filename, raw_bytes)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=422, detail=f"Failed to parse document: {exc}") from exc


@app.post("/api/import-doc/find-point")
def find_point_in_doc(payload: FindPointRequest) -> dict[str, Any]:
    """Search cached slides, headings, notes, and paragraphs inside an imported doc_id."""
    result = find_points_in_cached_doc(payload.doc_id, payload.query)
    if result is None:
        raise HTTPException(
            status_code=404,
            detail=f"Imported document '{payload.doc_id}' not found in local cache.",
        )
    return result


@app.get("/api/import-doc/{doc_id}")
def inspect_imported_document(doc_id: str) -> dict[str, Any]:
    """Inspect cached parsed sections, main_points, and media metadata for a previously imported doc_id."""
    record = load_cached_document(doc_id)
    if record is None:
        raise HTTPException(status_code=404, detail=f"Imported document '{doc_id}' not found in local cache.")
    return record


@app.get("/api/import-doc/{doc_id}/media/{media_name}")
def get_imported_media(doc_id: str, media_name: str) -> FileResponse:
    """Serve cached media extracted from an imported document."""
    media_path = get_cached_media_path(doc_id, media_name)
    if media_path is None:
        raise HTTPException(status_code=404, detail="Cached media asset not found.")
    return FileResponse(media_path)


def _prepare_deck_inputs(
    payload: GenerateDeckRequest,
) -> tuple[dict[str, Any], dict[str, Any], list[dict[str, Any]], str, str, str, dict[str, str]]:
    """Shared tree, media, date, and preset resolution for both PPTX and Interactive HTML exports."""
    bank = _load_bank()
    institution = bank.get("institution", {})

    if not LOGO_PATH.exists():
        generate_college_logo(LOGO_PATH)

    # Mode A: Imported Document (with optional inline edits from Column 2)
    if payload.doc_id:
        cached = load_cached_document(payload.doc_id)
        if cached is None:
            raise HTTPException(status_code=404, detail=f"Imported document '{payload.doc_id}' not found in local cache.")

        selected_set = set(payload.selected_point_ids)
        source_mps = (
            [mp.model_dump() for mp in payload.imported_main_points]
            if payload.imported_main_points
            else cached.get("main_points", [])
        )

        filtered_topics: list[dict[str, Any]] = []
        for mp in source_mps:
            chosen_sps = [
                sp
                for sp in mp.get("subpoints", [])
                if (not selected_set or sp.get("id") in selected_set)
            ]
            if chosen_sps:
                mapped_sps = enrich_subpoints_for_deck(cached, payload.doc_id, mp, chosen_sps)
                filtered_topics.append(
                    {
                        "id": mp.get("id"),
                        "title": mp.get("title", "Section"),
                        "learning_objective": mp.get("notes", ""),
                        "subpoints": mapped_sps,
                    }
                )

        if not filtered_topics:
            raise HTTPException(status_code=400, detail="Select at least one imported sub-point.")

        course_code = payload.course_code.strip() or cached.get("course_code", "").strip() or "LECTURE"
        department = payload.department.strip() or institution.get("department", "Academic Department")
        if payload.custom_title.strip():
            lecture_title = payload.custom_title.strip()
        else:
            unique_focus = []
            for ft in filtered_topics:
                for sp in ft.get("subpoints", []):
                    t_cand = re.sub(
                        r"\s*Page\s*\|\s*\d+.*$",
                        "",
                        (sp.get("slide_title") or ft.get("title") or "").strip(),
                        flags=re.IGNORECASE,
                    ).strip()
                    if t_cand and t_cand not in unique_focus:
                        unique_focus.append(t_cand)
            if len(unique_focus) == 1:
                lecture_title = unique_focus[0]
            elif len(unique_focus) == 2:
                lecture_title = f"{unique_focus[0]} & {unique_focus[1]}"
            else:
                lecture_title = cached.get("title", "Imported Lecture")
        chapter_title = cached.get("title", "Imported Lecture")
        opted_out_names = {
            str(im.get("name"))
            for mp in source_mps
            for sp in mp.get("subpoints", [])
            for im in (sp.get("images") or [])
            if im.get("enabled", True) is False and im.get("name")
        }
        chapter_img_paths: list[str] = []
        for im in (cached.get("media") or []):
            im_name = str(im.get("name") or "")
            if not im_name or im_name in opted_out_names or im.get("enabled", True) is False:
                continue
            resolved = get_cached_media_path(payload.doc_id, im_name)
            if resolved is not None and str(resolved) not in chapter_img_paths:
                chapter_img_paths.append(str(resolved))
            if len(chapter_img_paths) >= 2:
                break
        course = {
            "course_code": course_code,
            "title": chapter_title,
            "department": department,
            "semester": f"Imported {cached.get('doc_type', '').upper()}",
        }
        selected_units = [
            {
                "unit_number": 1,
                "title": chapter_title,
                "topics": filtered_topics,
                "chapter_image_paths": chapter_img_paths,
            }
        ]

    # Mode B: Pre-loaded Syllabus Bank (topic_id)
    elif payload.topic_id:
        course, unit, topic = _locate_topic_anywhere(bank, payload.topic_id)
        selected_set = set(payload.selected_point_ids)
        if payload.imported_main_points:
            filtered_topics = []
            for mp in payload.imported_main_points:
                chosen_sps = [
                    sp.model_dump()
                    for sp in mp.subpoints
                    if sp.id in selected_set
                ]
                if chosen_sps:
                    filtered_topics.append(
                        {
                            "id": mp.id,
                            "title": mp.title,
                            "learning_objective": topic.get("learning_objective", ""),
                            "subpoints": [
                                {
                                    "id": sp["id"],
                                    "label": sp["label"],
                                    "slide_title": sp["slide_title"] or sp["label"],
                                    "bullets": sp["bullets"] or [sp["label"]],
                                    "formula_or_note": sp["formula_or_note"],
                                }
                                for sp in chosen_sps
                            ],
                        }
                    )
            if not filtered_topics:
                raise HTTPException(status_code=400, detail="Select at least one sub-point.")
            lecture_title = payload.custom_title.strip() or topic.get("title", "Lecture Deck")
            selected_units = [{**unit, "topics": filtered_topics}]
        else:
            chosen_subpoints = [sp for sp in topic.get("subpoints", []) if sp.get("id") in selected_set]
            if not chosen_subpoints:
                raise HTTPException(
                    status_code=400,
                    detail="None of the selected_point_ids match sub-points in this topic.",
                )
            lecture_title = payload.custom_title.strip() or topic.get("title", "Lecture Deck")
            selected_units = [{**unit, "topics": [{**topic, "subpoints": chosen_subpoints}]}]
        course_code = course.get("course_code") or course.get("code") or "Lecture"
    else:
        raise HTTPException(status_code=400, detail="Provide either 'topic_id' or 'doc_id'.")

    raw_date = (payload.lecture_date or "").strip()
    if not raw_date:
        formatted_date = datetime.now().strftime("%d %B %Y")
    else:
        try:
            formatted_date = datetime.strptime(raw_date[:10], "%Y-%m-%d").strftime("%d %B %Y")
        except ValueError:
            formatted_date = raw_date

    preset_diag = resolve_preset_diagnostics(payload.deck_preset)
    return institution, course, selected_units, lecture_title, formatted_date, course_code, preset_diag


def _diagnostic_headers(preset_diag: dict[str, str]) -> dict[str, str]:
    return {
        "X-SlideVault-Preset": preset_diag["normalized_preset"],
        "X-SlideVault-Theme-Name": preset_diag["theme_name"],
        "X-SlideVault-Cover-Background": preset_diag["cover_background_hex"],
        "X-SlideVault-Content-Background": preset_diag["content_background_hex"],
        "X-SlideVault-Accent": preset_diag["accent_hex"],
        "Access-Control-Expose-Headers": (
            "X-SlideVault-Preset, X-SlideVault-Theme-Name, X-SlideVault-Cover-Background, "
            "X-SlideVault-Content-Background, X-SlideVault-Accent, Content-Disposition"
        ),
    }


@app.post("/api/generate-deck")
def generate_deck(payload: GenerateDeckRequest, background_tasks: BackgroundTasks) -> FileResponse:
    """Generate a 16:9 .pptx deck from either syllabus topic_id or imported doc_id and stream FileResponse."""
    institution, course, selected_units, lecture_title, formatted_date, course_code, preset_diag = _prepare_deck_inputs(payload)
    print(
        f"[SlideVault] /api/generate-deck preset={preset_diag['normalized_preset']} "
        f"theme={preset_diag['theme_name']} cover_bg={preset_diag['cover_background_hex']} "
        f"content_bg={preset_diag['content_background_hex']} accent={preset_diag['accent_hex']} "
        f"jumps={payload.include_slide_jumps}",
        flush=True,
    )

    pptx_stream = compile_lecture_pptx(
        institution=institution,
        course=course,
        selected_units=selected_units,
        lecture_title=lecture_title,
        instructor_name=payload.faculty_name,
        lecture_date=formatted_date,
        logo_path=LOGO_PATH,
        deck_preset=preset_diag["normalized_preset"],
        custom_notes=payload.custom_notes,
        custom_bullets=payload.custom_bullets,
        include_slide_jumps=payload.include_slide_jumps,
    )

    safe_slug = re.sub(r"[^A-Za-z0-9_-]+", "_", f"{course_code}_{lecture_title}").strip("_")
    download_name = f"{safe_slug[:60] or 'Lecture_Deck'}.pptx"
    pptx_bytes = pptx_stream.getvalue()

    resp_headers = _diagnostic_headers(preset_diag)
    if payload.save_to_storage:
        src_doc_name = ""
        if payload.doc_id:
            src_doc = load_cached_document(payload.doc_id)
            if src_doc:
                src_doc_name = src_doc.get("filename") or src_doc.get("title") or ""
        saved_ppt = save_generated_ppt(
            pptx_bytes=pptx_bytes,
            filename=download_name,
            title=lecture_title,
            chapter=course.get("title", ""),
            faculty_name=payload.faculty_name,
            course_code=course_code,
            department=course.get("department") or institution.get("department", ""),
            preset=preset_diag["normalized_preset"],
            theme_name=preset_diag["theme_name"],
            source_doc_id=payload.doc_id or "",
            source_doc_name=src_doc_name,
        )
        resp_headers["X-SlideVault-PPT-Id"] = saved_ppt["ppt_id"]

    with tempfile.NamedTemporaryFile(delete=False, suffix=".pptx") as tmp:
        tmp.write(pptx_bytes)
        tmp_path = Path(tmp.name)

    background_tasks.add_task(_cleanup_file, tmp_path)
    return FileResponse(
        path=tmp_path,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        filename=download_name,
        headers=resp_headers,
    )


@app.post("/api/export-interactive-deck")
def export_interactive_deck(payload: GenerateDeckRequest) -> Response:
    """Compile a self-contained single-file HTML interactive presentation with embedded media."""
    institution, course, selected_units, lecture_title, formatted_date, course_code, preset_diag = _prepare_deck_inputs(payload)
    print(
        f"[SlideVault] /api/export-interactive-deck preset={preset_diag['normalized_preset']} "
        f"theme={preset_diag['theme_name']} content_bg={preset_diag['content_background_hex']}",
        flush=True,
    )

    html_doc = compile_interactive_html(
        institution=institution,
        course=course,
        selected_units=selected_units,
        lecture_title=lecture_title,
        instructor_name=payload.faculty_name,
        lecture_date=formatted_date,
        logo_path=LOGO_PATH,
        deck_preset=preset_diag["normalized_preset"],
        custom_notes=payload.custom_notes,
        custom_bullets=payload.custom_bullets,
    )

    safe_slug = re.sub(r"[^A-Za-z0-9_-]+", "_", f"{course_code}_{lecture_title}").strip("_")
    download_name = f"{safe_slug[:54] or 'Interactive_Deck'}_Interactive.html"
    headers = {
        **_diagnostic_headers(preset_diag),
        "Content-Disposition": f'attachment; filename="{download_name}"',
    }
    return Response(content=html_doc, media_type="text/html; charset=utf-8", headers=headers)


@app.post("/api/admin/topic", status_code=201)
def admin_add_topic_or_subpoint(payload: AdminTopicCreateIn) -> dict[str, Any]:
    """Safely add a new Course/Unit/Topic or append sub-point(s) into data/syllabus_bank.json."""
    bank = _load_bank()
    inst = bank.get("institution", {})
    incoming_subpoints = list(payload.subpoints)
    if payload.subpoint is not None:
        incoming_subpoints.append(payload.subpoint)

    # Case 1: Append sub-point(s) to an existing topic_id
    if payload.topic_id:
        _, _, topic = _locate_topic_anywhere(bank, payload.topic_id)
        added = _serialize_subpoints(payload.topic_id, incoming_subpoints)
        if not added:
            raise HTTPException(
                status_code=400,
                detail="Provide at least one valid sub-point with label and bullets.",
            )
        topic.setdefault("subpoints", []).extend(added)
        _save_bank(bank)
        return {"status": "subpoints_added", "topic_id": payload.topic_id, "added": added, "topic": topic}

    if not (payload.title or "").strip():
        raise HTTPException(status_code=400, detail="Topic 'title' is required.")

    # Resolve or create Course
    created_course = False
    if payload.course_id and payload.course_id != "__new__":
        course = _find_course(bank, payload.course_id)
    else:
        if not (payload.course_code or "").strip() or not (payload.course_title or "").strip():
            raise HTTPException(
                status_code=400,
                detail="Provide an existing 'course_id' or new 'course_code' and 'course_title'.",
            )
        code_clean = payload.course_code.strip().upper()
        cid = re.sub(r"[^a-z0-9]+", "", code_clean.lower()) or _slug_id("course")
        if any(c.get("id") == cid for c in bank.get("courses", [])):
            cid = f"{cid}-{uuid.uuid4().hex[:4]}"
        course = {
            "id": cid,
            "course_code": code_clean,
            "title": payload.course_title.strip(),
            "semester": payload.semester.strip(),
            "department": payload.department.strip() or inst.get("department", ""),
            "footer_text": payload.footer_text.strip()
            or f"{code_clean} | {payload.course_title.strip()} — {inst.get('name', '')}",
            "units": [],
        }
        bank.setdefault("courses", []).append(course)
        created_course = True

    # Resolve or create Unit
    created_unit = False
    if payload.unit_id and payload.unit_id != "__new__":
        unit = _find_unit(course, payload.unit_id)
    else:
        if not (payload.unit_title or "").strip():
            raise HTTPException(
                status_code=400,
                detail="Provide an existing 'unit_id' or a new 'unit_title'.",
            )
        uid = _slug_id(f"{course['id']}-u{payload.unit_number}")
        unit = {
            "id": uid,
            "unit_number": payload.unit_number,
            "title": payload.unit_title.strip(),
            "topics": [],
        }
        course.setdefault("units", []).append(unit)
        course["units"].sort(key=lambda u: u.get("unit_number", 0))
        created_unit = True

    topic_id = _slug_id(f"{unit['id']}-t")
    new_topic = {
        "id": topic_id,
        "title": payload.title.strip(),
        "learning_objective": payload.learning_objective.strip(),
        "subpoints": _serialize_subpoints(topic_id, incoming_subpoints),
    }
    unit.setdefault("topics", []).append(new_topic)
    _save_bank(bank)
    return {
        "status": "topic_created",
        "course_id": course["id"],
        "unit_id": unit["id"],
        "created_course": created_course,
        "created_unit": created_unit,
        "topic": new_topic,
    }


@app.post("/api/admin/logo")
async def admin_upload_logo(request: Request) -> dict[str, Any]:
    """Upload college_logo.png (validates PNG/JPG MIME and <= 2 MB) and save to assets/college_logo.png."""
    content_type = request.headers.get("content-type", "")
    body = await request.body()
    raw_bytes, declared_mime = _extract_logo_payload(content_type, body)
    width, height = _save_validated_logo(raw_bytes, declared_mime)
    return {
        "status": "updated",
        "width": width,
        "height": height,
        "max_bytes": MAX_LOGO_BYTES,
        "path": "/assets/college_logo.png",
    }


# ---------------------------------------------------------------------------
# Full Admin CRUD & Multi-Topic Compiler Compatibility Routes
# ---------------------------------------------------------------------------

@app.put("/api/institution")
def update_institution(payload: InstitutionIn) -> dict[str, Any]:
    bank = _load_bank()
    bank["institution"] = payload.model_dump()
    _save_bank(bank)
    return {"status": "updated", "institution": bank["institution"]}


@app.post("/api/courses", status_code=201)
def create_course(payload: CourseIn) -> dict[str, Any]:
    bank = _load_bank()
    inst = bank.get("institution", {})
    code_clean = payload.course_code.strip().upper()
    course_id = re.sub(r"[^a-z0-9]+", "", code_clean.lower()) or _slug_id("course")
    if any(c.get("id") == course_id for c in bank["courses"]):
        course_id = f"{course_id}-{uuid.uuid4().hex[:4]}"
    course = {
        "id": course_id,
        "course_code": code_clean,
        "title": payload.title.strip(),
        "semester": payload.semester.strip(),
        "department": payload.department.strip() or inst.get("department", ""),
        "footer_text": payload.footer_text.strip() or f"{code_clean} | {payload.title.strip()} — {inst.get('name', '')}",
        "units": [],
    }
    bank["courses"].append(course)
    _save_bank(bank)
    return course


@app.put("/api/courses/{course_id}")
def update_course(course_id: str, payload: CourseIn) -> dict[str, Any]:
    bank = _load_bank()
    course = _find_course(bank, course_id)
    course["course_code"] = payload.course_code.strip().upper()
    course["title"] = payload.title.strip()
    course["semester"] = payload.semester.strip()
    course["department"] = payload.department.strip()
    course["footer_text"] = payload.footer_text.strip()
    _save_bank(bank)
    return course


@app.delete("/api/courses/{course_id}")
def delete_course(course_id: str) -> JSONResponse:
    bank = _load_bank()
    before = len(bank.get("courses", []))
    bank["courses"] = [c for c in bank.get("courses", []) if c.get("id") != course_id]
    if len(bank["courses"]) == before:
        raise HTTPException(status_code=404, detail=f"Course '{course_id}' not found.")
    _save_bank(bank)
    return JSONResponse({"status": "deleted", "course_id": course_id})


@app.post("/api/courses/{course_id}/units", status_code=201)
def create_unit(course_id: str, payload: UnitIn) -> dict[str, Any]:
    bank = _load_bank()
    course = _find_course(bank, course_id)
    unit = {
        "id": _slug_id(f"{course_id}-u{payload.unit_number}"),
        "unit_number": payload.unit_number,
        "title": payload.title.strip(),
        "topics": [],
    }
    course.setdefault("units", []).append(unit)
    course["units"].sort(key=lambda u: u.get("unit_number", 0))
    _save_bank(bank)
    return unit


@app.put("/api/courses/{course_id}/units/{unit_id}")
def update_unit(course_id: str, unit_id: str, payload: UnitIn) -> dict[str, Any]:
    bank = _load_bank()
    course = _find_course(bank, course_id)
    unit = _find_unit(course, unit_id)
    unit["unit_number"] = payload.unit_number
    unit["title"] = payload.title.strip()
    course["units"].sort(key=lambda u: u.get("unit_number", 0))
    _save_bank(bank)
    return unit


@app.delete("/api/courses/{course_id}/units/{unit_id}")
def delete_unit(course_id: str, unit_id: str) -> JSONResponse:
    bank = _load_bank()
    course = _find_course(bank, course_id)
    before = len(course.get("units", []))
    course["units"] = [u for u in course.get("units", []) if u.get("id") != unit_id]
    if len(course["units"]) == before:
        raise HTTPException(status_code=404, detail=f"Unit '{unit_id}' not found.")
    _save_bank(bank)
    return JSONResponse({"status": "deleted", "unit_id": unit_id})


@app.post("/api/courses/{course_id}/units/{unit_id}/topics", status_code=201)
def create_topic(course_id: str, unit_id: str, payload: TopicIn) -> dict[str, Any]:
    bank = _load_bank()
    course = _find_course(bank, course_id)
    unit = _find_unit(course, unit_id)
    topic_id = _slug_id(f"{unit_id}-t")
    topic = {
        "id": topic_id,
        "title": payload.title.strip(),
        "learning_objective": payload.learning_objective.strip(),
        "subpoints": _serialize_subpoints(topic_id, payload.subpoints),
    }
    unit.setdefault("topics", []).append(topic)
    _save_bank(bank)
    return topic


@app.put("/api/courses/{course_id}/units/{unit_id}/topics/{topic_id}")
def update_topic(course_id: str, unit_id: str, topic_id: str, payload: TopicIn) -> dict[str, Any]:
    bank = _load_bank()
    course = _find_course(bank, course_id)
    unit = _find_unit(course, unit_id)
    topic = _find_topic(unit, topic_id)
    topic["title"] = payload.title.strip()
    topic["learning_objective"] = payload.learning_objective.strip()
    topic["subpoints"] = _serialize_subpoints(topic_id, payload.subpoints)
    _save_bank(bank)
    return topic


@app.delete("/api/courses/{course_id}/units/{unit_id}/topics/{topic_id}")
def delete_topic(course_id: str, unit_id: str, topic_id: str) -> JSONResponse:
    bank = _load_bank()
    course = _find_course(bank, course_id)
    unit = _find_unit(course, unit_id)
    before = len(unit.get("topics", []))
    unit["topics"] = [t for t in unit.get("topics", []) if t.get("id") != topic_id]
    if len(unit["topics"]) == before:
        raise HTTPException(status_code=404, detail=f"Topic '{topic_id}' not found.")
    _save_bank(bank)
    return JSONResponse({"status": "deleted", "topic_id": topic_id})


@app.post("/api/logo")
async def upload_logo_alias(request: Request) -> dict[str, Any]:
    return await admin_upload_logo(request)


@app.post("/api/logo/reset")
def reset_logo() -> dict[str, Any]:
    bank = _load_bank()
    inst = bank.get("institution", {})
    generate_college_logo(
        output_path=LOGO_PATH,
        primary_hex=inst.get("primary_color", "#1B365D"),
        accent_hex=inst.get("accent_color", "#C59B27"),
    )
    return {"status": "reset", "path": "/assets/college_logo.png"}


@app.post("/api/compile")
def compile_slides(payload: CompileRequest) -> StreamingResponse:
    """Multi-topic lecture deck compiler endpoint."""
    bank = _load_bank()
    institution = bank.get("institution", {})
    course = _find_course(bank, payload.course_id)
    selected_set = set(payload.selected_subpoint_ids)

    filtered_units: list[dict[str, Any]] = []
    for unit in course.get("units", []):
        filtered_topics: list[dict[str, Any]] = []
        for topic in unit.get("topics", []):
            chosen_subpoints = [
                sp for sp in topic.get("subpoints", []) if sp.get("id") in selected_set
            ]
            if chosen_subpoints:
                filtered_topics.append({**topic, "subpoints": chosen_subpoints})
        if filtered_topics:
            filtered_units.append({**unit, "topics": filtered_topics})

    if not filtered_units:
        raise HTTPException(
            status_code=400,
            detail="No matching syllabus sub-points found for the selected IDs.",
        )

    if not LOGO_PATH.exists():
        generate_college_logo(LOGO_PATH)

    pptx_stream = compile_lecture_pptx(
        institution=institution,
        course=course,
        selected_units=filtered_units,
        lecture_title=payload.lecture_title,
        instructor_name=payload.instructor_name,
        lecture_date=payload.lecture_date,
        logo_path=LOGO_PATH,
        include_agenda=payload.include_agenda,
        include_unit_dividers=payload.include_unit_dividers,
        include_summary=payload.include_summary,
        include_details=payload.include_details,
        max_bullets_per_slide=payload.max_bullets_per_slide,
        custom_notes=payload.custom_notes,
        custom_bullets=payload.custom_bullets,
    )

    course_code = course.get("course_code") or course.get("code") or "Lecture"
    safe_slug = re.sub(r"[^A-Za-z0-9_-]+", "_", f"{course_code}_{payload.lecture_title}").strip("_")
    filename = f"{safe_slug[:60] or 'Lecture_Deck'}.pptx"

    return StreamingResponse(
        pptx_stream,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


# ---------------------------------------------------------------------------
# Static Frontend & Assets Serving (mounted after API routes)
# ---------------------------------------------------------------------------

@app.get("/assets/college_logo.png")
def serve_logo() -> FileResponse:
    if not LOGO_PATH.exists():
        generate_college_logo(LOGO_PATH)
    return FileResponse(
        LOGO_PATH,
        media_type="image/png",
        headers={"Cache-Control": "no-store, max-age=0"},
    )


# ---------------------------------------------------------------------------
# Persistent Storage & History Endpoints (Documents + Generated PPTs)
# ---------------------------------------------------------------------------

@app.get("/api/storage")
def get_storage_catalog() -> dict[str, Any]:
    """Return full table rows for all uploaded documents and all generated PPTs."""
    docs_out: list[dict[str, Any]] = []
    for doc in list_bank_docs():
        doc_id = str(doc.get("doc_id") or "")
        raw_file = resolve_uploaded_doc_file(doc_id, doc, CACHE_ROOT)
        fsize = doc.get("file_size") or (raw_file.stat().st_size if raw_file else 0)
        docs_out.append(
            {
                "doc_id": doc_id,
                "filename": doc.get("filename", ""),
                "title": doc.get("title", ""),
                "doc_type": str(doc.get("doc_type", "")).upper(),
                "uploaded_at": doc.get("created_at", ""),
                "main_points_count": doc.get("main_points_count", 0),
                "subpoints_count": doc.get("subpoints_count", 0),
                "media_count": len(doc.get("media", []) or []),
                "file_size": fsize,
                "has_raw_file": raw_file is not None,
                "open_url": f"/api/storage/doc/{doc_id}/open",
                "download_url": f"/api/storage/doc/{doc_id}/open?download=1",
                "launch_url": f"/api/storage/doc/{doc_id}/launch",
            }
        )

    ppts_out = list_stored_ppts()
    return {
        "documents": docs_out,
        "ppts": ppts_out,
        "total_docs": len(docs_out),
        "total_ppts": len(ppts_out),
        "total_slides": sum(int(p.get("slide_count") or 0) for p in ppts_out),
    }


@app.get("/api/storage/ppt/{ppt_id}/slides")
def get_stored_ppt_slides(ppt_id: str) -> dict[str, Any]:
    """Return the complete slide-by-slide visual & text breakdown of a stored PPTX."""
    found = get_ppt_record_and_path(ppt_id)
    if found is None:
        raise HTTPException(status_code=404, detail="Stored PPT not found.")
    rec, pptx_path = found
    slides = extract_ppt_slides_preview(pptx_path)
    return {
        "ppt": {
            **rec,
            "open_url": f"/api/storage/ppt/{ppt_id}/open",
            "download_url": f"/api/storage/ppt/{ppt_id}/open?download=1",
            "launch_url": f"/api/storage/ppt/{ppt_id}/launch",
        },
        "slides": slides,
    }


@app.get("/api/storage/ppt/{ppt_id}/open")
def open_stored_ppt(ppt_id: str, download: int = 0) -> FileResponse:
    """Serve the stored .pptx file (inline or attachment download)."""
    found = get_ppt_record_and_path(ppt_id)
    if found is None:
        raise HTTPException(status_code=404, detail="Stored PPT not found.")
    rec, pptx_path = found
    disp = "attachment" if download else "inline"
    fname = rec.get("filename") or pptx_path.name
    return FileResponse(
        path=pptx_path,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        headers={"Content-Disposition": f'{disp}; filename="{fname}"'},
    )


@app.post("/api/storage/ppt/{ppt_id}/launch")
def launch_stored_ppt(ppt_id: str) -> dict[str, Any]:
    """Open a verified stored PPT directly in the local default application (PowerPoint)."""
    found = get_ppt_record_and_path(ppt_id)
    if found is None:
        raise HTTPException(status_code=404, detail="Stored PPT not found.")
    rec, pptx_path = found
    opened = launch_local_file(pptx_path)
    return {
        "status": "opened" if opened else "fallback_download",
        "filename": rec.get("filename") or pptx_path.name,
        "download_url": f"/api/storage/ppt/{ppt_id}/open?download=1",
    }


@app.delete("/api/storage/ppt/{ppt_id}")
def remove_stored_ppt(ppt_id: str) -> dict[str, Any]:
    if not delete_stored_ppt(ppt_id):
        raise HTTPException(status_code=404, detail="Stored PPT not found.")
    return {"status": "deleted", "ppt_id": ppt_id}


@app.get("/api/storage/doc/{doc_id}/open")
def open_stored_doc(doc_id: str, download: int = 0) -> FileResponse:
    """Serve an uploaded document file inline (for PDF/MD) or as attachment."""
    doc = load_cached_document(doc_id)
    if doc is None:
        raise HTTPException(status_code=404, detail="Uploaded document not found.")
    raw_file = resolve_uploaded_doc_file(doc_id, doc, CACHE_ROOT)
    if raw_file is None:
        raise HTTPException(status_code=404, detail="Original uploaded file is not available on disk.")

    ext = str(doc.get("doc_type") or raw_file.suffix.lstrip(".")).lower()
    mime_map = {
        "pdf": "application/pdf",
        "md": "text/plain; charset=utf-8",
        "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    }
    media_type = mime_map.get(ext, "application/octet-stream")
    disp = "attachment" if (download or ext in ("pptx", "docx")) else "inline"
    fname = doc.get("filename") or raw_file.name
    return FileResponse(
        path=raw_file,
        media_type=media_type,
        headers={"Content-Disposition": f'{disp}; filename="{fname}"'},
    )


@app.post("/api/storage/doc/{doc_id}/launch")
def launch_stored_doc(doc_id: str) -> dict[str, Any]:
    """Open a verified uploaded document directly in the local default application."""
    doc = load_cached_document(doc_id)
    if doc is None:
        raise HTTPException(status_code=404, detail="Uploaded document not found.")
    raw_file = resolve_uploaded_doc_file(doc_id, doc, CACHE_ROOT)
    if raw_file is None:
        raise HTTPException(status_code=404, detail="Original uploaded file is not available on disk.")
    opened = launch_local_file(raw_file)
    return {
        "status": "opened" if opened else "fallback_browser",
        "filename": doc.get("filename") or raw_file.name,
        "open_url": f"/api/storage/doc/{doc_id}/open",
    }


@app.get("/admin")
def serve_admin_alias() -> FileResponse:
    return FileResponse(FRONTEND_DIR / "admin.html")


@app.get("/storage")
def serve_storage_alias() -> FileResponse:
    return FileResponse(FRONTEND_DIR / "storage.html")


app.mount("/", StaticFiles(directory=str(FRONTEND_DIR), html=True), name="frontend")
