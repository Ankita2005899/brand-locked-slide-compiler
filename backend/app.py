"""FastAPI offline server for the Brand-Locked Lecture & Slide Compiler."""

from __future__ import annotations

import base64
import json
import re
import uuid
from io import BytesIO
from pathlib import Path
from typing import Any

from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse
from PIL import Image, UnidentifiedImageError
from pydantic import BaseModel, Field

from assets.generate_logo import generate_college_logo
from backend.pptx_compiler import compile_lecture_pptx

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_PATH = BASE_DIR / "data" / "syllabus_bank.json"
ASSETS_DIR = BASE_DIR / "assets"
LOGO_PATH = ASSETS_DIR / "college_logo.png"
FRONTEND_DIR = BASE_DIR / "frontend"

app = FastAPI(
    title="Brand-Locked Lecture & Slide Compiler",
    description="100% offline FastAPI + python-pptx lecture slide compiler",
    version="1.1.0",
)


# ---------------------------------------------------------------------------
# Data persistence helpers
# ---------------------------------------------------------------------------

def _load_bank() -> dict[str, Any]:
    if not DATA_PATH.exists():
        raise HTTPException(status_code=500, detail="syllabus_bank.json not found.")
    with DATA_PATH.open("r", encoding="utf-8") as f:
        return json.load(f)


def _save_bank(bank: dict[str, Any]) -> None:
    DATA_PATH.parent.mkdir(parents=True, exist_ok=True)
    with DATA_PATH.open("w", encoding="utf-8") as f:
        json.dump(bank, f, indent=2, ensure_ascii=False)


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
    primary_color: str = Field("#1B365D", pattern=r"^#[0-9A-Fa-f]{6}$")
    accent_color: str = Field("#C59B27", pattern=r"^#[0-9A-Fa-f]{6}$")
    surface_color: str = Field("#F4F6FA", pattern=r"^#[0-9A-Fa-f]{6}$")
    text_color: str = Field("#1E293B", pattern=r"^#[0-9A-Fa-f]{6}$")
    footer_text: str = Field("", max_length=220)


class LogoUploadIn(BaseModel):
    filename: str = Field("college_logo.png", max_length=150)
    data_url: str = Field(..., min_length=20)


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
    custom_notes: str = Field("", max_length=800)
    custom_bullets: list[str] = Field(default_factory=list)


# ---------------------------------------------------------------------------
# Frontend & Static Asset Routes (100% local, zero CDN)
# ---------------------------------------------------------------------------

@app.get("/")
def serve_index() -> FileResponse:
    return FileResponse(FRONTEND_DIR / "index.html")


@app.get("/index.html")
def serve_index_alias() -> FileResponse:
    return FileResponse(FRONTEND_DIR / "index.html")


@app.get("/admin")
@app.get("/admin.html")
def serve_admin() -> FileResponse:
    return FileResponse(FRONTEND_DIR / "admin.html")


@app.get("/styles.css")
def serve_styles() -> FileResponse:
    return FileResponse(FRONTEND_DIR / "styles.css", media_type="text/css")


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
# API Routes
# ---------------------------------------------------------------------------

@app.get("/api/health")
def health_check() -> dict[str, Any]:
    bank = _load_bank()
    return {
        "status": "ok",
        "offline": True,
        "courses_count": len(bank.get("courses", [])),
        "logo_exists": LOGO_PATH.exists(),
    }


@app.get("/api/syllabus")
def get_syllabus() -> dict[str, Any]:
    return _load_bank()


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
def upload_logo(payload: LogoUploadIn) -> dict[str, Any]:
    """Decode base64 data URL image, normalize to PNG via Pillow, and save."""
    data_url = payload.data_url.strip()
    if "," in data_url:
        _, b64_part = data_url.split(",", 1)
    else:
        b64_part = data_url

    try:
        raw_bytes = base64.b64decode(b64_part, validate=True)
    except Exception as exc:
        raise HTTPException(status_code=400, detail="Invalid base64 image payload.") from exc

    if len(raw_bytes) > 5 * 1024 * 1024:
        raise HTTPException(status_code=400, detail="Logo image must be under 5 MB.")

    try:
        with Image.open(BytesIO(raw_bytes)) as img:
            img = img.convert("RGBA")
            img.thumbnail((800, 800), Image.Resampling.LANCZOS)
            LOGO_PATH.parent.mkdir(parents=True, exist_ok=True)
            img.save(LOGO_PATH, format="PNG")
            width, height = img.size
    except UnidentifiedImageError as exc:
        raise HTTPException(status_code=400, detail="Uploaded file is not a valid image.") from exc

    return {"status": "updated", "width": width, "height": height, "path": "/assets/college_logo.png"}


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
