# Brand-Locked Lecture & Slide Compiler

A **100% offline** Python + FastAPI + `python-pptx` desktop/local web application that lets teachers check off syllabus topics and sub-points and compile a brand-locked institutional `.pptx` slide deck in seconds.

- Zero external CDN links
- Zero Google Fonts URLs
- Zero cloud API calls

## Project Structure

```text
brand-locked-slide-compiler/
├── backend/
│   ├── __init__.py
│   ├── app.py               # FastAPI server + static UI + JSON syllabus CRUD + /api/compile
│   └── pptx_compiler.py     # Brand-locked widescreen 16:9 python-pptx deck builder
├── data/
│   └── syllabus_bank.json   # Pre-loaded courses, units, topics, sub-points & brand colors
├── assets/
│   ├── generate_logo.py     # Offline Pillow script to generate placeholder college_logo.png
│   └── college_logo.png     # Institutional crest logo embedded onto slides
├── frontend/
│   ├── index.html           # Teacher checkbox picker UI + live deck preview
│   ├── admin.html           # Admin UI: add/edit syllabus topics & upload college logo
│   └── styles.css           # Self-contained offline styling using system fonts
└── requirements.txt         # fastapi, uvicorn, python-pptx, pillow, pydantic
```

## Setup & Run in VS Code

1. Open the `brand-locked-slide-compiler` folder in VS Code.
2. Create and activate a virtual environment (optional if packages are installed globally):
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   pip install -r requirements.txt
   ```
3. (Optional) Regenerate the placeholder logo at any time:
   ```powershell
   python assets/generate_logo.py
   ```
   Or upload any PNG/JPG/WEBP college logo directly in the Admin UI (`http://127.0.0.1:8000/admin.html`).
4. Start the offline FastAPI server:
   ```powershell
   python -m uvicorn backend.app:app --reload
   ```
5. Open in your browser:
   - **Teacher Compiler UI**: `http://127.0.0.1:8000/`
   - **Admin & Syllabus Manager**: `http://127.0.0.1:8000/admin.html`
