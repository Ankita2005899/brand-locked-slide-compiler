# SlideVault — Brand-Locked Lecture & Slide Compiler

A **100% offline** Python + FastAPI + `python-pptx` application for compiling standardized, brand-locked 16:9 PowerPoint lecture decks from a curated institutional syllabus bank.

- Zero external CDN links
- Zero Google Fonts URLs
- Zero external JS/CSS frameworks or cloud API calls

## Project Structure

```text
brand-locked-slide-compiler/
├── backend/
│   ├── __init__.py
│   ├── app.py               # FastAPI server, static UI, catalog/admin APIs & .pptx FileResponse
│   └── pptx_compiler.py     # 16:9 python-pptx compiler (#FFFFFF, #2563EB, #ECFDF5/#10B981)
├── data/
│   └── syllabus_bank.json   # Pre-loaded Machine Learning & Data Structures syllabus bank
├── assets/
│   ├── generate_logo.py     # Internal logo reset helper used by /api/logo/reset
│   └── college_logo.png     # Official institutional logo embedded on Title & Content slides
├── frontend/
│   ├── index.html           # Teacher SlideVault picker UI + live slide order preview
│   ├── admin.html           # HOD/Admin Bank: upload logo & add courses/units/topics/sub-points
│   └── styles.css           # Bright white/blue/faint-green academic SaaS theme (system fonts)
├── generate_sample_logo.py  # Standalone script to generate a blue-and-green placeholder logo
├── requirements.txt         # fastapi, uvicorn, python-pptx, pillow, pydantic
└── README.md
```

---

## Setup in VS Code (Windows PowerShell)

1. Open the `brand-locked-slide-compiler` folder in VS Code (**File → Open Folder...**).
2. Open the integrated terminal (**Terminal → New Terminal** or `` Ctrl + ` ``).
3. Create a virtual environment and install dependencies:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

*(If PowerShell blocks script activation on your machine, run `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned` once, or install globally with `pip install -r requirements.txt`.)*

4. **(Optional) Generate a fresh blue-and-green placeholder logo** if you do not have `assets/college_logo.png` yet:

```powershell
python generate_sample_logo.py
```

5. **Start the offline server**:

```powershell
uvicorn backend.app:app --reload
```

*(If running outside a virtual environment and `uvicorn` is not on your `PATH`, use `python -m uvicorn backend.app:app --reload`.)*

---

## 60-Second Offline Demo

1. **Launch & Verify Offline Mode (10s)**
   Open `http://127.0.0.1:8000/` in your browser. Notice the **Offline Ready** badge in the top header and the white/blue/faint-green **SlideVault** interface.
2. **Pick Topic & Sub-points (20s)**
   - In the left panel, choose **AI501 — Machine Learning → Unit 1 → Linear Regression & Gradient Optimization**.
   - Enter a **Faculty Name** (e.g., `Prof. Ankita Bandal`) and select the **Full Lecture** preset pill.
   - Click any sub-point card in the center area to toggle its faint-green selection highlight, or open **+ Add 1 Custom Slide** to add one-off lecture bullets.
3. **Compile & Inspect Deck (15s)**
   - Check the live **Slide Order Preview** and locked footer (`Department | Course Code | Topic | Faculty Name`) on the right.
   - Click **Generate Branded PPTX** to download the `.pptx` file immediately. Open it in PowerPoint / LibreOffice to inspect the centered Title logo, top-right corner logo on content slides, `#2563EB` header bars, `#ECFDF5`/`#10B981` formula callouts, and speaker notes.
4. **Admin Bank Customization (15s)**
   - Click **Admin Bank** (`http://127.0.0.1:8000/admin.html`) to test instant local logo preview/upload (`POST /api/admin/logo`) or add a new Course / Unit / Topic directly into `data/syllabus_bank.json` (`POST /api/admin/topic`).
