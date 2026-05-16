"""
main.py — FastAPI web server for the PDF-to-Excel extractor.

Run with:
    cd "app folder"
    uvicorn main:app --reload --port 8000

Then open http://localhost:8000 in your browser.
"""

import io
import re
import sys
from pathlib import Path

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import StreamingResponse
from fastapi.staticfiles import StaticFiles

# Resolve Logic folder relative to this file so the import works regardless
# of where uvicorn is launched from.
_LOGIC_DIR = Path(__file__).parent.parent / "Logic folder"
sys.path.insert(0, str(_LOGIC_DIR))

from extractor_service import extract_to_bytes  # noqa: E402

# ──────────────────────────────────────────────
MAX_PDF_BYTES = 10 * 1024 * 1024   # 10 MB

app = FastAPI(title="PDF to Excel Extractor")


# ──────────────────────────────────────────────
# Page-number parser
# Accepts: "6, 7"  |  "5-10"  |  "1, 3-5, 8"  |  "321 58 59"
# ──────────────────────────────────────────────
def parse_pages(s: str) -> list:
    pages = set()
    for part in re.split(r"[,\s]+", s.strip()):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            pages.update(range(int(a.strip()), int(b.strip()) + 1))
        else:
            pages.add(int(part))
    if not pages:
        raise ValueError("No valid page numbers found.")
    return sorted(pages)


# ──────────────────────────────────────────────
# Routes
# ──────────────────────────────────────────────
@app.get("/health")
def health():
    return {"status": "ok"}


@app.post("/extract")
async def extract(
    file: UploadFile = File(...),
    pages: str = Form(...),
):
    # File type check
    if not file.filename.lower().endswith(".pdf"):
        raise HTTPException(status_code=400, detail="Only PDF files are accepted.")

    pdf_bytes = await file.read()

    # Size limit
    if len(pdf_bytes) > MAX_PDF_BYTES:
        raise HTTPException(status_code=413, detail="PDF exceeds the 10 MB size limit.")

    # Magic-bytes sanity check
    if not pdf_bytes.startswith(b"%PDF"):
        raise HTTPException(status_code=400,
                            detail="Uploaded file does not appear to be a valid PDF.")

    # Parse page numbers
    try:
        page_list = parse_pages(pages)
    except ValueError as exc:
        raise HTTPException(status_code=400,
                            detail=f"Invalid page numbers: {exc}")

    # Run extraction
    try:
        excel_bytes = extract_to_bytes(pdf_bytes, page_list)
    except ValueError as exc:
        # No tables found — user-visible error
        raise HTTPException(status_code=422, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Extraction failed: {exc}")

    # Stream the Excel file back as a download
    stem     = Path(file.filename).stem
    filename = f"{stem}_extracted.xlsx"
    return StreamingResponse(
        io.BytesIO(excel_bytes),
        media_type=(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ),
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


# Serve the frontend — must be mounted LAST so API routes take priority
app.mount("/", StaticFiles(directory="static", html=True), name="static")
