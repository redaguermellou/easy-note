import base64
import json
import os
import re
import uuid
from pathlib import Path
from typing import Any

import httpx
import openpyxl
from openpyxl.utils import get_column_letter
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
UPLOAD_DIR = BASE_DIR / "uploads"
UPLOAD_DIR.mkdir(exist_ok=True)
STATIC_DIR.mkdir(exist_ok=True)

app = FastAPI(title="Massar Grade Assistant", version="1.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)


def _norm(text: Any) -> str:
    if text is None:
        return ""
    return str(text).strip().lower()


NAME_KEYWORDS = [
    "اسم", "إسم", "الاسم", "الإسم", "تلميذ", "التلميذ", "المتعلم",
    "nom", "prenom", "prénom", "eleve", "élève", "student", "name", "النس", "النسب",
]
CODE_KEYWORDS = ["مسار", "massar", "code", "رمز", "رقم التسجيل", "cne", "id"]
GRADE_KEYWORDS = ["نقطة", "النقطة", "فرض", "الفرض", "أنشطة", "الأنشطة", "note", "cc", "controle", "contrôle", "exam", "grade", "score", "/20", "/10"]


def _detect_sheet_structure(ws: openpyxl.worksheet.worksheet.Worksheet, override_header_row: int | None = None) -> dict:
    max_row = min(ws.max_row or 0, 500)
    max_col = min(ws.max_column or 0, 40)

    if max_row == 0 or max_col == 0:
        return {
            "name": ws.title,
            "header_row": 1,
            "columns": [],
            "rows": [],
            "detected_name_col": None,
            "detected_code_col": None,
            "detected_grade_cols": [],
        }

    # Find header row
    header_row = override_header_row
    if header_row is None:
        best_row = 1
        best_score = -1
        for r in range(1, min(max_row, 35) + 1):
            row_vals = [_norm(ws.cell(r, c).value) for c in range(1, max_col + 1)]
            non_empty = [v for v in row_vals if v]
            if len(non_empty) < 2:
                continue
            score = 0
            for v in non_empty:
                if any(k in v for k in NAME_KEYWORDS):
                    score += 5
                if any(k in v for k in CODE_KEYWORDS):
                    score += 5
                if any(k in v for k in GRADE_KEYWORDS):
                    score += 3
            # Slight bonus for having multiple columns
            score += min(len(non_empty), 10) * 0.2
            if score > best_score:
                best_score = score
                best_row = r
        header_row = best_row

    # Build column metadata
    columns = []
    detected_name_col = None
    detected_code_col = None
    detected_grade_cols = []

    for c in range(1, max_col + 1):
        col_letter = get_column_letter(c)
        raw_header = ws.cell(header_row, c).value
        header_text = str(raw_header).strip() if raw_header is not None else f"Col {col_letter}"
        h_low = header_text.lower()

        # Check if column has any values below header
        has_data = False
        for r in range(header_row + 1, min(max_row, header_row + 15) + 1):
            if ws.cell(r, c).value is not None:
                has_data = True
                break

        if raw_header is None and not has_data:
            continue

        columns.append({
            "letter": col_letter,
            "index": c,
            "header": header_text,
        })

        if detected_code_col is None and any(k in h_low for k in CODE_KEYWORDS):
            detected_code_col = col_letter
        elif detected_name_col is None and any(k in h_low for k in NAME_KEYWORDS):
            detected_name_col = col_letter
        elif any(k in h_low for k in GRADE_KEYWORDS):
            detected_grade_cols.append(col_letter)

    # Fallback if name col wasn't matched by keyword
    if detected_name_col is None and columns:
        # Pick the first non-code column with string values
        for col in columns:
            if col["letter"] != detected_code_col:
                sample = ws.cell(header_row + 1, col["index"]).value
                if isinstance(sample, str) and len(sample.strip()) > 1:
                    detected_name_col = col["letter"]
                    break
        if detected_name_col is None:
            detected_name_col = columns[0]["letter"]

    # Extract data rows
    col_indices = {col["letter"]: col["index"] for col in columns}
    rows = []
    empty_streak = 0
    for r in range(header_row + 1, max_row + 1):
        cells = {}
        non_empty_count = 0
        for letter, c_idx in col_indices.items():
            val = ws.cell(r, c_idx).value
            if val is not None and str(val).strip() != "":
                non_empty_count += 1
            cells[letter] = val if val is not None else ""
        if non_empty_count == 0:
            empty_streak += 1
            if empty_streak >= 5:
                break
            continue
        empty_streak = 0
        # Skip summary/footer rows if name & code are both empty
        if detected_name_col and not str(cells.get(detected_name_col, "")).strip():
            if not detected_code_col or not str(cells.get(detected_code_col, "")).strip():
                continue
        rows.append({
            "row_index": r,
            "cells": cells,
        })

    return {
        "name": ws.title,
        "header_row": header_row,
        "columns": columns,
        "rows": rows,
        "detected_name_col": detected_name_col,
        "detected_code_col": detected_code_col,
        "detected_grade_cols": detected_grade_cols,
    }


@app.post("/api/parse-excel")
async def parse_excel(
    file: UploadFile = File(...),
    header_row: int | None = Form(None),
):
    if not file.filename or not file.filename.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(
            status_code=400,
            detail="Please upload a valid .xlsx Excel file exported from Massar.",
        )

    session_id = uuid.uuid4().hex[:12]
    session_dir = UPLOAD_DIR / session_id
    session_dir.mkdir(parents=True, exist_ok=True)
    orig_path = session_dir / "original.xlsx"

    content = await file.read()
    orig_path.write_bytes(content)

    try:
        wb = openpyxl.load_workbook(orig_path, data_only=False)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Could not read Excel file: {exc}")

    sheets = []
    for name in wb.sheetnames:
        ws = wb[name]
        sheets.append(_detect_sheet_structure(ws, override_header_row=header_row))

    return {
        "session_id": session_id,
        "filename": file.filename,
        "sheets": sheets,
    }


@app.post("/api/reparse-sheet")
async def reparse_sheet(
    session_id: str = Form(...),
    sheet_name: str = Form(...),
    header_row: int = Form(...),
):
    orig_path = UPLOAD_DIR / session_id / "original.xlsx"
    if not orig_path.exists():
        raise HTTPException(status_code=404, detail="Session expired. Please re-upload the Excel file.")

    wb = openpyxl.load_workbook(orig_path, data_only=False)
    if sheet_name not in wb.sheetnames:
        raise HTTPException(status_code=404, detail="Sheet not found.")

    return _detect_sheet_structure(wb[sheet_name], override_header_row=header_row)


class GradeUpdate(BaseModel):
    row_index: int
    col_letter: str
    value: Any


class ExportRequest(BaseModel):
    session_id: str
    filename: str
    sheet_name: str
    updates: list[GradeUpdate]


@app.post("/api/export-excel")
async def export_excel(req: ExportRequest):
    session_dir = UPLOAD_DIR / req.session_id
    orig_path = session_dir / "original.xlsx"
    if not orig_path.exists():
        raise HTTPException(status_code=404, detail="Session expired. Please re-upload the Excel file.")

    wb = openpyxl.load_workbook(orig_path)
    if req.sheet_name not in wb.sheetnames:
        raise HTTPException(status_code=404, detail="Sheet not found in workbook.")

    ws = wb[req.sheet_name]
    for upd in req.updates:
        cell_ref = f"{upd.col_letter}{upd.row_index}"
        val = upd.value
        if val is None or (isinstance(val, str) and val.strip() == ""):
            ws[cell_ref].value = None
        else:
            # Try converting numeric strings cleanly
            if isinstance(val, str):
                cleaned = val.strip().replace(",", ".")
                try:
                    num = float(cleaned)
                    ws[cell_ref].value = int(num) if num.is_integer() else num
                except ValueError:
                    ws[cell_ref].value = val.strip()
            elif isinstance(val, (int, float)):
                ws[cell_ref].value = int(val) if float(val).is_integer() else float(val)
            else:
                ws[cell_ref].value = val

    safe_name = re.sub(r'[^\w\-. ()\u0600-\u06FF]', '_', req.filename)
    if not safe_name.lower().endswith(".xlsx"):
        safe_name += ".xlsx"
    out_name = f"filled_{safe_name}"
    out_path = session_dir / out_name
    wb.save(out_path)

    return FileResponse(
        path=out_path,
        filename=out_name,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.post("/api/ocr-grades")
async def ocr_grades(
    image: UploadFile = File(...),
    students_json: str = Form(...),
    api_key: str = Form(""),
    model: str = Form("gemini-2.5-flash"),
    max_grade: float = Form(20.0),
):
    key = (api_key or os.environ.get("GEMINI_API_KEY", "")).strip()
    if not key:
        raise HTTPException(
            status_code=400,
            detail="Missing Gemini API key. Paste your Gemini API key in Settings (free from Google AI Studio).",
        )

    try:
        students = json.loads(students_json)
    except Exception:
        raise HTTPException(status_code=400, detail="Invalid students_json payload.")

    img_bytes = await image.read()
    if not img_bytes:
        raise HTTPException(status_code=400, detail="Empty image file.")

    mime_type = image.content_type or "image/jpeg"
    img_b64 = base64.b64encode(img_bytes).decode("utf-8")

    student_lines = "\n".join(
        f"- row_index: {s['row_index']} | code: {s.get('code', '')} | name: {s.get('name', '')}"
        for s in students
    )

    prompt = f"""You are helping a teacher transcribe handwritten student grades from a paper sheet into a Massar Excel file.

Here is the official list of students from the Massar Excel sheet:
{student_lines}

Carefully examine the attached photo of the handwritten paper.
For each student you can read on the paper:
1. Match them to the closest student in the official Massar list above (using name in Arabic or French, student number/order, or Massar code).
2. Read the grade carefully (grades are usually between 0 and {max_grade}, and may use commas or dots like 14,5 or 14.5, or fractions like 14 1/2 = 14.5).
3. If a student is marked absent (e.g. غ, غائب, ABS, A), set "grade" to "ABS".
4. Rate your confidence as "high", "medium", or "low" (use "medium" or "low" if handwriting is messy, ambiguous, or the name match is uncertain).

Return ONLY valid JSON matching this exact schema:
{{
  "matches": [
    {{
      "row_index": 12,
      "grade": 15.5,
      "paper_name": "name as written on paper",
      "paper_grade_raw": "raw text read from paper",
      "confidence": "high",
      "note": "optional short note if uncertain"
    }}
  ],
  "unmatched": [
    {{
      "paper_name": "name on paper not found in list",
      "paper_grade_raw": "grade on paper",
      "note": "why it couldn't be matched"
    }}
  ]
}}"""

    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={key}"
    payload = {
        "contents": [
            {
                "parts": [
                    {"text": prompt},
                    {
                        "inline_data": {
                            "mime_type": mime_type,
                            "data": img_b64,
                        }
                    },
                ]
            }
        ],
        "generationConfig": {
            "temperature": 0.1,
            "responseMimeType": "application/json",
        },
    }

    async with httpx.AsyncClient(timeout=60.0) as client:
        resp = await client.post(url, json=payload)

    if resp.status_code != 200:
        try:
            err_msg = resp.json().get("error", {}).get("message", resp.text)
        except Exception:
            err_msg = resp.text
        raise HTTPException(status_code=resp.status_code, detail=f"Gemini API error: {err_msg}")

    data = resp.json()
    try:
        text = data["candidates"][0]["content"]["parts"][0]["text"]
        parsed = json.loads(text)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Failed to parse AI response: {exc}")

    return JSONResponse(content=parsed)


app.mount("/", StaticFiles(directory=str(STATIC_DIR), html=True), name="static")
