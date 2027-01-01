"""Gemini-only extraction for Doorwin job-order uploads.

This module is intentionally independent from upload_parser.py.
"""
from __future__ import annotations

import csv
import io
import json
import os
import re
from pathlib import Path
from typing import Any


PROMPT = """
You are an expert document reader for a door manufacturing job-order system.
Read the supplied file and return ONLY valid JSON matching this schema:
{
  "job_number": "",
  "client_name": "",
  "job_date": "",
  "company_name": "DOORWIN TECHNOLOGIES PVT LTD",
  "ref_erp": "",
  "ref_po": "",
  "ref_quotation": "",
  "ref_person": "",
  "job_description": "",
  "powder_colour": "",
  "doors": [
    {
      "door_no": "",
      "description": "",
      "shutter_type": "",
      "door_type": "single_leaf",
      "width_mm": 0,
      "height_mm": 0,
      "rebate_mm": 125,
      "opening": "",
      "quantity": 1,
      "main_leaf_ratio": null
    }
  ],
  "hardware_schedule": [
    {
      "description": "",
      "quantity": 0,
      "value": "",
      "specification": "",
      "kind": "hardware",
      "quantity_basis": "job_total",
      "scope": "our_scope"
    }
  ]
}
Rules:
- Extract all job metadata, every door row, and every hardware/material row visible.
- Dimensions are millimetres. Never mistake price, rate, amount, area, or item number for door quantity.
- Door quantity must come from the actual Qty/Quantity column. If uncertain, use 1 and do not guess.
- width_mm and height_mm are the opening/frame dimensions, not calculated shutter or blank dimensions.
- Map door type to single_leaf, double_leaf, double_leaf_equal, double_leaf_unequal, or fire_rated.
- IMPORTANT: Read the SELECTED VALUE in the Shutter field, not the field label or its list of choices. A label or dropdown list such as "Shutter - Single / Double / Triple" is NOT a selected value.
- A selected value of "Double", "Double Door", "Double Leaf", "2 Leaf", "Two Leaf", "Equal Double", or "Unequal Double" MUST be classified as a double door. Do not return single_leaf for any of these values.
- A selected value of "Single" or "Single Door" is single_leaf ONLY when the selected value itself clearly says single.
- Use double_leaf_unequal for unequal double leaves and double_leaf_equal for equal double leaves. If the document confirms a double door but does not establish equal/unequal leaves, use double_leaf.
- Use fire_rated when fire-rated is explicitly stated; do not lose the fire-rated classification.
- Always return the actual selected Shutter value in shutter_type, and preserve the door description separately.
- Hardware quantity is the quantity printed in the hardware schedule. Use quantity_basis="job_total" unless the document explicitly states per door.
- kind must be hardware or material. scope must be our_scope or client_scope.
- Use empty strings for unknown text, null for unknown optional ratio, and omit uncertain door rows rather than inventing dimensions.
- Do not calculate shutter sizes, blank sizes, frame cuts, hinges, or any other manufacturing quantities. The application calculates these later.
- Return JSON only, with no markdown fences or explanation.
"""


def _extract_text(filename: str, data: bytes) -> str:
    ext = Path(filename).suffix.lower()
    if ext in {".txt", ".md", ".json", ".xml", ".html", ".rtf"}:
        return data.decode("utf-8-sig", errors="replace")
    if ext == ".csv":
        return data.decode("utf-8-sig", errors="replace")
    if ext in {".xlsx", ".xlsm"}:
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
        chunks = []
        for ws in wb.worksheets:
            chunks.append(f"\nSHEET: {ws.title}")
            for row in ws.iter_rows(values_only=True):
                values = ["" if v is None else str(v) for v in row]
                if any(v.strip() for v in values):
                    chunks.append(" | ".join(values))
        return "\n".join(chunks)
    if ext == ".xls":
        import pandas as pd
        book = pd.ExcelFile(io.BytesIO(data))
        chunks = []
        for sheet in book.sheet_names:
            frame = pd.read_excel(book, sheet_name=sheet, header=None).fillna("")
            chunks.append(f"\nSHEET: {sheet}\n{frame.to_csv(index=False, header=False)}")
        return "\n".join(chunks)
    if ext == ".docx":
        from docx import Document
        doc = Document(io.BytesIO(data))
        chunks = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                chunks.append(" | ".join(cell.text for cell in row.cells))
        return "\n".join(chunks)
    if ext == ".pptx":
        from pptx import Presentation
        prs = Presentation(io.BytesIO(data))
        chunks = []
        for index, slide in enumerate(prs.slides, start=1):
            chunks.append(f"SLIDE {index}")
            for shape in slide.shapes:
                if getattr(shape, "has_text_frame", False) and shape.text.strip():
                    chunks.append(shape.text)
                if getattr(shape, "has_table", False):
                    for row in shape.table.rows:
                        chunks.append(" | ".join(cell.text for cell in row.cells))
        return "\n".join(chunks)
    raise ValueError(f"Unsupported document format: {ext or 'no extension'}")


def _normalise(payload: dict[str, Any], filename: str) -> dict[str, Any]:
    job = {
        "job_number": "", "client_name": "", "job_date": "",
        "company_name": "DOORWIN TECHNOLOGIES PVT LTD", "ref_erp": "",
        "ref_po": "", "ref_quotation": "", "ref_person": "",
        "job_description": "", "powder_colour": "", "doors": [],
        "hardware_schedule": [],
    }
    for key in job:
        if key in payload and key not in {"doors", "hardware_schedule"}:
            job[key] = payload[key] if payload[key] is not None else ""
    for raw in payload.get("doors") or []:
        if not isinstance(raw, dict):
            continue
        try:
            width, height = float(raw.get("width_mm") or 0), float(raw.get("height_mm") or 0)
            qty = int(float(raw.get("quantity") or 1))
        except (TypeError, ValueError):
            continue
        if width <= 0 or height <= 0 or qty <= 0:
            continue
        typ = str(raw.get("door_type") or "single_leaf").lower()
        description = str(raw.get("description") or "").strip()
        shutter_type = str(raw.get("shutter_type") or raw.get("shutter") or "").strip()

        # Correct Gemini's occasional single_leaf result when the selected
        # shutter value explicitly identifies a double door. "Double" alone
        # is a valid selected value (the previous regex missed this case).
        selected_shutter = shutter_type.strip()
        double_pattern = r"\b(?:double(?:\s*[-_]?\s*(?:door|leaf))?|2\s*[- ]?leaf|two\s*[- ]?leaf|unequal\s+double|equal\s+double)\b"
        single_pattern = r"\b(?:single(?:\s*[-_]?\s*(?:door|leaf))?)\b"
        if re.search(double_pattern, selected_shutter, re.I):
            if typ != "fire_rated":
                typ = "double_leaf"
        elif re.search(single_pattern, selected_shutter, re.I):
            if typ != "fire_rated":
                typ = "single_leaf"

        if typ not in {"single_leaf", "double_leaf", "double_leaf_equal", "double_leaf_unequal", "fire_rated"}:
            typ = "single_leaf"
        door = {
            "door_no": str(raw.get("door_no") or ""),
            "description": description,
            "shutter_type": shutter_type,
            "door_type": typ,
            "width_mm": width, "height_mm": height,
            "rebate_mm": float(raw.get("rebate_mm") or 125),
            "opening": str(raw.get("opening") or ""),
            "quantity": qty,
        }
        if raw.get("main_leaf_ratio") is not None:
            try:
                door["main_leaf_ratio"] = float(raw["main_leaf_ratio"])
            except (TypeError, ValueError):
                pass
        job["doors"].append(door)
    for raw in payload.get("hardware_schedule") or []:
        if not isinstance(raw, dict) or not str(raw.get("description") or "").strip():
            continue
        try:
            qty = float(raw.get("quantity") or 0)
        except (TypeError, ValueError):
            qty = 0
        kind = str(raw.get("kind") or "hardware").lower()
        scope = str(raw.get("scope") or "our_scope").lower()
        basis = str(raw.get("quantity_basis") or "job_total").lower()
        job["hardware_schedule"].append({
            "description": str(raw.get("description") or "").strip(),
            "quantity": qty, "value": raw.get("value") or "",
            "specification": raw.get("specification") or "",
            "kind": kind if kind in {"hardware", "material"} else "hardware",
            "quantity_basis": basis if basis in {"per_door", "job_total"} else "job_total",
            "scope": scope if scope in {"our_scope", "client_scope"} else "our_scope",
        })
    job["source_format"] = Path(filename).suffix.lower().lstrip(".")
    job["extraction_engine"] = "gemini"
    job["total_door_rows"] = len(job["doors"])
    job["total_door_quantity"] = sum(d["quantity"] for d in job["doors"])
    if not job["doors"]:
        job["extraction_warning"] = "Gemini could not confidently identify door rows. Please check the source document and upload again."
    else:
        job["extraction_warning"] = "Gemini extracted the document. Verify every dimension, quantity and hardware line before saving."
    return job


def extract_with_gemini(filename: str, data: bytes) -> dict[str, Any]:
    """Send the uploaded file to Gemini and return the app's editable job shape."""
    api_key = os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY")
    if not api_key:
        raise RuntimeError("GEMINI_API_KEY is not configured in the environment.")
    if not data:
        raise ValueError("Uploaded file is empty.")
    if len(data) > 20 * 1024 * 1024:
        raise ValueError("File is larger than the 20 MB upload limit.")

    from google import genai
    from google.genai import types

    ext = Path(filename).suffix.lower()
    mime_by_ext = {
        ".pdf": "application/pdf", ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg", ".png": "image/png",
        ".webp": "image/webp", ".gif": "image/gif",
        ".bmp": "image/bmp", ".tif": "image/tiff",
        ".tiff": "image/tiff",
    }
    client = genai.Client(api_key=api_key)
    if ext in mime_by_ext:
        content = [
            PROMPT,
            types.Part.from_bytes(data=data, mime_type=mime_by_ext[ext]),
        ]
    else:
        extracted_text = _extract_text(filename, data)
        if not extracted_text.strip():
            raise ValueError("No readable text was found in this document.")
        content = [PROMPT + "\n\nDOCUMENT CONTENT:\n" + extracted_text[:180000]]

    response = client.models.generate_content(
        model=os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite"),
        contents=content,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            temperature=0.1,
        ),
    )
    text = (response.text or "").strip()
    text = re.sub(r"^\x60{3}(?:json)?\s*|\s*\x60{3}$", "", text, flags=re.I)
    try:
        result = json.loads(text)
    except json.JSONDecodeError as exc:
        raise ValueError(f"Gemini returned invalid JSON: {exc}") from exc
    if not isinstance(result, dict):
        raise ValueError("Gemini did not return a job object.")
    return _normalise(result, filename)
