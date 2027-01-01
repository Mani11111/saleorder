from fastapi import FastAPI, HTTPException, UploadFile, File
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel, Field
from typing import Optional, List
from pathlib import Path
import json, fitz, zipfile
from .database import init_db, list_jobs, get_job, save_job, delete_job
from .calculations import calculate_job, calculate_hardware_schedule
from .config import load_json, save_json, DEFAULT_RULES, DEFAULT_HARDWARE, OUTPUT_DIR, merge_defaults
from .generators import generate_excel, generate_pdf
from .gemini_parser import extract_with_gemini


app=FastAPI(title="Door Manufacturing Automation API",version="1.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "http://localhost:5173",
        "http://127.0.0.1:5173",
        "https://saleorder.onrender.com",
    ],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# @app.get("/")
# def home():
#     return {
#         "message": "Door Manufacturing Automation API is running!"
#     }

@app.on_event("startup")
def startup(): init_db()

class Door(BaseModel):
    door_no: str = ""
    description: str = ""
    door_type: str = "single_leaf"
    width_mm: float
    height_mm: float
    rebate_mm: float = 125
    opening: str = ""
    quantity: int = Field(gt=0)
    main_leaf_ratio: Optional[float] = None

class Job(BaseModel):
    job_number: str
    client_name: str
    job_date: str = ""
    company_name: str = "DOORWIN TECHNOLOGIES PVT LTD"
    notes: str = ""
    ref_erp: str = ""
    ref_po: str = ""
    ref_quotation: str = ""
    ref_person: str = ""
    job_description: str = ""
    powder_colour: str = ""
    hardware_schedule: Optional[list] = None
    doors: List[Door]

@app.get("/api/health")
def health(): return {"status":"ok"}

@app.get("/api/jobs")
def jobs(q:str=""): return list_jobs(q)

@app.get("/api/jobs/{job_id}")
def job(job_id:int):
    data=get_job(job_id)
    if not data: raise HTTPException(404,"Job not found")
    return data


@app.post("/api/jobs")
def create_job(job: Job):
    data = job.model_dump()

    try:
        jid = save_job(data)

    except ValueError as e:
        raise HTTPException(status_code=409, detail=str(e))

    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Could not save job: {e}"
        )

    return {
        "id": jid,
        "message": "Job order saved successfully"
    }


@app.put("/api/jobs/{job_id}")
def update_job(job_id:int,job:Job):
    if not get_job(job_id): raise HTTPException(404,"Job not found")
    save_job(job.model_dump(),job_id)
    return {"id":job_id,"message":"Job order updated"}

@app.delete("/api/jobs/{job_id}")
def remove_job(job_id:int):
    if not get_job(job_id): raise HTTPException(404,"Job not found")
    delete_job(job_id); return {"message":"Deleted"}

# @app.post("/api/calculate")
# def calculate(job:Job):
#     rows,errors=calculate_job(job.model_dump())
#     return {"rows":rows,"errors":errors,"valid":not errors and len(rows)==len(job.doors)}

# @app.post("/api/extract")
# async def extract_file(file: UploadFile = File(...)):
#     try:
#         content = await file.read()

#         filename = file.filename or "upload.pdf"

#         parsed = extract_with_gemini(filename, content)

#         return parsed

#     except Exception as e:
#         import traceback
#         traceback.print_exc()
#         raise HTTPException(
#             status_code=500,
#             detail=f"Upload failed: {str(e)}"
#         )

@app.get("/api/settings/rules")
def get_rules():
    return merge_defaults(
        DEFAULT_RULES,
        load_json("calculation_rules.json", DEFAULT_RULES)
    )

@app.put("/api/settings/rules")
def update_rules(data:dict):
    save_json("calculation_rules.json",data); return {"message":"Calculation rules saved"}

@app.get("/api/settings/hardware")
def get_hardware(): return load_json("hardware_library.json",DEFAULT_HARDWARE)

@app.put("/api/settings/hardware")
def update_hardware(data:dict):
    save_json("hardware_library.json",data); return {"message":"Hardware library saved"}

# @app.post("/api/preview")
# def preview(job: Job):
#     payload = job.model_dump()
#     rows, errors = calculate_job(payload)
#     from .generators import _hardware_records
#     return {"rows": rows, "errors": errors, "valid": not errors and len(rows) == len(payload.get("doors", [])),
#             "hardware": _hardware_records(payload), "total_doors": sum(int(d.quantity) for d in job.doors)}


@app.post("/api/preview")
def preview(job: Job):
    payload = job.model_dump()

    # Calculate door dimensions and quantities
    rows, errors = calculate_job(payload)

    # Calculate hardware quantities
    calculated_hardware = calculate_hardware_schedule({
    "doors": payload.get("doors", []),
    "hardware_schedule": payload.get("hardware_schedule") or []
})

    payload["hardware_schedule"] = calculated_hardware

    return {
        "rows": rows,
        "errors": errors,
        "valid": not errors and len(rows) == len(payload.get("doors", [])),
        "hardware": calculated_hardware,
        "total_doors": sum(
            int(d.get("quantity") or 0)
            for d in payload.get("doors", [])
        )
    }

    # Calculate hardware quantities
    calculated_hardware = calculate_hardware_schedule(
        payload.get("doors", []),
        payload.get("hardware_schedule") or []
    )

    payload["hardware_schedule"] = calculated_hardware

    return {
        "rows": rows,
        "errors": errors,
        "valid": not errors and len(rows) == len(payload.get("doors", [])),
        "hardware": calculated_hardware,
        "total_doors": sum(
            int(d.get("quantity") or 0)
            for d in payload.get("doors", [])
        )
    }



# @app.post("/api/generate/{job_id}")
# def generate(job_id:int):
#     saved=get_job(job_id)
#     if not saved: raise HTTPException(404,"Job not found")
#     rows,errors=calculate_job(saved["payload"])
#     if errors or len(rows)!=len(saved["payload"]["doors"]): raise HTTPException(422,{"errors":errors})
#     xlsx=generate_excel(saved["payload"],rows)
#     pdf=generate_pdf(saved["payload"],rows)
#     import re
#     safe_number = re.sub(r"[^A-Za-z0-9._-]+", "_", str(saved["payload"].get("job_number", "job_order"))).strip("._") or "job_order"
#     bundle = OUTPUT_DIR / f"{safe_number}_Doorwin_Job_Order.zip"
#     with zipfile.ZipFile(bundle, "w", zipfile.ZIP_DEFLATED) as archive:
#         archive.write(xlsx, arcname=xlsx.name)
#         archive.write(pdf, arcname=pdf.name)
#     return {"excel":f"/api/download/{xlsx.name}","pdf":f"/api/download/{pdf.name}",
#             "download":f"/api/download/{bundle.name}","calculated_rows":rows}


@app.post("/api/generate/{job_id}")
def generate(job_id: int):

    saved = get_job(job_id)

    if not saved:
        raise HTTPException(404, "Job not found")

    payload = saved["payload"]

    rows, errors = calculate_job(payload)

    if errors or len(rows) != len(payload.get("doors", [])):
        raise HTTPException(422, {"errors": errors})

    payload["hardware_schedule"] = calculate_hardware_schedule(payload)

    xlsx = generate_excel(payload, rows)
    pdf = generate_pdf(payload, rows)

    import re

    safe_number = re.sub(
        r"[^A-Za-z0-9._-]+",
        "_",
        str(payload.get("job_number", "job_order"))
    ).strip("._") or "job_order"

    bundle = OUTPUT_DIR / f"{safe_number}_Doorwin_Job_Order.zip"

    with zipfile.ZipFile(bundle, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.write(xlsx, arcname=xlsx.name)
        archive.write(pdf, arcname=pdf.name)

    return {
        "excel": f"/api/download/{xlsx.name}",
        "pdf": f"/api/download/{pdf.name}",
        "download": f"/api/download/{bundle.name}",
        "calculated_rows": rows
    }



@app.get("/api/download/{filename}")
def download(filename:str):
    path=(OUTPUT_DIR/filename).resolve()
    if path.parent!=OUTPUT_DIR.resolve() or not path.exists(): raise HTTPException(404,"File not found")
    return FileResponse(path,filename=path.name)

# @app.post("/api/extract")
# async def extract(file: UploadFile = File(...)):
#     """Read uploaded files as raw bytes and pass filename/content in the parser's expected order."""
#     filename = file.filename or "upload"
#     content = await file.read()

#     parsed = parse_any(
#         content,
#         file.filename or "upload"
#     )

#     try:
#         if not content:
#             raise HTTPException(status_code=400, detail="Uploaded file is empty")

#         # parse_any signature is parse_any(filename, content).
#         # Do not decode PDF/Excel bytes as UTF-8 and do not reverse these arguments.
#         payload = parse_any(filename, content)

#         if not isinstance(payload, dict):
#             raise ValueError("Parser must return a dictionary containing job data")

#         doors = payload.get("doors", [])
#         message = (
#             f"Extracted {len(doors)} door row(s) from {filename}. Review every field before manufacturing."
#             if doors
#             else payload.get(
#                 "extraction_warning",
#                 "File was read, but door rows need manual review."
#             )
#         )
#         return {"filename": filename, "job": payload, "message": message}

#     except HTTPException:
#         raise
#     except Exception as exc:
#         raise HTTPException(
#             status_code=422,
#             detail=f"Could not read {filename}: {exc}"
#         )
#     finally:
#         await file.close()

@app.post("/api/extract")
async def extract_file(file: UploadFile = File(...)):
    filename = file.filename or "upload"
    content = await file.read()

    try:
        if not content:
            raise HTTPException(
                status_code=400,
                detail="Uploaded file is empty"
            )

        # IMPORTANT: filename first, file bytes second
        parsed = extract_with_gemini(filename, content)
        print("UPLOAD FILENAME:", filename)
        print("UPLOAD CONTENT SIZE:", len(content))
        print("PARSER RESULT TYPE:", type(parsed))
        print("PARSER RESULT:", repr(parsed)[:3000])

        if not isinstance(parsed, dict):
            raise ValueError("Parser did not return a valid job dictionary")

        doors = parsed.get("doors", [])

        message = (
            f"Gemini extracted {len(doors)} door row(s) from {filename}."
            if doors
            else parsed.get(
                "extraction_warning",
                "File was read, but door rows need manual review."
            )
        )

        # Frontend expects data.job
        return {
            "filename": filename,
            "job": parsed,
            "message": message
        }

    except HTTPException:
        raise

    except Exception as exc:
        import traceback
        traceback.print_exc()

        raise HTTPException(
            status_code=422,
            detail=f"Could not read {filename}: {str(exc)}"
        )

    finally:
        await file.close()







# ==========================================
# SERVE REACT FRONTEND ON RENDER
# ==========================================

from fastapi.staticfiles import StaticFiles

FRONTEND_DIST = (
    Path(__file__).resolve().parents[2] / "frontend" / "dist"
)

if FRONTEND_DIST.exists():

    @app.get("/")
    async def serve_home():
        return FileResponse(FRONTEND_DIST / "index.html")

    @app.get("/{full_path:path}")
    async def serve_react(full_path: str):

        # Do not redirect unknown API requests to React
        if full_path == "api" or full_path.startswith("api/"):
            raise HTTPException(status_code=404, detail="API endpoint not found")

        requested_file = (FRONTEND_DIST / full_path).resolve()

        # Serve existing frontend files
        if (
            FRONTEND_DIST.resolve() in requested_file.parents
            and requested_file.is_file()
        ):
            return FileResponse(requested_file)

        # React SPA fallback for frontend routes
        return FileResponse(FRONTEND_DIST / "index.html")
