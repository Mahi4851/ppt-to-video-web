"""
FastAPI backend worker for PPT Slide Video Exporter.

Hosts the upload, queue, status polling, individual MP4 streaming/download,
and ZIP archive endpoints. Designed to run on a Windows machine or VM with
Microsoft PowerPoint installed, paired with a frontend hosted on Vercel.
"""

from __future__ import annotations

import os
import queue
import re
import secrets
import shutil
import threading
import time
import uuid
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Optional

from dotenv import load_dotenv
from fastapi import Depends, FastAPI, File, Form, Header, HTTPException, Query, Request, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse

from libreoffice_converter import (
    check_libreoffice_environment,
    export_slides_with_libreoffice,
)
from ppt_converter import (
    ConversionCancelledError,
    SlideExportOptions,
    check_powerpoint_environment,
    export_slides_with_powerpoint,
    sanitize_filename_stem,
)

BACKEND_DIR = Path(__file__).resolve().parent
load_dotenv(BACKEND_DIR / ".env")

CONVERTER_ENGINE = os.getenv("CONVERTER_ENGINE", "auto").strip().lower()
WORKER_API_KEY = os.getenv("WORKER_API_KEY", "").strip()
ALLOWED_ORIGINS_RAW = os.getenv("ALLOWED_ORIGINS", "*").strip()
MAX_FILE_SIZE_MB = int(os.getenv("MAX_FILE_SIZE_MB", "200"))
MAX_FILE_SIZE_BYTES = MAX_FILE_SIZE_MB * 1024 * 1024
JOB_TTL_SECONDS = int(os.getenv("JOB_TTL_SECONDS", "7200"))
HOST = os.getenv("HOST", "0.0.0.0")
PORT = int(os.getenv("PORT", "8000"))
_jobs_dir_raw = Path(os.getenv("JOBS_DIR", "jobs_data"))
JOBS_DIR = (_jobs_dir_raw if _jobs_dir_raw.is_absolute() else BACKEND_DIR / _jobs_dir_raw).resolve()
JOBS_DIR.mkdir(parents=True, exist_ok=True)

ALLOWED_EXTENSIONS = {".pptx", ".ppt"}
ALLOWED_RESOLUTIONS = {720, 1080, 2160}
ALLOWED_FPS = {24, 30, 60}
SAFE_SLIDE_NAME_RE = re.compile(r"^Slide_\d+\.mp4$")
SAFE_JOB_ID_RE = re.compile(r"^[a-f0-9]{12,32}$")

# Shared thread-safe job state & single-threaded COM worker queue
jobs_lock = threading.Lock()
jobs: dict[str, dict] = {}
job_queue: queue.Queue[str] = queue.Queue()
queue_order: list[str] = []
active_job_id: Optional[str] = None
shutdown_event = threading.Event()


def verify_api_key(
    x_api_key: Optional[str] = Header(default=None, alias="X-API-Key"),
    api_key: Optional[str] = Query(default=None),
) -> None:
    """Validate optional WORKER_API_KEY from header or query parameter."""
    if not WORKER_API_KEY:
        return
    provided = x_api_key or api_key or ""
    if not secrets.compare_digest(provided, WORKER_API_KEY):
        raise HTTPException(status_code=401, detail="Invalid or missing worker API key.")


def _validate_job_id(job_id: str) -> None:
    if not SAFE_JOB_ID_RE.match(job_id):
        raise HTTPException(status_code=400, detail="Invalid job ID.")


def _build_auth_query(job_api_key: Optional[str]) -> str:
    if WORKER_API_KEY and job_api_key:
        return f"?api_key={job_api_key}"
    return ""


def _serialize_job(job: dict, request: Optional[Request] = None, include_key: Optional[str] = None) -> dict:
    base_url = ""
    if request:
        proto = request.headers.get("x-forwarded-proto") or request.url.scheme
        host = request.headers.get("x-forwarded-host") or request.headers.get("host") or request.url.netloc
        base_url = f"{proto}://{host}".rstrip("/")
    key_suffix = _build_auth_query(include_key if WORKER_API_KEY else None)
    download_suffix = f"{key_suffix}&download=1" if key_suffix else "?download=1"

    with jobs_lock:
        data = {
            "id": job["id"],
            "filename": job["filename"],
            "deck_name": job["deck_name"],
            "status": job["status"],
            "message": job["message"],
            "total_slides": job["total_slides"],
            "current_slide": job["current_slide"],
            "completed_slides": len(job["slides"]),
            "options": job["options"],
            "created_at": job["created_at"],
            "started_at": job["started_at"],
            "finished_at": job["finished_at"],
            "error": job["error"],
            "zip_ready": job["zip_ready"],
            "zip_filename": job["zip_filename"],
            "zip_size_bytes": job["zip_size_bytes"],
            "slides_raw": [dict(s) for s in job["slides"]],
        }
        try:
            q_pos = queue_order.index(job["id"]) + 1 if job["status"] == "queued" else 0
        except ValueError:
            q_pos = 0

    now = time.time()
    ref_end = data["finished_at"] or now
    elapsed = round(max(0.0, ref_end - (data["started_at"] or data["created_at"])), 1)

    total = data["total_slides"]
    completed = data["completed_slides"]
    if data["status"] == "completed":
        progress = 100
    elif data["status"] == "processing" and total > 0:
        # Blend completed slides + small offset while current slide is exporting
        progress = min(99, int(((completed + 0.25) / total) * 100))
    else:
        progress = 0

    slides_out = []
    for s in data.pop("slides_raw"):
        rel = f"/api/jobs/{data['id']}/slides/{s['filename']}"
        slides_out.append(
            {
                **s,
                "url": f"{base_url}{rel}{key_suffix}",
                "download_url": f"{base_url}{rel}{download_suffix}",
            }
        )

    zip_url = None
    if data["zip_ready"]:
        zip_rel = f"/api/jobs/{data['id']}/zip"
        zip_url = f"{base_url}{zip_rel}{key_suffix}"

    data["slides"] = slides_out
    data["zip_url"] = zip_url
    data["progress_percent"] = progress
    data["queue_position"] = q_pos
    data["elapsed_seconds"] = elapsed
    return data


def resolve_active_engine() -> dict:
    """Select active conversion engine: 'powerpoint' (animations) or 'libreoffice' (cloud static HD)."""
    ppt_env = check_powerpoint_environment()
    lo_env = check_libreoffice_environment()

    if CONVERTER_ENGINE == "powerpoint":
        return {
            **ppt_env,
            "engine": "powerpoint",
            "engine_ready": bool(ppt_env["powerpoint_available"]),
            "animations_supported": True,
        }

    if CONVERTER_ENGINE == "libreoffice":
        return {
            "platform": ppt_env["platform"],
            "is_windows": ppt_env["is_windows"],
            "powerpoint_available": bool(ppt_env["powerpoint_available"]),
            "powerpoint_version": ppt_env["powerpoint_version"],
            "libreoffice_available": bool(lo_env["libreoffice_available"]),
            "engine": "libreoffice",
            "engine_ready": bool(lo_env["libreoffice_available"]),
            "animations_supported": False,
            "detail": lo_env["detail"],
        }

    # Auto mode: prefer native PowerPoint on Windows; fall back to LibreOffice cloud engine
    if ppt_env["powerpoint_available"]:
        return {
            **ppt_env,
            "engine": "powerpoint",
            "engine_ready": True,
            "animations_supported": True,
        }
    if lo_env["libreoffice_available"]:
        return {
            "platform": ppt_env["platform"],
            "is_windows": ppt_env["is_windows"],
            "powerpoint_available": False,
            "powerpoint_version": None,
            "libreoffice_available": True,
            "engine": "libreoffice",
            "engine_ready": True,
            "animations_supported": False,
            "detail": lo_env["detail"],
        }
    return {
        **ppt_env,
        "libreoffice_available": False,
        "engine": "none",
        "engine_ready": False,
        "animations_supported": False,
        "detail": f"{ppt_env['detail']} | {lo_env['detail']}",
    }


def _worker_loop() -> None:
    """Single dedicated background thread to serialize PowerPoint COM jobs."""
    global active_job_id
    while not shutdown_event.is_set():
        try:
            job_id = job_queue.get(timeout=0.5)
        except queue.Empty:
            continue

        with jobs_lock:
            if job_id in queue_order:
                queue_order.remove(job_id)
            job = jobs.get(job_id)
            if not job:
                job_queue.task_done()
                continue
            if job["cancel_requested"]:
                job["status"] = "cancelled"
                job["message"] = "Cancelled before processing started."
                job["finished_at"] = time.time()
                job_queue.task_done()
                continue
            active_job_id = job_id
            job["status"] = "processing"
            job["started_at"] = time.time()
            job["message"] = "Opening presentation in Microsoft PowerPoint..."

        opts_dict = job["options"]
        options = SlideExportOptions(
            min_duration=opts_dict["min_duration"],
            resolution=opts_dict["resolution"],
            fps=opts_dict["fps"],
            quality=opts_dict["quality"],
        )

        def on_start(total_slides: int) -> None:
            with jobs_lock:
                if job_id in jobs:
                    jobs[job_id]["total_slides"] = total_slides
                    jobs[job_id]["message"] = f"Found {total_slides} slide(s). Starting export..."

        def on_slide_progress(slide_idx: int, total_slides: int, message: str) -> None:
            with jobs_lock:
                if job_id in jobs:
                    jobs[job_id]["current_slide"] = slide_idx
                    jobs[job_id]["total_slides"] = total_slides
                    jobs[job_id]["message"] = message

        def on_slide_done(slide_info: dict) -> None:
            with jobs_lock:
                if job_id in jobs:
                    jobs[job_id]["slides"].append(slide_info)
                    done_count = len(jobs[job_id]["slides"])
                    total = jobs[job_id]["total_slides"]
                    jobs[job_id]["message"] = f"Finished Slide {done_count} of {total}."

        def is_cancelled() -> bool:
            with jobs_lock:
                j = jobs.get(job_id)
                return bool(j and j["cancel_requested"])

        try:
            engine_info = resolve_active_engine()
            if engine_info["engine"] == "powerpoint":
                export_slides_with_powerpoint(
                    ppt_file_path=job["input_path"],
                    output_dir=job["output_dir"],
                    zip_output_path=job["zip_path"],
                    options=options,
                    on_start=on_start,
                    on_slide_progress=on_slide_progress,
                    on_slide_done=on_slide_done,
                    is_cancelled=is_cancelled,
                )
            elif engine_info["engine"] == "libreoffice":
                export_slides_with_libreoffice(
                    ppt_file_path=job["input_path"],
                    output_dir=job["output_dir"],
                    zip_output_path=job["zip_path"],
                    options=options,
                    on_start=on_start,
                    on_slide_progress=on_slide_progress,
                    on_slide_done=on_slide_done,
                    is_cancelled=is_cancelled,
                )
            else:
                raise RuntimeError(
                    f"No conversion engine is available on this server: {engine_info['detail']}"
                )
            zip_size = os.path.getsize(job["zip_path"]) if os.path.exists(job["zip_path"]) else 0
            with jobs_lock:
                if job_id in jobs:
                    jobs[job_id]["status"] = "completed"
                    jobs[job_id]["zip_ready"] = zip_size > 0
                    jobs[job_id]["zip_size_bytes"] = zip_size
                    jobs[job_id]["finished_at"] = time.time()
                    count = len(jobs[job_id]["slides"])
                    jobs[job_id]["message"] = f"Done! Exported {count} HD slide video(s)."
        except ConversionCancelledError:
            with jobs_lock:
                if job_id in jobs:
                    jobs[job_id]["status"] = "cancelled"
                    jobs[job_id]["message"] = "Conversion cancelled."
                    jobs[job_id]["finished_at"] = time.time()
        except Exception as exc:
            with jobs_lock:
                if job_id in jobs:
                    jobs[job_id]["status"] = "failed"
                    jobs[job_id]["error"] = str(exc)
                    jobs[job_id]["message"] = f"Conversion failed: {exc}"
                    jobs[job_id]["finished_at"] = time.time()
        finally:
            with jobs_lock:
                active_job_id = None
            job_queue.task_done()


def _cleanup_loop() -> None:
    """Periodically delete expired job directories and entries."""
    while not shutdown_event.wait(300):
        cutoff = time.time() - JOB_TTL_SECONDS
        expired_ids: list[str] = []
        with jobs_lock:
            for jid, job in list(jobs.items()):
                ref_time = job["finished_at"] or job["created_at"]
                if job["status"] in {"completed", "failed", "cancelled"} and ref_time < cutoff:
                    expired_ids.append(jid)
            for jid in expired_ids:
                job = jobs.pop(jid, None)
                if job:
                    shutil.rmtree(job["job_dir"], ignore_errors=True)

        # Also clean orphan folders left on disk from previous restarts
        if JOBS_DIR.exists():
            for child in JOBS_DIR.iterdir():
                if not child.is_dir():
                    continue
                with jobs_lock:
                    if child.name in jobs:
                        continue
                try:
                    if child.stat().st_mtime < cutoff:
                        shutil.rmtree(child, ignore_errors=True)
                except OSError:
                    pass


@asynccontextmanager
async def lifespan(app: FastAPI):
    worker_thread = threading.Thread(target=_worker_loop, name="ppt-com-worker", daemon=True)
    cleanup_thread = threading.Thread(target=_cleanup_loop, name="ppt-job-cleanup", daemon=True)
    worker_thread.start()
    cleanup_thread.start()
    try:
        yield
    finally:
        shutdown_event.set()
        worker_thread.join(timeout=2.0)


app = FastAPI(
    title="PPT Slide Video Exporter Worker",
    description="Windows Microsoft PowerPoint COM worker that converts PPTX slides to HD MP4 videos with animations and transitions preserved.",
    version="1.0.0",
    lifespan=lifespan,
)

origins = ["*"] if ALLOWED_ORIGINS_RAW == "*" else [o.strip() for o in ALLOWED_ORIGINS_RAW.split(",") if o.strip()]
app.add_middleware(
    CORSMiddleware,
    allow_origins=origins,
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.get("/api/health")
def health_check():
    env = resolve_active_engine()
    with jobs_lock:
        q_size = len(queue_order)
        current_active = active_job_id
    return {
        "status": "ok",
        **env,
        "queue_size": q_size,
        "active_job_id": current_active,
        "auth_required": bool(WORKER_API_KEY),
        "max_file_size_mb": MAX_FILE_SIZE_MB,
    }


@app.post("/api/jobs", status_code=202, dependencies=[Depends(verify_api_key)])
async def create_job(
    request: Request,
    file: UploadFile = File(...),
    min_duration: float = Form(10.0),
    resolution: int = Form(1080),
    fps: int = Form(30),
    quality: int = Form(100),
    x_api_key: Optional[str] = Header(default=None, alias="X-API-Key"),
    api_key: Optional[str] = Query(default=None),
):
    original_name = file.filename or "presentation.pptx"
    ext = Path(original_name).suffix.lower()
    if ext not in ALLOWED_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail="Unsupported file type. Please upload a .pptx or .ppt PowerPoint file.",
        )

    if resolution not in ALLOWED_RESOLUTIONS:
        raise HTTPException(status_code=400, detail=f"Resolution must be one of {sorted(ALLOWED_RESOLUTIONS)}.")
    if fps not in ALLOWED_FPS:
        raise HTTPException(status_code=400, detail=f"FPS must be one of {sorted(ALLOWED_FPS)}.")
    if not (1.0 <= min_duration <= 300.0):
        raise HTTPException(status_code=400, detail="Minimum duration must be between 1 and 300 seconds.")
    if not (1 <= quality <= 100):
        raise HTTPException(status_code=400, detail="Quality must be between 1 and 100.")

    job_id = uuid.uuid4().hex[:16]
    safe_stem = sanitize_filename_stem(Path(original_name).stem)
    job_dir = JOBS_DIR / job_id
    input_path = job_dir / f"{safe_stem}{ext}"
    output_dir = job_dir / "videos"
    zip_filename = f"{safe_stem}_videos.zip"
    zip_path = job_dir / zip_filename

    job_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    # Stream upload to disk while enforcing size limit
    bytes_written = 0
    try:
        with open(input_path, "wb") as out_f:
            while True:
                chunk = await file.read(1024 * 1024)
                if not chunk:
                    break
                bytes_written += len(chunk)
                if bytes_written > MAX_FILE_SIZE_BYTES:
                    raise HTTPException(
                        status_code=413,
                        detail=f"File exceeds maximum allowed size of {MAX_FILE_SIZE_MB} MB.",
                    )
                out_f.write(chunk)
    except HTTPException:
        shutil.rmtree(job_dir, ignore_errors=True)
        raise
    except Exception as exc:
        shutil.rmtree(job_dir, ignore_errors=True)
        raise HTTPException(status_code=500, detail=f"Failed to save upload: {exc}")
    finally:
        await file.close()

    if bytes_written == 0:
        shutil.rmtree(job_dir, ignore_errors=True)
        raise HTTPException(status_code=400, detail="Uploaded file is empty.")

    job = {
        "id": job_id,
        "filename": original_name,
        "deck_name": safe_stem,
        "status": "queued",
        "message": "Queued for Microsoft PowerPoint export...",
        "total_slides": 0,
        "current_slide": 0,
        "slides": [],
        "options": {
            "min_duration": round(float(min_duration), 1),
            "resolution": int(resolution),
            "fps": int(fps),
            "quality": int(quality),
        },
        "job_dir": str(job_dir),
        "input_path": str(input_path),
        "output_dir": str(output_dir),
        "zip_path": str(zip_path),
        "zip_filename": zip_filename,
        "zip_ready": False,
        "zip_size_bytes": 0,
        "created_at": time.time(),
        "started_at": None,
        "finished_at": None,
        "error": None,
        "cancel_requested": False,
    }

    with jobs_lock:
        jobs[job_id] = job
        queue_order.append(job_id)

    job_queue.put(job_id)
    used_key = x_api_key or api_key
    return _serialize_job(job, request=request, include_key=used_key)


@app.get("/api/jobs/{job_id}", dependencies=[Depends(verify_api_key)])
def get_job_status(
    job_id: str,
    request: Request,
    x_api_key: Optional[str] = Header(default=None, alias="X-API-Key"),
    api_key: Optional[str] = Query(default=None),
):
    _validate_job_id(job_id)
    with jobs_lock:
        job = jobs.get(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Job not found or expired.")
    used_key = x_api_key or api_key
    return _serialize_job(job, request=request, include_key=used_key)


@app.post("/api/jobs/{job_id}/cancel", dependencies=[Depends(verify_api_key)])
def cancel_job(job_id: str):
    _validate_job_id(job_id)
    with jobs_lock:
        job = jobs.get(job_id)
        if not job:
            raise HTTPException(status_code=404, detail="Job not found.")
        if job["status"] in {"completed", "failed", "cancelled"}:
            return {"status": job["status"], "message": "Job is already finished."}
        job["cancel_requested"] = True
        if job["status"] == "queued":
            job["status"] = "cancelled"
            job["message"] = "Cancelled by user."
            job["finished_at"] = time.time()
            if job_id in queue_order:
                queue_order.remove(job_id)
        else:
            job["message"] = "Cancelling after current PowerPoint step..."
    return {"status": "cancelling", "message": "Cancel requested."}


@app.get("/api/jobs/{job_id}/slides/{filename}", dependencies=[Depends(verify_api_key)])
def get_slide_video(job_id: str, filename: str, download: int = Query(default=0)):
    _validate_job_id(job_id)
    if not SAFE_SLIDE_NAME_RE.match(filename):
        raise HTTPException(status_code=400, detail="Invalid slide video filename.")

    with jobs_lock:
        job = jobs.get(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Job not found or expired.")

    file_path = Path(job["output_dir"]) / filename
    if not file_path.is_file():
        raise HTTPException(status_code=404, detail="Slide video not found.")

    headers = {}
    if download == 1:
        headers["Content-Disposition"] = f'attachment; filename="{filename}"'
    else:
        headers["Content-Disposition"] = f'inline; filename="{filename}"'

    return FileResponse(path=str(file_path), media_type="video/mp4", headers=headers)


@app.get("/api/jobs/{job_id}/zip", dependencies=[Depends(verify_api_key)])
def download_zip(job_id: str):
    _validate_job_id(job_id)
    with jobs_lock:
        job = jobs.get(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Job not found or expired.")
    if not job["zip_ready"] or not os.path.isfile(job["zip_path"]):
        raise HTTPException(status_code=409, detail="ZIP archive is not ready yet.")

    return FileResponse(
        path=job["zip_path"],
        media_type="application/zip",
        filename=job["zip_filename"],
    )


@app.delete("/api/jobs/{job_id}", dependencies=[Depends(verify_api_key)])
def delete_job(job_id: str):
    _validate_job_id(job_id)
    with jobs_lock:
        job = jobs.get(job_id)
        if not job:
            raise HTTPException(status_code=404, detail="Job not found.")
        if job["status"] == "processing":
            raise HTTPException(status_code=409, detail="Cancel the active job before deleting it.")
        jobs.pop(job_id, None)
        if job_id in queue_order:
            queue_order.remove(job_id)

    shutil.rmtree(job["job_dir"], ignore_errors=True)
    return {"deleted": True, "id": job_id}


if __name__ == "__main__":
    import uvicorn

    uvicorn.run("main:app", host=HOST, port=PORT, reload=False)
