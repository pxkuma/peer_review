#!/usr/bin/env python3
"""
Peer Review Web Server — FastAPI backend.

Endpoints:
  GET  /                 → frontend UI
  POST /review           → start pipeline (upload docx + api_key form field)
  GET  /stream/{job_id}  → SSE log stream
  GET  /download/{job_id}→ download reviewed.docx
  GET  /status/{job_id}  → JSON status
"""

import asyncio
import json
import os
import sys
import uuid
import yaml
from datetime import datetime
from pathlib import Path
from typing import AsyncGenerator

from fastapi import FastAPI, HTTPException, UploadFile, Form
from fastapi.responses import HTMLResponse, StreamingResponse, FileResponse

# ──────────────────────────────────────────────
# Setup
# ──────────────────────────────────────────────

app = FastAPI(title="DocReview AI")

BASE_DIR = Path(__file__).parent          # /app (the bind-mounted repo)
JOBS_DIR = Path("/tmp/peer_review_jobs")
JOBS_DIR.mkdir(parents=True, exist_ok=True)

# job_id → {status, logs, output_path, filename, started_at}
jobs: dict = {}

BASE_CONFIG = {
    "nvidia": {
        "api_key_env": "NVIDIA_API_KEY",
        "base_url": "https://integrate.api.nvidia.com/v1",
        "model": "meta/llama-3.3-70b-instruct",
        "temperature": 0.2,
        "max_tokens": 2048,          # Was 8192 — tuned for speed
    },
    "review": {
        "max_errors_per_paragraph": 5,
        "max_chars_per_chunk": 4500,     # Was 9000 — faster TTFT
        "max_concurrent_chunks": 4,      # Parallel chunk processing
        "timeout_seconds": 90,           # Per-call hard timeout
        "author_name": "Editorial Review",
        "author_initials": "ER",
    },
}


# ──────────────────────────────────────────────
# Routes
# ──────────────────────────────────────────────

@app.get("/", response_class=HTMLResponse)
async def index():
    return HTMLResponse((BASE_DIR / "frontend.html").read_text())


@app.post("/review")
async def start_review(file: UploadFile, api_key: str = Form(...)):
    if not (file.filename or "").lower().endswith(".docx"):
        raise HTTPException(400, "Only .docx files are supported")

    job_id = str(uuid.uuid4())
    job_dir = JOBS_DIR / job_id
    job_dir.mkdir(parents=True)

    # Save upload
    content = await file.read()
    (job_dir / "input.docx").write_bytes(content)

    # Per-job config (paths resolve relative to config file location = job_dir)
    cfg = {
        **BASE_CONFIG,
        "paths": {
            "input_docx": "input.docx",
            "output_docx": "reviewed.docx",
            "errors_json": "errors.json",
        },
    }
    with open(job_dir / "config.yaml", "w") as f:
        yaml.dump(cfg, f)

    jobs[job_id] = {
        "status": "running",
        "logs": [],
        "output_path": None,
        "filename": file.filename,
        "started_at": datetime.now().isoformat(),
    }

    # Fire-and-forget pipeline
    asyncio.create_task(
        run_pipeline(job_id, job_dir, api_key, str(job_dir / "config.yaml"))
    )

    return {"job_id": job_id, "filename": file.filename}


@app.get("/stream/{job_id}")
async def stream_logs(job_id: str):
    if job_id not in jobs:
        raise HTTPException(404, "Job not found")

    async def generate() -> AsyncGenerator[str, None]:
        last_idx = 0
        while True:
            job = jobs.get(job_id, {})
            logs = job.get("logs", [])

            while last_idx < len(logs):
                text = logs[last_idx].replace("\r", "")
                yield f"data: {json.dumps({'text': text})}\n\n"
                last_idx += 1

            status = job.get("status", "running")
            if status == "complete":
                yield f"event: complete\ndata: {{}}\n\n"
                return
            if status == "failed":
                yield f"event: failed\ndata: {{}}\n\n"
                return

            await asyncio.sleep(0.12)

    return StreamingResponse(
        generate(),
        media_type="text/event-stream",
        headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
    )


@app.get("/download/{job_id}")
async def download(job_id: str):
    job = jobs.get(job_id)
    if not job:
        raise HTTPException(404, "Job not found")
    if job["status"] != "complete" or not job["output_path"]:
        raise HTTPException(409, "Review not complete yet")
    out = Path(job["output_path"])
    if not out.exists():
        raise HTTPException(404, "Output file missing")
    stem = Path(job["filename"]).stem
    return FileResponse(str(out), filename=f"{stem} REVIEWED.docx",
                        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document")


@app.get("/status/{job_id}")
async def status(job_id: str):
    job = jobs.get(job_id)
    if not job:
        raise HTTPException(404, "Job not found")
    return {
        "status": job["status"],
        "log_count": len(job["logs"]),
        "output_ready": job["output_path"] is not None,
        "filename": job["filename"],
        "started_at": job["started_at"],
    }


# ──────────────────────────────────────────────
# Pipeline runner
# ──────────────────────────────────────────────

async def run_pipeline(job_id: str, job_dir: Path, api_key: str, config_path: str):
    env = os.environ.copy()
    env["NVIDIA_API_KEY"] = api_key
    env["PYTHONUNBUFFERED"] = "1"
    env["PYTHONPATH"] = str(BASE_DIR)

    def log(msg: str):
        jobs[job_id]["logs"].append(msg)

    async def run_script(script_name: str) -> int:
        proc = await asyncio.create_subprocess_exec(
            sys.executable, "-u", str(BASE_DIR / script_name),
            "--config", config_path,
            stdout=asyncio.subprocess.PIPE,
            stderr=asyncio.subprocess.STDOUT,
            env=env,
            cwd=str(BASE_DIR),
        )
        async for raw in proc.stdout:
            line = raw.decode("utf-8", errors="replace").rstrip()
            if line:
                log(line)
        await proc.wait()
        return proc.returncode

    try:
        log("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━")
        log("  Stage 1 — LLM Error Detection")
        log("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━")
        rc = await run_script("nvidia_review.py")
        if rc != 0:
            log(f"✗ Stage 1 failed (exit {rc})")
            jobs[job_id]["status"] = "failed"
            return
        log("✓ Stage 1 complete")
        log("")

        log("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━")
        log("  Stage 2 — Applying Review to DOCX")
        log("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━")
        rc = await run_script("apply_review.py")
        if rc != 0:
            log(f"✗ Stage 2 failed (exit {rc})")
            jobs[job_id]["status"] = "failed"
            return
        log("✓ Stage 2 complete")

        out = job_dir / "reviewed.docx"
        if out.exists():
            jobs[job_id]["output_path"] = str(out)
            jobs[job_id]["status"] = "complete"
            log("")
            log("✅  Pipeline complete — document is ready for download")
        else:
            log("✗ Output file not found after pipeline")
            jobs[job_id]["status"] = "failed"

    except Exception as exc:
        log(f"✗ Unexpected error: {exc}")
        jobs[job_id]["status"] = "failed"


if __name__ == "__main__":
    import uvicorn
    uvicorn.run("server:app", host="0.0.0.0", port=8000, reload=True)
