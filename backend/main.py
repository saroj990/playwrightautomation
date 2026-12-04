from __future__ import annotations

import os
import subprocess
import sys
import threading
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional

import openpyxl
from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel

ROOT_DIR = Path(__file__).resolve().parent.parent
SCRIPT_PATH = ROOT_DIR / "bhulekh_ror.py"
UPLOAD_DIR = Path(__file__).resolve().parent / "uploads"
UPLOAD_DIR.mkdir(parents=True, exist_ok=True)

# Expected headers matching input.xlsx (Register No. III-A)
EXPECTED_ROW5_HEADERS: Dict[str, str] = {
    "B": "ମୌଜା",
    "C": "ଥାନା ନଂ",
    "D": "ପୁରୁଣା ଖାତା ନଂ",
    "E": "ଖାତା ନମ୍ବର",
    "F": "ଖଜଣା",
    "H": "ସେସ",
}

EXPECTED_ROW6_NUMBERS: Dict[str, int] = {
    "B": 2,
    "C": 3,
    "D": 4,
    "E": 5,
    "F": 6,
    "H": 8,
}

app = FastAPI(title="Bhulekh Automation API", version="1.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "http://localhost:5173",
        "http://127.0.0.1:5173",
    ],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


class RunRequest(BaseModel):
    file_id: str
    headless: bool = True
    skip_success: bool = True
    only_failed: bool = False
    test_mode: bool = False
    fast: bool = False


class JobState:
    def __init__(self) -> None:
        self.lock = threading.Lock()
        self.status: str = "idle"  # idle | running | completed | failed | stopped
        self.file_id: Optional[str] = None
        self.filename: Optional[str] = None
        self.file_path: Optional[Path] = None
        self.command: List[str] = []
        self.logs: List[str] = []
        self.exit_code: Optional[int] = None
        self.started_at: Optional[str] = None
        self.ended_at: Optional[str] = None
        self.process: Optional[subprocess.Popen] = None
        self.uploaded_files: Dict[str, Dict[str, Any]] = {}


job = JobState()


def _norm_text(val: Any) -> str:
    if val is None:
        return ""
    return " ".join(str(val).strip().split())


def inspect_and_validate_excel(file_path: Path, start_row: int = 7) -> Dict[str, Any]:
    errors: List[str] = []
    warnings: List[str] = []

    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
    except Exception as exc:
        return {
            "valid": False,
            "errors": [f"Could not open Excel workbook: {exc}"],
            "warnings": [],
        }

    ws = wb.active
    sheet_name = ws.title

    found_row5: Dict[str, str] = {}
    for col, expected in EXPECTED_ROW5_HEADERS.items():
        actual = _norm_text(ws[f"{col}5"].value)
        found_row5[col] = actual
        if actual != expected:
            errors.append(
                f"Cell {col}5 header mismatch: expected '{expected}', found '{actual or '(empty)'}'"
            )

    for col, expected_num in EXPECTED_ROW6_NUMBERS.items():
        raw = ws[f"{col}6"].value
        try:
            actual_num = int(raw) if raw is not None else None
        except (TypeError, ValueError):
            actual_num = None
        if actual_num != expected_num:
            errors.append(
                f"Cell {col}6 column index mismatch: expected {expected_num}, found '{raw}'"
            )

    total_rows = 0
    success_rows = 0
    failed_rows = 0
    pending_rows = 0

    for row_idx in range(start_row, ws.max_row + 1):
        old_khata = ws[f"D{row_idx}"].value
        if old_khata is None or str(old_khata).strip() == "":
            break
        total_rows += 1
        status_val = _norm_text(ws[f"P{row_idx}"].value)
        if status_val == "Success":
            success_rows += 1
        elif status_val.startswith("Failure"):
            failed_rows += 1
        else:
            pending_rows += 1

    if total_rows == 0:
        errors.append(
            f"No data rows found starting at row {start_row} (column D / old khata is empty)."
        )

    if ws["O6"].value is None:
        warnings.append("Cell O6 ('old owner') is empty — the script will add it automatically.")

    wb.close()

    return {
        "valid": len(errors) == 0,
        "errors": errors,
        "warnings": warnings,
        "sheet_name": sheet_name,
        "headers": found_row5,
        "summary": {
            "total_rows": total_rows,
            "pending_rows": pending_rows,
            "success_rows": success_rows,
            "failed_rows": failed_rows,
        },
    }


def _stream_process(proc: subprocess.Popen) -> None:
    try:
        assert proc.stdout is not None
        for line in proc.stdout:
            text = line.rstrip("\r\n")
            with job.lock:
                job.logs.append(text)
    finally:
        exit_code = proc.wait()
        with job.lock:
            job.exit_code = exit_code
            job.ended_at = datetime.now(timezone.utc).isoformat()
            if job.status != "stopped":
                job.status = "completed" if exit_code == 0 else "failed"
            job.process = None


@app.get("/api/health")
def health() -> Dict[str, str]:
    return {"status": "ok"}


@app.post("/api/bhulekh/upload")
async def upload_excel(file: UploadFile = File(...)) -> Dict[str, Any]:
    if not file.filename or not file.filename.lower().endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="Please upload a valid .xlsx Excel file.")

    file_id = uuid.uuid4().hex[:12]
    safe_name = Path(file.filename).name
    dest_path = UPLOAD_DIR / f"{file_id}_{safe_name}"

    contents = await file.read()
    dest_path.write_bytes(contents)

    result = inspect_and_validate_excel(dest_path)
    if not result["valid"]:
        dest_path.unlink(missing_ok=True)
        raise HTTPException(
            status_code=400,
            detail={
                "message": "Excel header validation failed.",
                "errors": result["errors"],
            },
        )

    with job.lock:
        job.uploaded_files[file_id] = {
            "file_id": file_id,
            "filename": safe_name,
            "path": dest_path,
            "summary": result["summary"],
        }

    return {
        "file_id": file_id,
        "filename": safe_name,
        "valid": True,
        "sheet_name": result["sheet_name"],
        "headers": result["headers"],
        "warnings": result["warnings"],
        "summary": result["summary"],
    }


@app.post("/api/bhulekh/run")
def run_script(req: RunRequest) -> Dict[str, Any]:
    if not SCRIPT_PATH.exists():
        raise HTTPException(status_code=500, detail=f"Script not found at {SCRIPT_PATH}")

    with job.lock:
        if job.status == "running" and job.process is not None:
            raise HTTPException(status_code=409, detail="A Bhulekh job is already running.")

        file_meta = job.uploaded_files.get(req.file_id)
        if not file_meta or not Path(file_meta["path"]).exists():
            raise HTTPException(status_code=404, detail="Uploaded file not found. Please upload again.")

        excel_path: Path = Path(file_meta["path"])
        cmd = [sys.executable, "-u", str(SCRIPT_PATH), "--excel", str(excel_path)]
        if req.headless:
            cmd.append("--headless")
        if req.only_failed:
            cmd.append("--only-failed")
        elif req.skip_success:
            cmd.append("--skip-success")
        else:
            cmd.append("--no-skip-success")
        if req.test_mode:
            cmd.append("--test")
        if req.fast:
            cmd.append("--fast")

        env = os.environ.copy()
        env["PYTHONUNBUFFERED"] = "1"

        proc = subprocess.Popen(
            cmd,
            cwd=str(ROOT_DIR),
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            bufsize=1,
            env=env,
        )

        job.status = "running"
        job.file_id = req.file_id
        job.filename = file_meta["filename"]
        job.file_path = excel_path
        job.command = cmd
        job.logs = [f"Started: {' '.join(cmd)}"]
        job.exit_code = None
        job.started_at = datetime.now(timezone.utc).isoformat()
        job.ended_at = None
        job.process = proc

    thread = threading.Thread(target=_stream_process, args=(proc,), daemon=True)
    thread.start()

    return {
        "status": "running",
        "file_id": req.file_id,
        "filename": file_meta["filename"],
    }


@app.post("/api/bhulekh/stop")
def stop_script() -> Dict[str, Any]:
    with job.lock:
        if job.status != "running" or job.process is None:
            return {"status": job.status, "message": "No running job to stop."}
        job.status = "stopped"
        job.logs.append("Stop requested by user...")
        proc = job.process

    proc.terminate()
    try:
        proc.wait(timeout=5)
    except subprocess.TimeoutExpired:
        proc.kill()

    return {"status": "stopped"}


@app.get("/api/bhulekh/status")
def get_status(since: int = 0) -> Dict[str, Any]:
    with job.lock:
        total_logs = len(job.logs)
        new_logs = job.logs[since:] if since < total_logs else []
        status = job.status
        file_id = job.file_id
        filename = job.filename
        file_path = job.file_path
        exit_code = job.exit_code
        started_at = job.started_at
        ended_at = job.ended_at

    summary = None
    if file_path and file_path.exists() and status in ("completed", "failed", "stopped"):
        info = inspect_and_validate_excel(file_path)
        summary = info.get("summary")

    return {
        "status": status,
        "file_id": file_id,
        "filename": filename,
        "exit_code": exit_code,
        "started_at": started_at,
        "ended_at": ended_at,
        "logs": new_logs,
        "next_index": total_logs,
        "summary": summary,
    }


@app.get("/api/bhulekh/download/{file_id}")
def download_excel(file_id: str) -> FileResponse:
    with job.lock:
        file_meta = job.uploaded_files.get(file_id)

    if not file_meta or not Path(file_meta["path"]).exists():
        raise HTTPException(status_code=404, detail="File not found.")

    return FileResponse(
        path=str(file_meta["path"]),
        filename=f"processed_{file_meta['filename']}",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
