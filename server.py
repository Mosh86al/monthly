# -*- coding: utf-8 -*-
"""
שרת FastAPI שמריץ את מעבד הזמנים ושומר את הדוחות ב-Google Drive.

POST /run            מתחיל ריצה ברקע ומחזיר job_id
GET  /status/{id}    מחזיר סטטוס: running / done / error
GET  /               בדיקת תקינות

אימות: כותרת Authorization: Bearer <API_SECRET>
משתני סביבה: GOOGLE_CLIENT_ID, GOOGLE_CLIENT_SECRET, GOOGLE_REFRESH_TOKEN,
             API_SECRET, OUTPUT_FOLDER_ID
"""

import hmac
import os
import threading
import traceback
import uuid
from typing import Dict, Optional, Union

from fastapi import FastAPI, Header, HTTPException
from pydantic import BaseModel

import google_drive as gd
from processor import Config, Month, generate, now_il

API_SECRET = os.environ.get("API_SECRET", "").strip()
OUTPUT_FOLDER_ID = os.environ.get("OUTPUT_FOLDER_ID", "1IZSw9tZiTW1ZdObBqDmrLfII-_O_z9ak")

app = FastAPI(title="Timesheet processor")

jobs: Dict[str, dict] = {}
jobs_lock = threading.Lock()
MAX_JOBS_KEPT = 20


class RunRequest(BaseModel):
    month: Union[int, str]                  # שם הלשונית ('11', '03-2026') או מספר חודש
    all_month: Optional[int] = None
    start_day: Optional[Union[int, str]] = None
    delta_days: Optional[int] = None
    ignore_days: Optional[int] = None


def check_auth(authorization: Optional[str]):
    if not API_SECRET:
        raise HTTPException(status_code=500, detail="API_SECRET לא הוגדר בשרת")
    received = (authorization or "").strip()
    expected = f"Bearer {API_SECRET}"
    if not hmac.compare_digest(received.encode(), expected.encode()):
        # לוג אבחון בלבד: אורכים ולא הסוד עצמו
        print(f"AUTH FAIL: header_present={bool(authorization)}, "
              f"received_len={len(received)}, expected_len={len(expected)}", flush=True)
        raise HTTPException(status_code=401, detail="לא מורשה")


def run_job(job_id: str, month: Month, config: Config):
    job = jobs[job_id]
    try:
        service = gd.get_service()
        processor = generate(config, month, lambda file_id: gd.download_as_xlsx(service, file_id))

        month_folder = gd.ensure_folder(service, month.short_name, OUTPUT_FOLDER_ID)
        day_folder = gd.ensure_folder(service, now_il().strftime("%Y_%m_%d"), month_folder)

        files = []
        for name, data, mime in processor.outputs:
            uploaded = gd.upload_bytes(service, name, data, mime, day_folder)
            files.append({"name": name, "url": uploaded.get("webViewLink")})

        stats = processor.stats
        job["result"] = {
            "folder_url": f"https://drive.google.com/drive/folders/{day_folder}",
            "files": files,
            "stats": {
                "total": stats.total_entries_processed,
                "success": stats.successful_entries,
                "failed": len(stats.failed_entries),
                "parsing_errors": len(stats.parsing_errors),
                "missing_data": len(stats.missing_data),
            },
        }
        job["status"] = "done"
    except Exception as e:
        traceback.print_exc()
        job["error"] = f"{type(e).__name__}: {e}"
        job["status"] = "error"


@app.get("/")
def health():
    return {"ok": True}


@app.post("/run")
def start_run(req: RunRequest, authorization: Optional[str] = Header(None)):
    check_auth(authorization)

    try:
        month = Month.resolve(req.month)
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))

    config = Config()
    if req.all_month is not None:
        config.all_month = req.all_month
    if req.start_day is not None:
        config.start_day = str(req.start_day)
    if req.delta_days is not None:
        config.delta_days = req.delta_days
    if req.ignore_days is not None:
        config.ignore_days = req.ignore_days

    with jobs_lock:
        # ריצה אחת בכל רגע: לחיצה כפולה מחזירה את הריצה הקיימת
        for existing_id, existing in jobs.items():
            if existing["status"] == "running":
                return {"job_id": existing_id, "status": "running", "already_running": True}

        job_id = uuid.uuid4().hex
        jobs[job_id] = {"status": "running", "month": month.short_name}
        while len(jobs) > MAX_JOBS_KEPT:
            jobs.pop(next(iter(jobs)))

    threading.Thread(target=run_job, args=(job_id, month, config), daemon=True).start()
    return {"job_id": job_id, "status": "running"}


@app.get("/status/{job_id}")
def get_status(job_id: str, authorization: Optional[str] = Header(None)):
    check_auth(authorization)
    job = jobs.get(job_id)
    if job is None:
        raise HTTPException(status_code=404, detail="ריצה לא נמצאה (ייתכן שהשרת הופעל מחדש)")
    return job
