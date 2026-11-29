# -*- coding: utf-8 -*-
"""
שרת FastAPI שמריץ את מעבד הזמנים.
השרת לא מדבר עם גוגל בכלל: Apps Script שולח אליו את קבצי ה-xlsx,
והשרת מחזיר את הדוחות, ו-Apps Script שומר אותם ב-Drive בשמך.

POST /run            מקבל חודש + קבצים (base64), מתחיל ריצה ברקע ומחזיר job_id
GET  /status/{id}    מחזיר סטטוס: running / done / error (ובסיום גם את הדוחות)
GET  /               בדיקת תקינות

אימות: כותרת Authorization: Bearer <API_SECRET>
משתנה סביבה יחיד: API_SECRET
"""

import base64
import hmac
import os
import threading
import traceback
import uuid
from typing import Dict, Optional, Union

from fastapi import FastAPI, Header, HTTPException
from pydantic import BaseModel

from processor import Config, GoogleSheetsUrls, Month, generate

API_SECRET = os.environ.get("API_SECRET", "").strip()

app = FastAPI(title="Timesheet processor")

jobs: Dict[str, dict] = {}
jobs_lock = threading.Lock()
MAX_JOBS_KEPT = 10

REQUIRED_FILE_IDS = [GoogleSheetsUrls.TIMESHEET, GoogleSheetsUrls.SUPPLIERS, GoogleSheetsUrls.LOCATIONS]


class RunRequest(BaseModel):
    month: Union[int, str]                  # שם הלשונית ('11', '03-2026') או מספר חודש
    files: Dict[str, str]                   # מזהה קובץ גוגל -> תוכן xlsx ב-base64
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


def run_job(job_id: str, month: Month, config: Config, files: Dict[str, str]):
    job = jobs[job_id]
    try:
        def fetch_file(file_id: str) -> bytes:
            if file_id not in files:
                raise KeyError(f"הקובץ {file_id} לא נשלח לשרת")
            return base64.b64decode(files[file_id])

        processor = generate(config, month, fetch_file)
        stats = processor.stats
        job["result"] = {
            "month_short": month.short_name,
            "files": [
                {"name": name, "mime": mime, "data": base64.b64encode(data).decode("ascii")}
                for name, data, mime in processor.outputs
            ],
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

    missing = [fid for fid in REQUIRED_FILE_IDS if fid not in req.files]
    if missing:
        raise HTTPException(status_code=400, detail=f"חסרים קבצים בבקשה: {', '.join(missing)}")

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

    threading.Thread(target=run_job, args=(job_id, month, config, req.files), daemon=True).start()
    return {"job_id": job_id, "status": "running"}


@app.get("/status/{job_id}")
def get_status(job_id: str, authorization: Optional[str] = Header(None)):
    check_auth(authorization)
    job = jobs.get(job_id)
    if job is None:
        raise HTTPException(status_code=404, detail="ריצה לא נמצאה (ייתכן שהשרת הופעל מחדש)")
    return job
