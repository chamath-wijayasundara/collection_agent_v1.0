"""HTTP API used by the Excel add-in (Option B2). It wraps the same pipeline as the CLI.

  GET  /health
  GET  /runs?limit=20               recent runs, newest first (status, as_of_date, analyzer, started_at, counts)
  POST /runs                       multipart: file=<workbook.xlsx>, analyzer=auto|llm|agent|rules, as_of=YYYY-MM-DD
  GET  /runs/{run_id}              status; while running: progress {step, done, total, counts}; when done: summary + records
  GET  /runs/{run_id}/drafts/{doc} draft email (to, subject, body, reviewer notes)
  POST /runs/{run_id}/release      {"reviewer": "...", "decisions": {"INV-...": "APPROVE" | "HOLD"}}
  GET  /runs/{run_id}/files/{name} results.xlsx | final_actions.csv | audit.jsonl

Runs and releases are serialised by one lock (they share the send log). TEST_MODE is always on here.
Each run keeps <runs>/<run_id>/status.json, so its status survives an API restart.
"""
from __future__ import annotations

import json
import logging
import os
import re
import threading
import uuid
from datetime import date, datetime, timezone
from email import message_from_bytes, policy as email_policy
from pathlib import Path

from dotenv import load_dotenv
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel

from .config import Settings
from .pipeline import load_run, run
from .review import release

load_dotenv()
log = logging.getLogger(__name__)

DATA_ROOT = Path(os.getenv("COLLECTIONS_DATA", "outputs/api"))
MAX_UPLOAD = int(os.getenv("COLLECTIONS_MAX_UPLOAD", str(25 * 1024 * 1024)))
ORIGINS = [o.strip() for o in os.getenv("COLLECTIONS_CORS_ORIGINS", "https://localhost:3100").split(",") if o.strip()]
RUN_ID = re.compile(r"^[a-z0-9-]{6,40}$")
DOC_ID = re.compile(r"^[A-Z]{2,4}-[0-9-]{4,20}$")
FILES = {"results.xlsx", "final_actions.csv", "responses.csv", "audit.jsonl"}

app = FastAPI(title="Collections Agent API", version="0.1.0")
app.add_middleware(CORSMiddleware, allow_origins=ORIGINS, allow_methods=["GET", "POST"], allow_headers=["*"])

_lock = threading.Lock()
_status: dict[str, dict] = {}


def settings(**overrides) -> Settings:
    root = Path(os.getenv("COLLECTIONS_DATA", str(DATA_ROOT)))
    inbox = Path(os.getenv("COLLECTIONS_INBOX", "data/mock_inbox.json"))
    return Settings(output_dir=root / "runs", state_dir=root / "state", inbox_path=inbox, test_mode=True, **overrides)


def _run_dir(run_id: str) -> Path:
    if not RUN_ID.match(run_id):
        raise HTTPException(404, "run not found")
    return settings().output_dir / run_id


def _read_status(out: Path) -> dict | None:
    try:
        return json.loads((out / "status.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None


def _write_status(out: Path, **fields) -> None:
    out.mkdir(parents=True, exist_ok=True)
    data = {**(_read_status(out) or {}), **fields}
    tmp = out / "status.json.tmp"
    tmp.write_text(json.dumps(data), encoding="utf-8")
    tmp.replace(out / "status.json")


def _current_status(run_id: str, out: Path) -> dict | None:
    if run_id in _status:
        return _status[run_id]
    saved = _read_status(out)
    if saved and saved.get("status") in {"running", "failed"} and not (out / "run.json").exists():
        if saved["status"] == "running":  # the API restarted mid-run: that run will never finish
            return {"status": "failed", "error": "the API restarted before this run finished"}
        return {"status": "failed", "error": saved.get("error", "run failed")}
    return {"status": "done"} if (out / "run.json").exists() else None


def _execute(run_id: str, upload: Path, analyzer: str, as_of: date | None) -> None:
    out = settings().output_dir / run_id
    try:
        with _lock:
            run(settings(input_path=upload, analyzer=analyzer, as_of=as_of), run_id=run_id,
                progress=lambda p: _status.__setitem__(run_id, {"status": "running", "progress": p}))
        _status[run_id] = {"status": "done"}
        _write_status(out, status="done")
    except Exception as exc:  # noqa: BLE001 - surfaced to the pane, never a 500
        log.exception("run %s failed", run_id)
        _status[run_id] = {"status": "failed", "error": f"{type(exc).__name__}: {exc}"[:500]}
        _write_status(out, **_status[run_id])


@app.get("/health")
def health() -> dict:
    return {"status": "ok", "version": app.version, "test_mode": True,
            "llm_configured": bool(os.getenv("OPENAI_API_KEY"))}


@app.get("/runs")
def list_runs(limit: int = 20) -> dict:
    limit = max(1, min(int(limit), 100))
    root = settings().output_dir
    candidates = []  # cheap pass: status.json and file times only; run.json (with every record) is read later
    for out in (p for p in root.glob("*") if p.is_dir() and RUN_ID.match(p.name)) if root.exists() else []:
        status = _current_status(out.name, out)
        if status is None:
            continue
        saved = _read_status(out) or {}
        run_json = out / "run.json"
        started = saved.get("started_at") or (datetime.fromtimestamp(run_json.stat().st_mtime, timezone.utc)
                                              .isoformat(timespec="seconds") if run_json.exists() else None)
        candidates.append((started or "", out, saved, status))
    candidates.sort(key=lambda c: c[0], reverse=True)
    rows = []
    for started, out, saved, status in candidates[:limit]:
        summary = {}
        if (out / "run.json").exists():
            try:
                summary = load_run(out).get("summary", {})
            except (OSError, ValueError):
                summary = {}
        row = {"run_id": out.name, "status": status["status"],
               "as_of_date": summary.get("as_of_date") or saved.get("as_of"),
               "analyzer": summary.get("analyzer") or saved.get("analyzer"), "started_at": started or None,
               "action_sent": summary.get("action_sent"), "action_drafted": summary.get("action_drafted"),
               "action_failed": summary.get("action_failed")}
        if status.get("error"):
            row["error"] = status["error"]
        rows.append(row)
    return {"runs": rows}


@app.post("/runs", status_code=202)
async def create_run(file: UploadFile = File(...), analyzer: str = Form("auto"), as_of: str | None = Form(None)) -> dict:
    if analyzer not in {"auto", "llm", "agent", "rules"}:
        raise HTTPException(422, "analyzer must be auto, llm, agent or rules")
    try:
        as_of_date = date.fromisoformat(as_of) if as_of else None
    except ValueError:
        raise HTTPException(422, "as_of must be YYYY-MM-DD") from None
    data = await file.read(MAX_UPLOAD + 1)
    if len(data) > MAX_UPLOAD:
        raise HTTPException(413, "workbook too large")
    if not data.startswith(b"PK"):
        raise HTTPException(415, "upload an .xlsx workbook")
    run_id = f"{date.today():%Y%m%d}-{uuid.uuid4().hex[:8]}"
    upload = settings().output_dir.parent / "uploads" / f"{run_id}.xlsx"
    upload.parent.mkdir(parents=True, exist_ok=True)
    upload.write_bytes(data)
    _status[run_id] = {"status": "running"}
    _write_status(settings().output_dir / run_id, status="running", analyzer=analyzer, as_of=as_of,
                  started_at=datetime.now(timezone.utc).isoformat(timespec="seconds"))
    threading.Thread(target=_execute, args=(run_id, upload, analyzer, as_of_date), daemon=True).start()
    return {"run_id": run_id, "status": "running"}


@app.get("/runs/{run_id}")
def get_run(run_id: str) -> dict:
    out = _run_dir(run_id)
    status = _current_status(run_id, out)
    if status is None:
        raise HTTPException(404, "run not found")
    if status["status"] != "done":
        return {"run_id": run_id, **status}
    state = load_run(out)
    return {"run_id": run_id, "status": "done", **state}


@app.get("/runs/{run_id}/drafts/{doc}")
def get_draft(run_id: str, doc: str) -> dict:
    out = _run_dir(run_id)
    if not DOC_ID.match(doc):
        raise HTTPException(404, "draft not found")
    matches = sorted((out / "outbox" / "drafts").glob(f"{doc}_*.eml"))
    if not matches:
        raise HTTPException(404, "draft not found")
    msg = message_from_bytes(matches[0].read_bytes(), policy=email_policy.default)
    notes = [str(v) for k, v in msg.items() if k.lower().startswith("x-review-note")]
    return {"document_number": doc, "to": str(msg["To"]), "subject": str(msg["Subject"]),
            "body": msg.get_content(), "review_notes": notes}


class ReleaseRequest(BaseModel):
    reviewer: str
    decisions: dict[str, str]


@app.post("/runs/{run_id}/release")
def release_run(run_id: str, body: ReleaseRequest) -> dict:
    out = _run_dir(run_id)
    if not (out / "run.json").exists():
        raise HTTPException(409, "run is not finished")
    if not body.reviewer.strip():
        raise HTTPException(422, "reviewer is required")
    if len(body.decisions) > 5000:
        raise HTTPException(413, "too many decisions")
    with _lock:
        return release(out, body.decisions, body.reviewer, settings())


@app.get("/runs/{run_id}/files/{name}")
def get_file(run_id: str, name: str):
    out = _run_dir(run_id)
    if name not in FILES or not (out / name).exists():
        raise HTTPException(404, "file not found")
    return FileResponse(out / name, filename=name)


def main() -> None:
    import uvicorn

    uvicorn.run("collections_agent.api:app", host="127.0.0.1", port=int(os.getenv("PORT", "8000")))
