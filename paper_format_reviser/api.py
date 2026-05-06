from __future__ import annotations

import json
import re
import shutil
import uuid
from pathlib import Path

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel

from . import DEFAULT_PROFILE_ID
from .desktop import detect_desktop_apps, open_docx
from .fixer import apply_basic_fixes
from .paths import DOCUMENTS_DIR, JOBS_DIR
from .preview import build_docx_preview
from .profiles import list_profiles, load_profile
from .validator import ThesisFormatValidator


app = FastAPI(title="Paper Format Reviser", version="0.1.0")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


class ApplyRequest(BaseModel):
    issue_ids: list[str] | None = None


class OpenRequest(BaseModel):
    app_id: str | None = None


def _json_path(job_id: str) -> Path:
    return JOBS_DIR / f"{job_id}.json"


def _document_meta_path(document_id: str) -> Path:
    return DOCUMENTS_DIR / f"{document_id}.json"


def _safe_filename(filename: str) -> str:
    name = Path(filename).name
    name = re.sub(r'[<>:"/\\|?*]+', "_", name)
    return name or "document.docx"


def _load_document_meta(document_id: str) -> dict[str, str]:
    meta_path = _document_meta_path(document_id)
    if meta_path.exists():
        return json.loads(meta_path.read_text(encoding="utf-8"))
    fallback_name = f"{document_id}.docx"
    return {
        "document_id": document_id,
        "storage_name": fallback_name,
        "original_filename": fallback_name,
        "download_filename": fallback_name,
    }


def _save_document_meta(document_id: str, storage_name: str, original_filename: str, download_filename: str | None = None) -> None:
    DOCUMENTS_DIR.mkdir(parents=True, exist_ok=True)
    payload = {
        "document_id": document_id,
        "storage_name": storage_name,
        "original_filename": original_filename,
        "download_filename": download_filename or original_filename,
    }
    _document_meta_path(document_id).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def _document_path(document_id: str) -> Path:
    return DOCUMENTS_DIR / _load_document_meta(document_id)["storage_name"]


def _versioned_filename(original_filename: str, version: int = 1) -> str:
    safe = _safe_filename(original_filename)
    path = Path(safe)
    suffix = path.suffix if path.suffix.lower() == ".docx" else ".docx"
    stem = path.stem if path.suffix else safe
    return f"{stem}_v{version}{suffix}"


@app.get("/health")
def health() -> dict[str, str]:
    return {"status": "ok", "default_profile_id": DEFAULT_PROFILE_ID}


@app.get("/profiles")
def profiles() -> dict[str, object]:
    return {"default_profile_id": DEFAULT_PROFILE_ID, "profiles": list_profiles()}


@app.get("/profiles/{profile_id}")
def profile(profile_id: str) -> dict[str, object]:
    loaded = load_profile(profile_id)
    return {"rules": loaded.rules, "references": loaded.references}


@app.post("/documents")
def upload_document(file: UploadFile = File(...)) -> dict[str, str]:
    if not file.filename or not file.filename.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="Only .docx files are supported.")
    document_id = str(uuid.uuid4())
    original_filename = _safe_filename(file.filename)
    storage_name = f"{document_id}.docx"
    target = DOCUMENTS_DIR / storage_name
    DOCUMENTS_DIR.mkdir(parents=True, exist_ok=True)
    with target.open("wb") as out:
        shutil.copyfileobj(file.file, out)
    _save_document_meta(document_id, storage_name, original_filename)
    return {"document_id": document_id, "filename": original_filename}


@app.post("/jobs/analyze/{document_id}")
def analyze_document(document_id: str, profile_id: str = DEFAULT_PROFILE_ID) -> dict[str, object]:
    path = _document_path(document_id)
    if not path.exists():
        raise HTTPException(status_code=404, detail="Document not found.")
    result = ThesisFormatValidator(load_profile(profile_id)).analyze_path(path)
    job_id = str(uuid.uuid4())
    payload = {"job_id": job_id, "document_id": document_id, "result": result.to_dict()}
    JOBS_DIR.mkdir(parents=True, exist_ok=True)
    _json_path(job_id).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return payload


@app.get("/jobs/{job_id}")
def get_job(job_id: str) -> dict[str, object]:
    path = _json_path(job_id)
    if not path.exists():
        raise HTTPException(status_code=404, detail="Job not found.")
    return json.loads(path.read_text(encoding="utf-8"))


@app.get("/desktop/apps")
def desktop_apps() -> dict[str, object]:
    apps = [app.to_dict() for app in detect_desktop_apps()]
    preferred = next((app["id"] for app in apps if app["available"]), None)
    return {"apps": apps, "preferred_app_id": preferred}


@app.post("/jobs/{job_id}/apply")
def apply_job(job_id: str, request: ApplyRequest) -> dict[str, object]:
    path = _json_path(job_id)
    if not path.exists():
        raise HTTPException(status_code=404, detail="Job not found.")
    payload = json.loads(path.read_text(encoding="utf-8"))
    document_id = payload["document_id"]
    source_meta = _load_document_meta(document_id)
    source = DOCUMENTS_DIR / source_meta["storage_name"]
    revised_id = f"{document_id}-revised"
    revised_filename = _versioned_filename(source_meta["original_filename"], 1)
    target = DOCUMENTS_DIR / revised_filename
    issue_ids = request.issue_ids
    if issue_ids is None:
        issue_ids = [issue["id"] for issue in payload["result"]["issues"] if issue.get("fixable")]
    fix_result = apply_basic_fixes(source, target, issue_ids)
    _save_document_meta(revised_id, revised_filename, source_meta["original_filename"], revised_filename)
    payload["revised_document_id"] = revised_id
    payload["revised_filename"] = revised_filename
    payload["applied_changes"] = fix_result["changes"]
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"document_id": document_id, "revised_document_id": revised_id, "revised_filename": revised_filename, "applied_changes": fix_result["changes"]}


@app.get("/documents/{document_id}/preview")
def preview_document(document_id: str) -> dict[str, object]:
    path = _document_path(document_id)
    if not path.exists():
        raise HTTPException(status_code=404, detail="Document not found.")
    return build_docx_preview(path)


@app.post("/documents/{document_id}/open")
def open_document_desktop(document_id: str, request: OpenRequest | None = None) -> dict[str, object]:
    path = _document_path(document_id)
    if not path.exists():
        raise HTTPException(status_code=404, detail="Document not found.")
    try:
        app_used = open_docx(path, request.app_id if request else None)
    except RuntimeError as exc:
        raise HTTPException(status_code=424, detail=str(exc)) from exc
    return {"opened": True, "document_id": document_id, "app": app_used.to_dict()}


@app.post("/jobs/{job_id}/open-comparison")
def open_job_comparison(job_id: str, request: OpenRequest | None = None) -> dict[str, object]:
    path = _json_path(job_id)
    if not path.exists():
        raise HTTPException(status_code=404, detail="Job not found.")
    payload = json.loads(path.read_text(encoding="utf-8"))
    document_id = payload["document_id"]
    revised_id = payload.get("revised_document_id")
    if not revised_id:
        raise HTTPException(status_code=409, detail="No revised document has been generated for this job.")
    original_path = _document_path(document_id)
    revised_path = _document_path(revised_id)
    if not original_path.exists() or not revised_path.exists():
        raise HTTPException(status_code=404, detail="Original or revised document not found.")
    try:
        first_app = open_docx(original_path, request.app_id if request else None)
        second_app = open_docx(revised_path, request.app_id if request else None)
    except RuntimeError as exc:
        raise HTTPException(status_code=424, detail=str(exc)) from exc
    return {
        "opened": True,
        "document_id": document_id,
        "revised_document_id": revised_id,
        "apps": [first_app.to_dict(), second_app.to_dict()],
    }


@app.get("/documents/{document_id}/download")
def download_document(document_id: str) -> FileResponse:
    meta = _load_document_meta(document_id)
    path = DOCUMENTS_DIR / meta["storage_name"]
    if not path.exists():
        raise HTTPException(status_code=404, detail="Document not found.")
    return FileResponse(path, media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document", filename=meta["download_filename"])
