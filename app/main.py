"""FastAPI UI and API for SOW-to-workbook mapping."""

from __future__ import annotations

import os
from pathlib import Path

from dotenv import load_dotenv
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles

from core.ai_provider import provider_blocker, provider_config
from core.job_runner import (
    default_overrides_path,
    default_template_path,
    job_file,
    load_job,
    run_mapping_job,
)

ROOT = Path(__file__).resolve().parent
load_dotenv(ROOT.parent / ".env", override=False)

app = FastAPI(title="SOW Mapper", version="1.0.0")
app.mount("/static", StaticFiles(directory=ROOT / "static"), name="static")


@app.get("/", response_class=HTMLResponse)
def index() -> HTMLResponse:
    return HTMLResponse((ROOT / "static" / "index.html").read_text(encoding="utf-8"))


@app.get("/health")
def health() -> dict[str, object]:
    config = provider_config()
    try:
        baseline = str(default_template_path())
    except FileNotFoundError:
        baseline = None
    return {
        "ok": True,
        "provider": config.provider,
        "model": config.model,
        "provider_configured": provider_blocker(config) is None,
        "default_template": baseline,
        "default_overrides": (
            str(default_overrides_path()) if default_overrides_path() else None
        ),
    }


@app.post("/api/jobs")
async def create_job(
    sow: UploadFile = File(...),
    template: UploadFile | None = File(default=None),
    selections: UploadFile | None = File(default=None),
    overrides: UploadFile | None = File(default=None),
    provider: str | None = Form(default=None),
    model: str | None = Form(default=None),
) -> dict:
    try:
        selections_present = selections is not None and selections.filename
        overrides_present = overrides is not None and overrides.filename
        template_present = template is not None and template.filename
        result = run_mapping_job(
            sow_bytes=await sow.read(),
            sow_name=sow.filename or "sow.docx",
            workbook_bytes=(await template.read()) if template_present else None,
            workbook_name=template.filename if template_present else None,
            selections_bytes=(await selections.read()) if selections_present else None,
            selections_name=selections.filename if selections_present else None,
            overrides_bytes=(await overrides.read()) if overrides_present else None,
            overrides_name=overrides.filename if overrides_present else None,
            provider=provider or os.getenv("AI_PROVIDER"),
            model=model or None,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from None
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from None
    return result


@app.get("/api/jobs/{job_id}")
def get_job(job_id: str) -> dict:
    try:
        return load_job(job_id)
    except FileNotFoundError:
        raise HTTPException(status_code=404, detail="Job not found.") from None
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from None


@app.get("/api/jobs/{job_id}/files/{name}")
def download_job_file(job_id: str, name: str) -> FileResponse:
    try:
        path = job_file(job_id, name)
    except FileNotFoundError:
        raise HTTPException(status_code=404, detail="File not found.") from None
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from None
    return FileResponse(path, filename=name)
