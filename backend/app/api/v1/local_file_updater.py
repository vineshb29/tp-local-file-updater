from __future__ import annotations

import os
import tempfile
import zipfile
from pathlib import Path
from typing import Dict, IO

from fastapi import APIRouter, File, HTTPException, UploadFile
from fastapi.responses import FileResponse, JSONResponse
from starlette.background import BackgroundTask

from app.services import local_file_updater as lfu
from app.utils.uploads import persist_upload

router = APIRouter()


def _collect_uploads(
    transcript: UploadFile | None,
    pdf: UploadFile | None,
    excel: UploadFile | None,
    template: UploadFile | None,
) -> tuple[Dict[str, IO[bytes]], list[str], list[IO[bytes]]]:
    uploads: Dict[str, IO[bytes]] = {}
    temp_paths: list[str] = []
    handles: list[IO[bytes]] = []

    async def _store(name: str, upload: UploadFile | None) -> None:
        if not upload:
            return
        handle, path, _ = await persist_upload(upload)
        uploads[name] = handle
        temp_paths.append(path)
        handles.append(handle)

    return uploads, temp_paths, handles, _store


async def _prepare_uploads(**kwargs):
    uploads, temp_paths, handles, store = _collect_uploads(**kwargs)
    await store("transcript", kwargs.get("transcript"))
    await store("pdf", kwargs.get("pdf"))
    await store("excel", kwargs.get("excel"))
    await store("template", kwargs.get("template"))
    return uploads, temp_paths, handles


def _cleanup(handles: list[IO[bytes]], paths: list[str]) -> BackgroundTask:
    def _task():
        for h in handles:
            try:
                h.close()
            except Exception:
                pass
        for p in paths:
            try:
                os.unlink(p)
            except Exception:
                pass

    return BackgroundTask(_task)


def _cleanup_now(handles: list[IO[bytes]], paths: list[str]) -> None:
    _cleanup(handles, paths).func()


def _excel_response(path: str | None) -> FileResponse:
    if not path or not os.path.exists(path):
        raise HTTPException(status_code=500, detail="Excel generation failed.")
    return FileResponse(
        path=path,
        filename="variables_filled.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@router.post("/preview")
async def local_file_preview(
    transcript: UploadFile | None = File(default=None),
    pdf: UploadFile | None = File(default=None),
    excel: UploadFile | None = File(default=None),
    template: UploadFile | None = File(default=None),
) -> JSONResponse:
    """
    Ingest all uploaded documents and return structured variable suggestions.
    The AI analyzes the prior-year Local File (and optional supporting docs)
    and suggests which variables need updating for the new fiscal year.
    """
    uploads, temp_paths, handles = await _prepare_uploads(
        transcript=transcript, pdf=pdf, excel=excel, template=template
    )
    try:
        result = lfu.detect_and_suggest(uploads)
    except Exception as e:
        _cleanup_now(handles, temp_paths)
        raise HTTPException(status_code=500, detail=str(e))

    _cleanup_now(handles, temp_paths)
    return JSONResponse(content=result)


@router.post("/sections")
async def local_file_sections(
    transcript: UploadFile | None = File(default=None),
    pdf: UploadFile | None = File(default=None),
    excel: UploadFile | None = File(default=None),
    template: UploadFile | None = File(default=None),
) -> FileResponse:
    uploads, temp_paths, handles = await _prepare_uploads(
        transcript=transcript, pdf=pdf, excel=excel, template=template
    )
    try:
        _doc, excel_path = lfu.fill_section_values(uploads)
    except Exception:
        _cleanup_now(handles, temp_paths)
        raise

    resp = _excel_response(excel_path)
    resp.background = _cleanup(handles, temp_paths + ([excel_path] if excel_path else []))
    return resp


@router.post("/generate")
async def local_file_generate(
    transcript: UploadFile | None = File(default=None),
    pdf: UploadFile | None = File(default=None),
    excel: UploadFile | None = File(default=None),
    template: UploadFile | None = File(default=None),
) -> FileResponse:
    uploads, temp_paths, handles = await _prepare_uploads(
        transcript=transcript, pdf=pdf, excel=excel, template=template
    )
    try:
        doc_path, excel_path = lfu.generate_document(uploads)
    except ValueError as e:
        print(f"[LFU GENERATE] 422 validation failure: {e}")
        _cleanup_now(handles, temp_paths)
        raise HTTPException(status_code=422, detail=str(e)) from e
    except Exception:
        _cleanup_now(handles, temp_paths)
        raise

    if not doc_path or not os.path.exists(doc_path):
        _cleanup_now(handles, temp_paths + ([excel_path] if excel_path else []))
        raise HTTPException(status_code=500, detail="Local file generation failed.")

    suffix = Path(doc_path).suffix.lower()
    doc_media = (
        "application/vnd.openxmlformats-officedocument.presentationml.presentation"
        if suffix == ".pptx"
        else "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
    if excel_path and os.path.exists(excel_path):
        tmp_zip = tempfile.NamedTemporaryFile(delete=False, suffix=".zip")
        with zipfile.ZipFile(tmp_zip.name, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.write(doc_path, arcname=f"filled{suffix}")
            zf.write(excel_path, arcname="variables_filled.xlsx")
        resp = FileResponse(
            path=tmp_zip.name,
            filename="local-file-updater.zip",
            media_type="application/zip",
        )
        resp.background = _cleanup(handles, temp_paths + [doc_path, excel_path, tmp_zip.name])
        return resp

    resp = FileResponse(
        path=doc_path,
        filename=f"filled{suffix}",
        media_type=doc_media,
    )
    cleanup_paths = temp_paths + [doc_path] + ([excel_path] if excel_path else [])
    resp.background = _cleanup(handles, cleanup_paths)
    return resp
