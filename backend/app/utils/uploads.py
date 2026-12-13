from __future__ import annotations
import tempfile
from pathlib import Path
from typing import IO
from fastapi import UploadFile

async def persist_upload(upload: UploadFile) -> tuple[IO[bytes], str, str]:
    suffix = Path(upload.filename or "").suffix
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
    content = await upload.read()
    tmp.write(content)
    tmp.flush()
    tmp.close()
    handle = open(tmp.name, "rb+")  # noqa: P201
    original_name = upload.filename or Path(tmp.name).name
    setattr(handle, "original_filename", original_name)
    return handle, tmp.name, original_name
