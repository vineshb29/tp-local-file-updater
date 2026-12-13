# app/core/env.py
from __future__ import annotations

from pathlib import Path
from typing import Iterable

from dotenv import load_dotenv

_ENV_LOADED = False


def _candidate_paths() -> Iterable[Path]:
    root = Path(__file__).resolve().parents[3]   # project root (…/backend/..)
    api_dir = Path(__file__).resolve().parents[2] # …/backend/app

    potential = [
        root / ".env",
        root / ".env.local",
        api_dir / ".env",
        api_dir / ".env.local",
        api_dir / ".env" / ".env",
        api_dir / ".env" / ".env.local",
    ]
    for path in potential:
        if path.is_file():
            yield path


def load_environment(*, override: bool = False) -> None:
    """Load environment variables from known .env locations once."""
    global _ENV_LOADED
    if _ENV_LOADED and not override:
        return

    loaded_any = False
    for candidate in _candidate_paths():
        load_dotenv(candidate, override=override)
        loaded_any = True

    if not loaded_any:
        load_dotenv(override=override)

    _ENV_LOADED = True
