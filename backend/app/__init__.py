from __future__ import annotations

import os
from pathlib import Path

from dotenv import load_dotenv

# Resolve api/.env regardless of working directory
ENV_PATH = Path(__file__).resolve().parent.parent / ".env"

# Minimum variables the api needs to talk to Azure OpenAI
REQUIRED_API_VARS = [
    "AZURE_OPENAI_ENDPOINT",
    "AZURE_OPENAI_API_KEY",
]

loaded_from_file = False
if ENV_PATH.exists():
    loaded_from_file = load_dotenv(ENV_PATH, override=False)
    if loaded_from_file:
        print(f"[dotenv] loaded variables from {ENV_PATH}")
    else:
        print(f"[dotenv] attempted to load {ENV_PATH} but no variables were applied")
else:
    print(f"[dotenv] no .env file at {ENV_PATH}; relying on process environment")

missing = [key for key in REQUIRED_API_VARS if not os.getenv(key)]
if missing:
    joined = ", ".join(missing)
    raise RuntimeError(
        "[dotenv] required api environment variables are missing after load: "
        f"{joined}"
    )

if loaded_from_file:
    print("[dotenv] api environment variables ready (file)")
else:
    print("[dotenv] api environment variables ready (process)")
