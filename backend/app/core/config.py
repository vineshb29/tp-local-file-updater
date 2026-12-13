# app/core/config.py
from __future__ import annotations

import os
from typing import List, Optional
from urllib.parse import urlparse

from pydantic import AnyHttpUrl, Field, field_validator
from pydantic_settings import BaseSettings

# Optional custom .env loader
try:
    from app.core.env import load_environment
    load_environment()
except Exception:
    pass


class Settings(BaseSettings):
    # ---- CORS / Frontend -----------------------------------------------------
    BACKEND_ALLOWED_ORIGINS: str = os.getenv(
        "BACKEND_ALLOWED_ORIGINS",
        "http://localhost:3000,http://127.0.0.1:3000,"
        "http://localhost:5173,http://127.0.0.1:5173",
    )

    # ---- Azure OpenAI (Router) ----------------------------------------------
    AZURE_OPENAI_ENDPOINT: AnyHttpUrl
    AZURE_OPENAI_API_KEY: str
    AZURE_OPENAI_API_VERSION: str = "2024-12-01-preview"
    AZURE_OPENAI_IMAGE_DEPLOYMENT: Optional[str] = None

    # Deployment **names** in your Azure OpenAI resource (not model names)
    BASE_MODEL: str = "gpt-5.2"
    MODEL_2: Optional[str] = None
    MODEL_3: Optional[str] = None
    ROUTER_DEPLOYMENT: Optional[str] = None  # falls back to BASE_MODEL
    AZURE_OPENAI_EMBED_DEPLOYMENT: str = "text-embedding-3-large"

    # ---- Azure Cognitive Search (used by search_agent) ----------------------
    AZ_SEARCH_ENDPOINT: AnyHttpUrl | None = None
    AZ_SEARCH_API_KEY: Optional[str] = None
    
    # Indexes
    AZ_SEARCH_INDEX: Optional[str] = "your-search-index"
    AZ_SEARCH_INDEX_TAX: Optional[str] = None
    AZ_SEARCH_INDEX_TRADE: Optional[str] = None
    AZ_SEARCH_INDEX_ESG: Optional[str] = None
    AZ_SEARCH_INDEX_PMO: Optional[str] = None
    AZ_SEARCH_INDEX_GENERAL: Optional[str] = None
    AZ_SEARCH_INDEX_REGULATORYLAW: Optional[str] = None
    AZ_SEARCH_INDEX_KNOWLEDGE_HUB: str = "knowledge_hub"

    AZ_SEARCH_SEMANTIC_CONFIG: Optional[str] = None
    AZ_SEARCH_VECTOR_FIELD: str = "contentVector"
    AZ_SEARCH_VECTOR_DIM: int = 3072

    # Local KB Configs
    CLIENT_KB_MAX_ROWS: int = 200
    CLIENT_KB_MAX_CHARS: int = 12000
    KNOWLEDGE_HUB_MAX_UPLOAD_BYTES: int = 25 * 1024 * 1024

    # ---- Azure Cosmos DB (NEW) ----------------------------------------------
    AZURE_COSMOS_ENDPOINT: Optional[AnyHttpUrl] = "https://your-account.documents.azure.com:443/"
    AZURE_COSMOS_KEY: Optional[str] = None # Recommend loading from .env for security
    AZURE_COSMOS_DATABASE_NAME: str = "AppDB"
    AZURE_COSMOS_REGULATION_CONTAINER: str = "Articles"
    AZURE_COSMOS_CHAT_CONTAINER: str = "Chats"
    AZURE_COSMOS_REVIEWER_CONTAINER: str = "ReviewerState"

    # ---- Azure Storage (SAS Token) ------------------------------------------
    AZURE_SAS_TOKEN: Optional[str] = None

    # ---- Voice Live (Realtime) — AI Foundry resource ------------------------
    AZURE_VOICELIVE_API_KEY: Optional[str] = None
    AZURE_VOICELIVE_ENDPOINT: AnyHttpUrl | None = None
    VOICELIVE_MODEL: Optional[str] = None
    VOICELIVE_VOICE: Optional[str] = None

    # ---- TaxJarvis Realtime voice module ------------------------------------
    TAXJARVIS_REALTIME_DEPLOYMENT: str = "gpt-realtime-1.5"
    TAXJARVIS_REALTIME_TARGET_URI: Optional[str] = None
    TAXJARVIS_REALTIME_RESOURCE_URL: AnyHttpUrl | None = None
    TAXJARVIS_REALTIME_API_KEY: Optional[str] = None
    TAXJARVIS_REALTIME_API_VERSION: str = "2024-10-01-preview"
    TAXJARVIS_REALTIME_VOICE: Optional[str] = "verse"

    # ---- Speech (Avatar) — Speech resource ----------------------------------
    SPEECH_KEY: Optional[str] = None
    SPEECH_REGION: Optional[str] = None

    # ---- Avatar defaults -----------------------------------------------------
    AZURE_AVATAR_ID: Optional[str] = None
    AZURE_AVATAR_VOICE: Optional[str] = None
    AZURE_AVATAR_STYLE: Optional[str] = None

    # ---- Chat Mode Configuration ---------------------------------------------
    CHAT_MODE: str = Field(default="instant", description="Chat mode: 'instant' or 'thinking'")
    RAG_REGULATORY_FIRST: bool = Field(
        default=False,
        description="If true, always prioritize regulatory indexes unless client intent is detected.",
    )
    BRAIN_RAG_CORE_ENABLED: bool = Field(
        default=False,
        description="If true, Brain/chat pipeline uses rag_core.retrieve_context with fallback to search_agent.",
    )

    # ---- Web Search & Research API Keys --------------------------------------
    FIRECRAWL_API_KEY: Optional[str] = None
    GOOGLE_API_KEY: Optional[str] = None
    GOOGLE_SEARCH_ENGINE_ID: Optional[str] = None
    BING_SEARCH_API_KEY: Optional[str] = None
    SERPAPI_API_KEY: Optional[str] = None
    HUGGINGFACE_API_KEY: Optional[str] = None
    ANTHROPIC_API_KEY: Optional[str] = None

    class Config:
        env_file = ".env"   # works for local dev; prod should set real env vars
        extra = "ignore"    # Prevents crashes if .env has extra variables

    # -------- convenience properties / validators ----------------------------

    @property
    def allowed_origins_list(self) -> List[str]:
        raw = self.BACKEND_ALLOWED_ORIGINS or "*"
        origins = [item.strip() for item in raw.split(",") if item.strip()]
        return origins or ["*"]

    @property
    def router_deployment(self) -> str:
        return self.ROUTER_DEPLOYMENT or self.BASE_MODEL

    @property
    def azure_openai_base_endpoint(self) -> str:
        raw = str(self.AZURE_OPENAI_ENDPOINT).strip()
        if not raw:
            return raw
        parsed = urlparse(raw)
        if parsed.scheme and parsed.netloc:
            return f"{parsed.scheme}://{parsed.netloc}"
        return raw.rstrip("/")
    
    @property
    def available_models(self) -> List[str]:
        models = [self.BASE_MODEL]
        if self.MODEL_2:
            models.append(self.MODEL_2)
        if self.MODEL_3:
            models.append(self.MODEL_3)
        return models

    @property
    def is_instant_mode(self) -> bool:
        return self.CHAT_MODE.lower() == "instant"

    @property
    def is_thinking_mode(self) -> bool:
        return self.CHAT_MODE.lower() == "thinking"

    @property
    def enable_gatekeeper(self) -> bool:
        return self.is_thinking_mode

    @property
    def enable_search(self) -> bool:
        return True

    @field_validator("AZURE_OPENAI_ENDPOINT", mode="before")
    @classmethod
    def _strip_trailing_slash(cls, v: str):
        if isinstance(v, str):
            return v.rstrip("/")
        return v

    @field_validator("AZ_SEARCH_ENDPOINT", mode="before")
    @classmethod
    def _handle_empty_search_url(cls, v):
        if v == "" or v is None:
            return None
        if isinstance(v, str):
            return v.rstrip("/")
        return v

    @field_validator("AZURE_VOICELIVE_ENDPOINT", "TAXJARVIS_REALTIME_RESOURCE_URL", mode="before")
    @classmethod
    def _handle_empty_voicelive_url(cls, v):
        if v == "" or v is None:
            return None
        if isinstance(v, str):
            return v.rstrip("/")
        return v


settings = Settings()


