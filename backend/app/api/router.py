# backend/app/api/router.py

from fastapi import APIRouter

from app.api.v1 import (
    health,
    classify,
    pipeline,
    chat,
    chat_stream,
    chat_history,
    agentic_planner,
    agentic_executer,
    agentic_generator,
    agentic_finalize,
    agentic_html_renderer,
    ppt_download,
    export_pdf,
    knowledge_base,
    transfer_pricing,
    local_file_updater,
    models,
    prompt_library,
)
from app.ppt import generate as ppt_generate

from app.tax_velocity.api import (
    tax_memo,
    knowledge_hub,
    reviewer,
    taxjarvis,
)

# 1. Product: Tax Velocity Router
tax_velocity_router = APIRouter()
tax_velocity_router.include_router(chat.router, prefix="/chat", tags=["chat"])
tax_velocity_router.include_router(chat_stream.router, prefix="/chat", tags=["chat-stream"])
tax_velocity_router.include_router(chat_history.router, tags=["chat-history"])

# New PowerPoint agent pipeline
tax_velocity_router.include_router(agentic_planner.router, prefix="/agent", tags=["powerpoint"])
tax_velocity_router.include_router(agentic_executer.router, prefix="/agent/agentic/execute", tags=["powerpoint"])
tax_velocity_router.include_router(agentic_finalize.router, prefix="/agent/agentic/finalize", tags=["powerpoint"])
tax_velocity_router.include_router(agentic_html_renderer.router, prefix="/agent/agentic/render", tags=["powerpoint"])
tax_velocity_router.include_router(agentic_generator.router, prefix="/agent/agentic/generate", tags=["powerpoint"])

tax_velocity_router.include_router(ppt_download.router, prefix="/ppt", tags=["powerpoint"])
tax_velocity_router.include_router(tax_memo.router, prefix="/tax-memo", tags=["tax-memo"])
tax_velocity_router.include_router(export_pdf.router, tags=["export"])
tax_velocity_router.include_router(knowledge_base.router, prefix="/knowledge", tags=["knowledge-base"])
tax_velocity_router.include_router(knowledge_hub.router, prefix="/knowledge-hub", tags=["knowledge-hub"])
tax_velocity_router.include_router(taxjarvis.router, prefix="/taxjarvis", tags=["taxjarvis"])
tax_velocity_router.include_router(reviewer.router, tags=["reviewer"])

# 2. Legacy / Shared Router
api_router = APIRouter()
api_router.include_router(health.router, prefix="/health", tags=["health"])
api_router.include_router(classify.router, prefix="/classify", tags=["classify"])
api_router.include_router(pipeline.router, prefix="/pipeline", tags=["pipeline"])
api_router.include_router(transfer_pricing.router, prefix="/transfer-pricing", tags=["transfer-pricing"])
api_router.include_router(local_file_updater.router, prefix="/local-file-updater", tags=["local-file-updater"])
api_router.include_router(models.router, prefix="/models", tags=["models"])
api_router.include_router(ppt_generate.router, prefix="/v1/ppt", tags=["ppt-generate"])
# Legacy alias: frontend calls POST /agentic_executor/ directly
api_router.include_router(agentic_executer.router, prefix="/agentic_executor", tags=["powerpoint"])
# Legacy alias: frontend calls POST /agentic_generator/ directly
api_router.include_router(agentic_generator.router, prefix="/agentic_generator", tags=["powerpoint"])
api_router.include_router(prompt_library.router)

# Include the TaxVelocity router into the legacy API router to maintain current frontend paths.
api_router.include_router(tax_velocity_router)
