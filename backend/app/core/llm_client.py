# app/core/llm_client.py
from __future__ import annotations

import base64
from contextvars import ContextVar

from dataclasses import dataclass

import httpx
import logging
import time
from typing import Any, AsyncGenerator, Optional
from urllib.parse import urlparse

from openai import AsyncAzureOpenAI, AzureOpenAI
from tenacity import retry, stop_after_attempt, wait_exponential, RetryError, retry_if_not_exception_type

from app.core.config import settings

class NonRetryableLLMError(RuntimeError):
    """Exception raised when an LLM call fails with a non-retryable error (e.g. 400 Bad Request)."""
    pass


@dataclass
class _ModelCapabilities:
    use_max_completion_tokens: bool = False
    allow_response_format: bool = True
    allow_reasoning_effort: bool = False


_CAPABILITIES_CACHE: dict[str, _ModelCapabilities] = {}


def _is_non_retryable(exc: BaseException) -> bool:
    import openai
    curr = exc
    seen = set()
    while curr:
        curr_id = id(curr)
        if curr_id in seen:
            break
        seen.add(curr_id)
        if hasattr(curr, "status_code"):
            sc = getattr(curr, "status_code")
            if isinstance(sc, int) and sc in (400, 401, 403, 422):
                return True
        if isinstance(curr, openai.APIStatusError) and curr.status_code in (400, 401, 403, 422):
            return True
        if isinstance(curr, (openai.BadRequestError, openai.AuthenticationError, openai.PermissionDeniedError)):
            return True
        if isinstance(curr, httpx.HTTPStatusError) and curr.response is not None:
            if curr.response.status_code in (400, 401, 403, 422):
                return True
        curr = curr.__cause__ or curr.__context__
    return False


def _probe_model_capabilities(deployment: str) -> _ModelCapabilities:
    """Determine capabilities of a model deployment using a fast probe or fallback heuristic."""
    if deployment in _CAPABILITIES_CACHE:
        return _CAPABILITIES_CACHE[deployment]

    deployment_lower = deployment.lower()
    is_reasoning = "o1" in deployment_lower or "o3" in deployment_lower

    caps = _ModelCapabilities(
        use_max_completion_tokens=is_reasoning,
        allow_response_format=not is_reasoning,
        allow_reasoning_effort=is_reasoning
    )

    if is_reasoning:
        _CAPABILITIES_CACHE[deployment] = caps
        return caps

    # Zero-token probe call to check parameter support dynamically
    try:
        client = _ensure_client()
        client.chat.completions.create(
            model=deployment,
            messages=[{"role": "user", "content": "ping"}],
            max_tokens=1,
            temperature=0.0,
            response_format={"type": "json_object"}
        )
        caps.allow_response_format = True
    except Exception as e:
        err_str = str(e).lower()
        if "max_tokens" in err_str and "not supported" in err_str:
            caps.use_max_completion_tokens = True
        if "response_format" in err_str or "json_object" in err_str:
            caps.allow_response_format = False
        if "temperature" in err_str:
            caps.use_max_completion_tokens = True
            caps.allow_reasoning_effort = True
            caps.allow_response_format = False

    _CAPABILITIES_CACHE[deployment] = caps
    return caps


_CONNECT_TIMEOUT_SECONDS = 10.0
_READ_TIMEOUT_SECONDS = 120.0
_WRITE_TIMEOUT_SECONDS = 10.0
_OPENAI_MAX_RETRIES = 2

# Increased timeout for long-running memo generation (2 minutes read timeout)
_httpx = httpx.Client(
    timeout=httpx.Timeout(
        _READ_TIMEOUT_SECONDS,
        connect=_CONNECT_TIMEOUT_SECONDS,
        read=_READ_TIMEOUT_SECONDS,
        write=_WRITE_TIMEOUT_SECONDS,
    )
)
_async_httpx = httpx.AsyncClient(
    timeout=httpx.Timeout(
        _READ_TIMEOUT_SECONDS,
        connect=_CONNECT_TIMEOUT_SECONDS,
        read=_READ_TIMEOUT_SECONDS,
        write=_WRITE_TIMEOUT_SECONDS,
    )
)


_LAST_CHAT_USAGE: ContextVar[dict[str, Any] | None] = ContextVar("_LAST_CHAT_USAGE", default=None)
_RETRY_COUNTER: ContextVar[int] = ContextVar("_RETRY_COUNTER", default=0)

_client: Optional[AzureOpenAI] = None
_async_client: Optional[AsyncAzureOpenAI] = None
logger = logging.getLogger(__name__)

_EMBED_TEXT_CACHE_MAX = 1024
_EMBED_TEXT_CACHE: dict[tuple[str, str], list[float]] = {}


def _ensure_client() -> AzureOpenAI:
    global _client
    if _client is not None:
        return _client

    endpoint = settings.azure_openai_base_endpoint
    endpoint_lc = endpoint.lower()
    if not endpoint_lc.startswith("https://") or ".openai.azure.com" not in endpoint_lc:
        raise RuntimeError(
            "AZURE_OPENAI_ENDPOINT looks wrong or is unset. "
            "Expected format 'https://<resource>.openai.azure.com'."
        )

    _client = AzureOpenAI(
        api_version=settings.AZURE_OPENAI_API_VERSION,
        azure_endpoint=endpoint,
        api_key=settings.AZURE_OPENAI_API_KEY,
        http_client=_httpx,
        max_retries=_OPENAI_MAX_RETRIES,
    )
    return _client


def _ensure_async_client() -> AsyncAzureOpenAI:
    global _async_client
    if _async_client is not None:
        return _async_client

    endpoint = settings.azure_openai_base_endpoint
    endpoint_lc = endpoint.lower()
    if not endpoint_lc.startswith("https://") or ".openai.azure.com" not in endpoint_lc:
        raise RuntimeError(
            "AZURE_OPENAI_ENDPOINT looks wrong or is unset. "
            "Expected format 'https://<resource>.openai.azure.com'."
        )

    _async_client = AsyncAzureOpenAI(
        api_version=settings.AZURE_OPENAI_API_VERSION,
        azure_endpoint=endpoint,
        api_key=settings.AZURE_OPENAI_API_KEY,
        http_client=_async_httpx,
        max_retries=_OPENAI_MAX_RETRIES,
    )
    return _async_client


def _root_cause(exc: BaseException) -> BaseException:
    current: BaseException = exc
    seen: set[int] = set()
    while True:
        current_id = id(current)
        if current_id in seen:
            break
        seen.add(current_id)
        if isinstance(current, RetryError):
            try:
                last_exc = current.last_attempt.exception()
            except Exception:
                last_exc = None
            if last_exc is not None:
                current = last_exc
                continue
        next_exc = current.__cause__ or current.__context__
        if next_exc is None:
            break
        current = next_exc
    return current


def llm_runtime_config(model: str | None = None) -> dict[str, Any]:
    parsed = urlparse(settings.azure_openai_base_endpoint or "")
    return {
        "endpoint": settings.azure_openai_base_endpoint,
        "endpoint_host": parsed.netloc,
        "api_version": settings.AZURE_OPENAI_API_VERSION,
        "model": model or settings.BASE_MODEL,
        "base_model": settings.BASE_MODEL,
        "router_deployment": settings.router_deployment,
        "connect_timeout_seconds": _CONNECT_TIMEOUT_SECONDS,
        "read_timeout_seconds": _READ_TIMEOUT_SECONDS,
        "write_timeout_seconds": _WRITE_TIMEOUT_SECONDS,
        "openai_max_retries": _OPENAI_MAX_RETRIES,
        "tenacity_attempts": 3,
    }


def _deployment_for_purpose(purpose: str | None, model: str | None = None) -> str:
    if model:
        return model

    normalized = (purpose or "answer").strip().lower()
    if normalized == "router":
        return settings.ROUTER_DEPLOYMENT or settings.BASE_MODEL
    if normalized == "fast_json":
        return settings.ROUTER_DEPLOYMENT or settings.BASE_MODEL
    if normalized == "long_generation":
        return settings.MODEL_3 or settings.MODEL_2 or settings.BASE_MODEL
    if normalized == "vision":
        return settings.MODEL_3 or settings.MODEL_2 or settings.BASE_MODEL
    if normalized == "embedding":
        return settings.AZURE_OPENAI_EMBED_DEPLOYMENT
    return settings.BASE_MODEL


def _usage_dict(response: Any) -> dict[str, Any] | None:
    usage = getattr(response, "usage", None)
    if not usage:
        return None
    if hasattr(usage, "model_dump"):
        try:
            return usage.model_dump()
        except Exception:
            return None
    output: dict[str, Any] = {}
    for key in ("prompt_tokens", "completion_tokens", "total_tokens"):
        value = getattr(usage, key, None)
        if value is not None:
            output[key] = value
    return output or None


def _log_llm_call(
    *,
    operation: str,
    purpose: str,
    deployment: str,
    started: float,
    success: bool,
    cache_hit: bool | None = None,
    response: Any = None,
    error: BaseException | None = None,
    embedding_item_count: int | None = None,
    embedding_unique_count: int | None = None,
    embedding_duplicate_count: int | None = None,
    embedding_cache_hits: int | None = None,
    retry_count: int | None = None,
) -> None:
    payload: dict[str, Any] = {
        "operation": operation,
        "purpose": purpose,
        "deployment": deployment,
        "latency_ms": round((time.perf_counter() - started) * 1000, 1),
        "success": success,
    }
    if cache_hit is not None:
        payload["cache_hit"] = cache_hit
    if embedding_item_count is not None:
        payload["embedding_item_count"] = embedding_item_count
    if embedding_unique_count is not None:
        payload["embedding_unique_count"] = embedding_unique_count
    if embedding_duplicate_count is not None:
        payload["embedding_duplicate_count"] = embedding_duplicate_count
    if embedding_cache_hits is not None:
        payload["embedding_cache_hits"] = embedding_cache_hits
    if retry_count is not None:
        payload["retry_count"] = retry_count
    if response:
        usage = response if isinstance(response, dict) else _usage_dict(response)
        if usage:
            payload["usage"] = usage
    if error:
        payload["error_class"] = type(error).__name__
    logger.info("llm_client_call %s", payload)


def _embedding_cache_get(model: str, text: str) -> list[float] | None:
    vector = _EMBED_TEXT_CACHE.get((model, text))
    return list(vector) if vector is not None else None


def _embedding_cache_set(model: str, text: str, vector: list[float]) -> None:
    _EMBED_TEXT_CACHE[(model, text)] = list(vector)
    if len(_EMBED_TEXT_CACHE) > _EMBED_TEXT_CACHE_MAX:
        _EMBED_TEXT_CACHE.pop(next(iter(_EMBED_TEXT_CACHE)))


def clear_embedding_cache() -> None:
    _EMBED_TEXT_CACHE.clear()


def _build_messages(
    system: str,
    user: str,
    history: list[dict[str, str]] | None = None,
) -> list[dict[str, str]]:
    messages: list[dict[str, str]] = []
    if system:
        messages.append({"role": "system", "content": system})
    if history:
        messages.extend(history)
    messages.append({"role": "user", "content": user})
    return messages


def diagnostics() -> str:
    config = llm_runtime_config()
    return (
        f"endpoint_host={config.get('endpoint_host') or 'unset'}, "
        f"api_version={config.get('api_version')}, "
        f"base_model={config.get('base_model')}"
    )


def healthcheck(model: str | None = None) -> dict[str, Any]:
    use_model = model or settings.BASE_MODEL
    started = time.perf_counter()
    try:
        content = chat(
            system="Return exactly the word ok.",
            user="Reply with ok.",
            model=use_model,
            temperature=0.0,
            max_tokens=8,
        )
        return {
            "ok": True,
            "model": use_model,
            "latency_ms": round((time.perf_counter() - started) * 1000, 1),
            "content": (content or "").strip()[:80],
            **llm_runtime_config(use_model),
        }
    except Exception as exc:
        root = _root_cause(exc)
        return {
            "ok": False,
            "model": use_model,
            "latency_ms": round((time.perf_counter() - started) * 1000, 1),
            "error_class": type(exc).__name__,
            "root_cause_class": type(root).__name__,
            "error": str(exc)[:500],
            "root_cause": str(root)[:500],
            **llm_runtime_config(use_model),
        }


@retry(
    stop=stop_after_attempt(3),
    wait=wait_exponential(min=0.3, max=3),
    retry=retry_if_not_exception_type(NonRetryableLLMError),
)
def chat(
    system: str,
    user: str,
    *,
    model: str | None = None,
    temperature: float = 0.7,
    max_tokens: int = 5000,
    json_mode: bool = False,
    history: list[dict[str, str]] | None = None,
    reasoning_effort: str | None = None,
) -> str:
    """Compatibility chat completion wrapper used by legacy services."""
    _RETRY_COUNTER.set(_RETRY_COUNTER.get() + 1)
    use_model = model or settings.BASE_MODEL
    caps = _probe_model_capabilities(use_model)
    kwargs: dict[str, object] = {
        "model": use_model,
        "messages": _build_messages(system, user, history),
    }
    if not caps.allow_reasoning_effort:
        kwargs["temperature"] = temperature
    if caps.use_max_completion_tokens:
        kwargs["max_completion_tokens"] = max_tokens
    else:
        kwargs["max_tokens"] = max_tokens
    if json_mode and caps.allow_response_format:
        kwargs["response_format"] = {"type": "json_object"}
    if reasoning_effort and caps.allow_reasoning_effort:
        kwargs["reasoning_effort"] = reasoning_effort

    try:
        response = _ensure_client().chat.completions.create(**kwargs)
    except Exception as exc:
        if _is_non_retryable(exc):
            raise NonRetryableLLMError(str(_root_cause(exc))) from exc
        raise

    usage = getattr(response, "usage", None)
    if usage is not None:
        if hasattr(usage, "model_dump"):
            _LAST_CHAT_USAGE.set(usage.model_dump())
        else:
            _LAST_CHAT_USAGE.set(dict(getattr(usage, "__dict__", {}) or {}))
    return (response.choices[0].message.content or "") if response.choices else ""


def last_chat_usage() -> dict[str, Any] | None:
    return _LAST_CHAT_USAGE.get()


def last_retry_count() -> int:
    return max(0, _RETRY_COUNTER.get() - 1)


async def async_chat_stream(
    system: str,
    user: str,
    *,
    model: str | None = None,
    temperature: float = 0.7,
    max_tokens: int = 5000,
    json_mode: bool = False,
    history: list[dict[str, str]] | None = None,
) -> AsyncGenerator[str, None]:
    """
    Stream tokens from Azure OpenAI chat completion.
    """
    try:
        use_model = model or settings.BASE_MODEL
        kwargs: dict[str, object] = {}
        if json_mode:
            kwargs["response_format"] = {"type": "json_object"}

        client = _ensure_async_client()

        try:
            stream = await client.chat.completions.create(
                model=use_model,
                temperature=temperature,
                max_tokens=max_tokens,
                messages=_build_messages(system, user, history),
                stream=True,
                **kwargs,
            )
        except Exception as e:
            error_msg = str(e)
            if "max_tokens" in error_msg and "not supported" in error_msg.lower():
                stream = await client.chat.completions.create(
                    model=use_model,
                    temperature=temperature,
                    max_completion_tokens=max_tokens,
                    messages=_build_messages(system, user, history),
                    stream=True,
                    **kwargs,
                )
            else:
                raise

        async for chunk in stream:
            if not chunk or not getattr(chunk, "choices", None):
                continue
            choice = chunk.choices[0]
            delta = choice.delta
            content = getattr(delta, "content", None) or ""
            if content:
                yield content
            if getattr(choice, "finish_reason", None) == "length":
                raise RuntimeError(
                    "Azure OpenAI chat stream ended because the completion token limit was reached. "
                    "Increase DEFAULT_ANSWER_MAX_TOKENS or ask a narrower question."
                )
    except Exception as exc:  # noqa: BLE001
        raise RuntimeError(
            "Azure OpenAI chat stream failed. "
            "Common causes: wrong endpoint, wrong deployment name, network/proxy/TLS, or invalid key.\n\n"
            f"{diagnostics()}\n"
            f"Underlying error: {type(exc).__name__}: {exc}"
        ) from exc


def chat_for_purpose(
    purpose: str,
    system: str,
    user: str,
    *,
    model: str | None = None,
    temperature: float = 0.7,
    max_tokens: int = 5000,
    json_mode: bool = False,
    history: list[dict[str, str]] | None = None,
    reasoning_effort: str | None = None,
) -> str:
    """Call chat() using a repo-standard purpose-to-deployment mapping."""
    _RETRY_COUNTER.set(0)
    _LAST_CHAT_USAGE.set(None)
    deployment = _deployment_for_purpose(purpose, model)
    started = time.perf_counter()
    try:
        result = chat(
            system=system,
            user=user,
            model=deployment,
            temperature=temperature,
            max_tokens=max_tokens,
            json_mode=json_mode,
            history=history,
            reasoning_effort=reasoning_effort,
        )
        usage_val = _LAST_CHAT_USAGE.get()
        retry_val = max(0, _RETRY_COUNTER.get() - 1)
        _log_llm_call(
            operation="chat",
            purpose=purpose,
            deployment=deployment,
            started=started,
            success=True,
            response=usage_val,
            retry_count=retry_val,
        )
        return result
    except Exception as exc:
        usage_val = _LAST_CHAT_USAGE.get()
        retry_val = max(0, _RETRY_COUNTER.get() - 1)
        _log_llm_call(
            operation="chat",
            purpose=purpose,
            deployment=deployment,
            started=started,
            success=False,
            response=usage_val,
            retry_count=retry_val,
            error=exc,
        )
        raise


def chat_vision_for_purpose(
    purpose: str,
    system: str,
    user: str,
    *,
    image_bytes: bytes,
    model: str | None = None,
    temperature: float = 0.0,
    max_tokens: int = 1200,
    json_mode: bool = False,
) -> str:
    """Call a vision-capable chat model with one PNG/JPEG image."""
    deployment = _deployment_for_purpose(purpose, model)
    started = time.perf_counter()
    try:
        client = _ensure_client()
        encoded = base64.b64encode(image_bytes).decode("ascii")
        kwargs: dict[str, object] = {}
        if json_mode:
            kwargs["response_format"] = {"type": "json_object"}
        response = client.chat.completions.create(
            model=deployment,
            temperature=temperature,
            max_tokens=max_tokens,
            messages=[
                {"role": "system", "content": system},
                {
                    "role": "user",
                    "content": [
                        {"type": "text", "text": user},
                        {
                            "type": "image_url",
                            "image_url": {"url": f"data:image/png;base64,{encoded}"},
                        },
                    ],
                },
            ],
            **kwargs,
        )
        _log_llm_call(
            operation="vision",
            purpose=purpose,
            deployment=deployment,
            started=started,
            success=True,
            response=response,
        )
        return (response.choices[0].message.content or "") if response.choices else ""
    except Exception as exc:
        _log_llm_call(
            operation="vision",
            purpose=purpose,
            deployment=deployment,
            started=started,
            success=False,
            error=exc,
        )
        raise


async def stream_for_purpose(
    purpose: str,
    system: str,
    user: str,
    *,
    model: str | None = None,
    temperature: float = 0.7,
    max_tokens: int = 5000,
    json_mode: bool = False,
    history: list[dict[str, str]] | None = None,
) -> AsyncGenerator[str, None]:
    """Stream chat tokens using a repo-standard purpose-to-deployment mapping."""
    deployment = _deployment_for_purpose(purpose, model)
    started = time.perf_counter()
    success = False
    try:
        async for token in async_chat_stream(
            system=system,
            user=user,
            model=deployment,
            temperature=temperature,
            max_tokens=max_tokens,
            json_mode=json_mode,
            history=history,
        ):
            success = True
            yield token
        _log_llm_call(
            operation="stream",
            purpose=purpose,
            deployment=deployment,
            started=started,
            success=True,
        )
    except Exception as exc:
        _log_llm_call(
            operation="stream",
            purpose=purpose,
            deployment=deployment,
            started=started,
            success=success,
            error=exc,
        )
        raise


@retry(stop=stop_after_attempt(3), wait=wait_exponential(min=0.3, max=3))
def embed(text: str, *, model: str | None = None) -> list[float]:
    """Return a single embedding vector for the input text."""
    use_model = model or settings.AZURE_OPENAI_EMBED_DEPLOYMENT
    client = _ensure_client()
    response = client.embeddings.create(model=use_model, input=text)
    return response.data[0].embedding


def embed_text(text: str, *, cache: bool = True, model: str | None = None) -> list[float]:
    """Return one embedding using the shared runtime and optional exact-text cache."""
    use_model = _deployment_for_purpose("embedding", model)
    if cache:
        cached = _embedding_cache_get(use_model, text)
        if cached is not None:
            _log_llm_call(
                operation="embedding",
                purpose="embedding",
                deployment=use_model,
                started=time.perf_counter(),
                success=True,
                cache_hit=True,
            )
            return cached

    started = time.perf_counter()
    try:
        vector = embed(text, model=use_model)
        if cache:
            _embedding_cache_set(use_model, text, vector)
        _log_llm_call(
            operation="embedding",
            purpose="embedding",
            deployment=use_model,
            started=started,
            success=True,
            cache_hit=False,
        )
        return vector
    except Exception as exc:
        _log_llm_call(
            operation="embedding",
            purpose="embedding",
            deployment=use_model,
            started=started,
            success=False,
            cache_hit=False,
            error=exc,
        )
        raise


def embed_batch(texts: list[str], *, cache: bool = True, model: str | None = None) -> list[list[float]]:
    """Return embeddings for texts, preserving order and deduping exact repeats."""
    if not texts:
        return []

    use_model = _deployment_for_purpose("embedding", model)
    ordered_unique: list[str] = []
    seen: set[str] = set()
    vectors_by_text: dict[str, list[float]] = {}
    cache_hits = 0

    for text in texts:
        if cache:
            cached = _embedding_cache_get(use_model, text)
            if cached is not None:
                vectors_by_text[text] = cached
                cache_hits += 1
                continue
        if text not in seen:
            seen.add(text)
            ordered_unique.append(text)

    if ordered_unique:
        started = time.perf_counter()
        try:
            client = _ensure_client()
            response = client.embeddings.create(model=use_model, input=ordered_unique)
            response_data = sorted(response.data, key=lambda item: getattr(item, "index", 0))
            if len(response_data) != len(ordered_unique):
                raise RuntimeError(
                    f"Embedding batch returned {len(response_data)} vectors for {len(ordered_unique)} inputs"
                )
            for text, item in zip(ordered_unique, response_data):
                vector = list(item.embedding)
                vectors_by_text[text] = vector
                if cache:
                    _embedding_cache_set(use_model, text, vector)
            _log_llm_call(
                operation="embedding_batch",
                purpose="embedding",
                deployment=use_model,
                started=started,
                success=True,
                cache_hit=cache_hits > 0,
                response=response,
                embedding_item_count=len(texts),
                embedding_unique_count=len(ordered_unique),
                embedding_duplicate_count=len(texts) - len(ordered_unique),
                embedding_cache_hits=cache_hits,
            )
        except Exception as exc:
            _log_llm_call(
                operation="embedding_batch",
                purpose="embedding",
                deployment=use_model,
                started=started,
                success=False,
                cache_hit=cache_hits > 0,
                error=exc,
                embedding_item_count=len(texts),
                embedding_unique_count=len(ordered_unique),
                embedding_duplicate_count=len(texts) - len(ordered_unique),
                embedding_cache_hits=cache_hits,
            )
            for text in ordered_unique:
                vector = embed(text, model=use_model)
                vectors_by_text[text] = vector
                if cache:
                    _embedding_cache_set(use_model, text, vector)
    else:
        # All items were cached!
        _log_llm_call(
            operation="embedding_batch",
            purpose="embedding",
            deployment=use_model,
            started=time.perf_counter(),
            success=True,
            cache_hit=True,
            embedding_item_count=len(texts),
            embedding_unique_count=0,
            embedding_duplicate_count=len(texts),
            embedding_cache_hits=cache_hits,
        )

    return [vectors_by_text[text] for text in texts]


def chat_complete(
    *,
    model: str | None = None,
    messages: list[dict[str, str]],
    max_completion_tokens: int = 256,
    temperature: float = 0.0,
) -> dict[str, Any]:
    """
    Compatibility wrapper for legacy code expecting chat_complete.
    Returns a dict compatible with OpenAI response shapes.
    """
    use_model = model or settings.BASE_MODEL
    client = _ensure_client()
    try:
        response = client.chat.completions.create(
            model=use_model,
            temperature=temperature,
            max_completion_tokens=max_completion_tokens,
            messages=messages,
        )
    except Exception as exc:
        # Retry with max_tokens for models that don't accept max_completion_tokens
        error_msg = str(exc)
        if "max_completion_tokens" in error_msg and "not supported" in error_msg.lower():
            response = client.chat.completions.create(
                model=use_model,
                temperature=temperature,
                max_tokens=max_completion_tokens,
                messages=messages,
            )
        else:
            raise
    if hasattr(response, "model_dump"):
        return response.model_dump()
    return {"choices": [{"message": {"content": getattr(response.choices[0].message, "content", "")}}]}



