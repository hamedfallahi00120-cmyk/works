"""Robust Ollama client with explicit chat/generate, streaming and cancellation.

Only the standard library is used.  Every error carries a stable ``kind`` so a
caller can decide whether to retry, shrink the prompt or stop.  Thinking text is
kept separate from the final content and is never treated as a user answer.
"""

from __future__ import annotations

import json
import socket
import time
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any

from local_office_ai.ai.telemetry import UNAVAILABLE
from local_office_ai.core.exceptions import AIServiceError
from local_office_ai.core.logging_config import get_logger
from local_office_ai.core.settings import Settings

LOGGER = get_logger(__name__)


@dataclass
class ModelInfo:
    name: str
    size_bytes: int = 0
    family: str = ""
    parameter_size: str = ""
    quantization: str = ""
    modified_at: str = ""

    @property
    def size_gb(self) -> float:
        return round(self.size_bytes / (1024 ** 3), 2)

    def to_dict(self) -> dict[str, Any]:
        return {
            "name": self.name,
            "size_gb": self.size_gb,
            "family": self.family,
            "parameter_size": self.parameter_size,
            "quantization": self.quantization,
            "modified_at": self.modified_at,
        }


@dataclass
class ChatResult:
    content: str
    model: str
    attempts: int
    client_elapsed_seconds: float
    raw: dict[str, Any] = field(default_factory=dict)
    timings: dict[str, Any] = field(default_factory=dict)
    thinking: str = ""
    done: bool = True
    done_reason: str = ""
    request_id: str = ""
    conversation_id: str = ""
    operation: str = ""
    thinking_mode: str = "disabled"
    stream: bool = False
    http_status: int | None = None
    cancelled: bool = False
    started_at: str = ""
    finished_at: str = ""

    @property
    def is_empty(self) -> bool:
        return not (self.content or "").strip()

    @property
    def has_thinking(self) -> bool:
        return bool((self.thinking or "").strip())

    @property
    def is_complete(self) -> bool:
        return self.done and self.done_reason not in {"length", "max_tokens", "incomplete"}

    def to_dict(self) -> dict[str, Any]:
        return {
            "content": self.content,
            "thinking": self.thinking,
            "model": self.model,
            "attempts": self.attempts,
            "client_elapsed_seconds": self.client_elapsed_seconds,
            "timings": dict(self.timings),
            "done": self.done,
            "done_reason": self.done_reason,
            "request_id": self.request_id,
            "conversation_id": self.conversation_id,
            "operation": self.operation,
            "thinking_mode": self.thinking_mode,
            "stream": self.stream,
            "http_status": self.http_status,
            "cancelled": self.cancelled,
        }


class OllamaClient:
    def __init__(self, settings: Settings) -> None:
        self.settings = settings
        self.base_url = settings.ollama_base_url.rstrip("/")

    # ------------------------------------------------------------------ #
    # Low-level transport
    # ------------------------------------------------------------------ #
    def _open(
        self,
        path: str,
        *,
        payload: dict[str, Any] | None = None,
        method: str = "GET",
        timeout: float | None = None,
    ):
        url = f"{self.base_url}{path}"
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8") if payload is not None else None
        headers = {"Content-Type": "application/json"} if data else {}
        request = urllib.request.Request(url, data=data, headers=headers, method=method)
        try:
            return urllib.request.urlopen(
                request, timeout=timeout or self.settings.ollama_connect_timeout_seconds
            )
        except urllib.error.HTTPError as exc:
            detail = ""
            try:
                detail = exc.read().decode("utf-8", errors="replace")[:400]
            except (OSError, ValueError) as body_error:  # noqa: BLE001; boundary: external-service
                LOGGER.debug("HTTP error body unavailable: %s", type(body_error).__name__)
                detail = ""
            if exc.code == 404:
                raise AIServiceError(
                    f"مدل یا مسیر در Ollama پیدا نشد (HTTP 404). {detail}".strip(),
                    kind="http_404",
                    status_code=404,
                ) from exc
            if exc.code == 400:
                raise AIServiceError(
                    f"Ollama درخواست را رد کرد (HTTP 400). احتمالاً Context بیش از ظرفیت است. {detail}".strip(),
                    kind="http_400",
                    status_code=400,
                ) from exc
            if 400 <= exc.code < 500:
                raise AIServiceError(
                    f"Ollama درخواست را رد کرد (HTTP {exc.code}). {detail}".strip(),
                    kind="http_4xx",
                    status_code=exc.code,
                ) from exc
            raise AIServiceError(
                f"خطای سرور Ollama (HTTP {exc.code}). {detail}".strip(),
                kind="http_500",
                status_code=exc.code,
            ) from exc
        except (urllib.error.URLError, socket.timeout, TimeoutError) as exc:
            timed_out = isinstance(exc, (socket.timeout, TimeoutError)) or (
                isinstance(exc, urllib.error.URLError)
                and isinstance(exc.reason, (socket.timeout, TimeoutError))
            )
            kind = "timeout" if timed_out else "connection"
            message = (
                f"مهلت درخواست به Ollama پایان یافت (Timeout). جزئیات: {exc}"
                if kind == "timeout"
                else f"ارتباط با Ollama برقرار نشد ({self.base_url}). آیا سرویس Ollama در حال اجراست؟ جزئیات: {exc}"
            )
            raise AIServiceError(message, kind=kind) from exc

    def _request(
        self,
        path: str,
        *,
        payload: dict[str, Any] | None = None,
        method: str = "GET",
        timeout: float | None = None,
    ) -> Any:
        with self._open(path, payload=payload, method=method, timeout=timeout) as response:
            raw = response.read()
        if not raw:
            return {}
        try:
            return json.loads(raw.decode("utf-8"))
        except json.JSONDecodeError as exc:
            raise AIServiceError("پاسخ Ollama JSON معتبر نبود.", kind="invalid_json") from exc

    def _stream_request(
        self,
        path: str,
        *,
        payload: dict[str, Any],
        timeout: float | None = None,
        cancel_event: Any = None,
    ) -> dict[str, Any]:
        """Read newline-delimited JSON chunks and merge them into one payload."""
        content: list[str] = []
        thinking: list[str] = []
        final: dict[str, Any] = {}
        last: dict[str, Any] = {}
        idle_timeout = float(
            getattr(self.settings, "ollama_stream_idle_timeout_seconds", 120) or 120
        )
        stream_timeout = min(timeout or self.settings.ollama_timeout_seconds, idle_timeout)
        with self._open(path, payload=payload, method="POST", timeout=stream_timeout) as response:
            for raw_line in response:
                if cancel_event is not None and cancel_event.is_set():
                    raise AIServiceError("درخواست مدل لغو شد.", kind="cancelled")
                line = raw_line.decode("utf-8", errors="replace").strip()
                if not line:
                    continue
                try:
                    chunk = json.loads(line)
                except json.JSONDecodeError as exc:
                    raise AIServiceError("جریان پاسخ Ollama JSON معتبر نبود.", kind="invalid_json") from exc
                if chunk.get("error"):
                    raise AIServiceError(f"Ollama خطا برگرداند: {chunk.get('error')}", kind="server")
                last = chunk
                message = chunk.get("message") or {}
                piece = message.get("content")
                if piece:
                    content.append(str(piece))
                thought = message.get("thinking") or chunk.get("thinking")
                if thought:
                    thinking.append(str(thought))
                if chunk.get("done"):
                    final = chunk
                    break
        merged = dict(last)
        merged.update(final)
        merged.setdefault("message", {})
        merged["message"] = {
            "role": "assistant",
            "content": "".join(content),
            "thinking": "".join(thinking),
        }
        return merged

    # ------------------------------------------------------------------ #
    # Discovery
    # ------------------------------------------------------------------ #
    def health(self) -> bool:
        try:
            self._request("/api/tags", timeout=self.settings.ollama_connect_timeout_seconds)
            return True
        except AIServiceError:
            return False

    def version(self, *, timeout: float | None = None) -> str:
        payload = self._request(
            "/api/version",
            timeout=timeout or self.settings.ollama_connect_timeout_seconds,
        )
        return str((payload or {}).get("version") or "")

    def running_models(self, *, timeout: float | None = None) -> dict[str, Any]:
        """Return ``/api/ps``: the models currently loaded in memory."""
        return self._request(
            "/api/ps",
            timeout=timeout or self.settings.ollama_connect_timeout_seconds,
        )

    def list_models(self, *, timeout: float | None = None) -> list[ModelInfo]:
        payload = self._request(
            "/api/tags",
            timeout=timeout or self.settings.ollama_connect_timeout_seconds,
        )
        models: list[ModelInfo] = []
        for item in payload.get("models", []) or []:
            if not isinstance(item, dict) or not item.get("name"):
                continue
            details = item.get("details") or {}
            models.append(
                ModelInfo(
                    name=str(item.get("name")),
                    size_bytes=int(item.get("size") or 0),
                    family=str(details.get("family") or ""),
                    parameter_size=str(details.get("parameter_size") or ""),
                    quantization=str(details.get("quantization_level") or ""),
                    modified_at=str(item.get("modified_at") or ""),
                )
            )
        models.sort(key=lambda model: model.name)
        return models

    def preferred_models(self) -> list[ModelInfo]:
        models = self.list_models()
        prefixes = tuple(prefix.lower() for prefix in self.settings.model_name_prefixes)
        matching = [model for model in models if model.name.lower().startswith(prefixes)]
        return matching or models

    def show_model(self, name: str, *, timeout: float | None = None) -> dict[str, Any]:
        return self._request(
            "/api/show",
            payload={"name": name},
            method="POST",
            timeout=timeout or self.settings.ollama_connect_timeout_seconds,
        )

    # ------------------------------------------------------------------ #
    # Chat / generate
    # ------------------------------------------------------------------ #
    def _thinking_default(self) -> bool:
        value = str(getattr(self.settings, "ollama_think", "auto")).strip().lower()
        return value in {"1", "true", "yes", "on", "enabled"}

    def _base_options(
        self,
        *,
        temperature: float | None,
        num_ctx: int | None,
        num_predict: int | None,
    ) -> dict[str, Any]:
        return {
            "temperature": self.settings.ollama_temperature if temperature is None else temperature,
            "num_ctx": self.settings.ollama_num_ctx if num_ctx is None else num_ctx,
            "num_predict": (
                self.settings.ollama_num_predict if num_predict is None else num_predict
            ),
        }

    def chat(
        self,
        model: str,
        messages: list[dict[str, str]],
        *,
        json_format: bool = True,
        temperature: float | None = None,
        num_ctx: int | None = None,
        num_predict: int | None = None,
        timeout: float | None = None,
        keep_alive: str | int | None = None,
        think: bool | None = None,
        stream: bool | None = None,
        cancel_event: Any = None,
        operation: str = "",
        request_id: str = "",
        conversation_id: str = "",
    ) -> ChatResult:
        effective_think = self._thinking_default() if think is None else bool(think)
        effective_stream = bool(getattr(self.settings, "ollama_stream", False)) if stream is None else bool(stream)
        body: dict[str, Any] = {
            "model": model,
            "stream": effective_stream,
            "messages": list(messages),
            "think": effective_think,
            "options": self._base_options(
                temperature=temperature, num_ctx=num_ctx, num_predict=num_predict
            ),
        }
        if json_format:
            body["format"] = "json"
        body["keep_alive"] = (
            getattr(self.settings, "ollama_keep_alive", "10m") if keep_alive is None else keep_alive
        )
        return self._run(
            "/api/chat",
            body,
            model=model,
            timeout=timeout,
            stream=effective_stream,
            cancel_event=cancel_event,
            operation=operation,
            request_id=request_id,
            conversation_id=conversation_id,
            thinking_mode="enabled" if effective_think else "disabled",
        )

    def generate(
        self,
        model: str,
        prompt: str,
        *,
        system: str | None = None,
        temperature: float | None = None,
        num_ctx: int | None = None,
        num_predict: int | None = None,
        timeout: float | None = None,
        keep_alive: str | int | None = None,
        think: bool | None = None,
        stream: bool | None = None,
        cancel_event: Any = None,
        operation: str = "generate",
        request_id: str = "",
        conversation_id: str = "",
    ) -> ChatResult:
        effective_think = self._thinking_default() if think is None else bool(think)
        effective_stream = bool(getattr(self.settings, "ollama_stream", False)) if stream is None else bool(stream)
        body: dict[str, Any] = {
            "model": model,
            "prompt": prompt,
            "stream": effective_stream,
            "think": effective_think,
            "options": self._base_options(
                temperature=temperature, num_ctx=num_ctx, num_predict=num_predict
            ),
            "keep_alive": (
                getattr(self.settings, "ollama_keep_alive", "10m") if keep_alive is None else keep_alive
            ),
        }
        if system:
            body["system"] = system
        return self._run(
            "/api/generate",
            body,
            model=model,
            timeout=timeout,
            stream=effective_stream,
            cancel_event=cancel_event,
            operation=operation,
            request_id=request_id,
            conversation_id=conversation_id,
            thinking_mode="enabled" if effective_think else "disabled",
            response_key="response",
        )

    def _run(
        self,
        path: str,
        body: dict[str, Any],
        *,
        model: str,
        timeout: float | None,
        stream: bool,
        cancel_event: Any,
        operation: str,
        request_id: str,
        conversation_id: str,
        thinking_mode: str,
        response_key: str = "message",
    ) -> ChatResult:
        attempts = 0
        last_error: Exception | None = None
        started = time.perf_counter()
        started_at = datetime.now().isoformat(timespec="seconds")
        effective_timeout = timeout or self.settings.ollama_timeout_seconds
        while attempts <= self.settings.ollama_retries:
            if cancel_event is not None and cancel_event.is_set():
                raise AIServiceError("درخواست مدل پیش از ارسال لغو شد.", kind="cancelled")
            attempts += 1
            try:
                payload = (
                    self._stream_request(
                        path,
                        payload=body,
                        timeout=effective_timeout,
                        cancel_event=cancel_event,
                    )
                    if stream
                    else self._request(path, payload=body, method="POST", timeout=effective_timeout)
                )
                if cancel_event is not None and cancel_event.is_set():
                    raise AIServiceError("پاسخ دیررس مدل پس از لغو پذیرفته نشد.", kind="cancelled")
                elapsed = time.perf_counter() - started
                if response_key == "response":
                    content = str(payload.get("response") or "")
                    thinking = str(payload.get("thinking") or "")
                else:
                    message = payload.get("message") or {}
                    content = str(message.get("content") or "")
                    thinking = str(message.get("thinking") or "")
                timings = self._extract_timings(payload)
                done = bool(payload.get("done", True))
                done_reason = str(payload.get("done_reason") or "")
                LOGGER.info(
                    "ollama %s ok model=%s attempts=%d elapsed=%.2fs tokens_out=%s thinking=%s",
                    path,
                    model,
                    attempts,
                    elapsed,
                    timings.get("output_tokens", UNAVAILABLE),
                    bool(thinking.strip()),
                )
                return ChatResult(
                    content=content,
                    model=model,
                    attempts=attempts,
                    client_elapsed_seconds=elapsed,
                    raw=payload,
                    timings=timings,
                    thinking=thinking,
                    done=done,
                    done_reason=done_reason,
                    request_id=request_id,
                    conversation_id=conversation_id,
                    operation=operation,
                    thinking_mode=thinking_mode,
                    stream=stream,
                    started_at=started_at,
                    finished_at=datetime.now().isoformat(timespec="seconds"),
                )
            except AIServiceError as exc:
                last_error = exc
                if exc.kind == "cancelled":
                    raise
                retryable = exc.kind in {"connection", "http_500", "server"}
                if not retryable or attempts > self.settings.ollama_retries:
                    raise
                wait = min(2.0 * attempts, 6.0)
                LOGGER.warning("ollama %s retry %d after %s: %s", path, attempts, exc.kind, exc)
                time.sleep(wait)
        raise AIServiceError(f"درخواست مدل ناموفق ماند: {last_error}", kind="failed")

    @staticmethod
    def _extract_timings(payload: dict[str, Any]) -> dict[str, Any]:
        def seconds(key: str) -> float | None:
            value = payload.get(key)
            return value / 1e9 if isinstance(value, (int, float)) else None

        output_tokens = payload.get("eval_count")
        eval_duration = payload.get("eval_duration")
        tokens_per_second = None
        if isinstance(output_tokens, (int, float)) and isinstance(eval_duration, (int, float)) and eval_duration > 0:
            tokens_per_second = output_tokens / (eval_duration / 1e9)
        return {
            "total_duration_seconds": seconds("total_duration"),
            "load_duration_seconds": seconds("load_duration"),
            "prompt_eval_duration_seconds": seconds("prompt_eval_duration"),
            "eval_duration_seconds": seconds("eval_duration"),
            "prompt_tokens": payload.get("prompt_eval_count"),
            "output_tokens": output_tokens,
            "tokens_per_second": tokens_per_second,
        }


def parse_timestamp(value: str) -> str:
    try:
        return datetime.fromisoformat(value.replace("Z", "+00:00")).strftime("%Y-%m-%d %H:%M")
    except (ValueError, AttributeError):
        return value
