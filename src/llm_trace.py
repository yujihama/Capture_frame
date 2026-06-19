from __future__ import annotations

import time
import threading
from contextvars import ContextVar, Token
from typing import Any

from langchain_core.callbacks import BaseCallbackHandler


_CURRENT_TRACE: ContextVar["LLMTraceCollector | None"] = ContextVar("capture_frame_llm_trace", default=None)


def _now_iso() -> str:
    return time.strftime("%Y-%m-%dT%H:%M:%S%z")


def _model_name(llm: Any) -> str:
    return str(
        getattr(llm, "model_name", None)
        or getattr(llm, "model", None)
        or getattr(llm, "model_id", None)
        or ""
    )


def _schema_name(schema: Any) -> str:
    return str(getattr(schema, "__name__", None) or getattr(schema, "title", None) or schema.__class__.__name__)


def _message_summary(messages: list[Any]) -> dict[str, int]:
    summary = {"messages": len(messages), "text_parts": 0, "image_parts": 0, "other_parts": 0}
    for message in messages:
        content = getattr(message, "content", None)
        if isinstance(content, str):
            summary["text_parts"] += 1
            continue
        if not isinstance(content, list):
            summary["other_parts"] += 1
            continue
        for part in content:
            if not isinstance(part, dict):
                summary["other_parts"] += 1
            elif part.get("type") == "text":
                summary["text_parts"] += 1
            elif part.get("type") in {"image_url", "input_image"}:
                summary["image_parts"] += 1
            else:
                summary["other_parts"] += 1
    return summary


def _usage_candidates_from_response(response: Any) -> list[dict[str, Any]]:
    candidates: list[dict[str, Any]] = []
    llm_output = getattr(response, "llm_output", None)
    if isinstance(llm_output, dict):
        for key in ("token_usage", "usage", "usage_metadata"):
            value = llm_output.get(key)
            if isinstance(value, dict):
                candidates.append(value)

    generations = getattr(response, "generations", None)
    if isinstance(generations, list):
        for generation_group in generations:
            group = generation_group if isinstance(generation_group, list) else [generation_group]
            for generation in group:
                message = getattr(generation, "message", None)
                if message is None:
                    continue
                usage_metadata = getattr(message, "usage_metadata", None)
                if isinstance(usage_metadata, dict):
                    candidates.append(usage_metadata)
                response_metadata = getattr(message, "response_metadata", None)
                if isinstance(response_metadata, dict):
                    for key in ("token_usage", "usage", "usage_metadata"):
                        value = response_metadata.get(key)
                        if isinstance(value, dict):
                            candidates.append(value)
    return candidates


def _normalize_usage(raw: dict[str, Any]) -> dict[str, Any]:
    input_tokens = raw.get("input_tokens", raw.get("prompt_tokens"))
    output_tokens = raw.get("output_tokens", raw.get("completion_tokens"))
    total_tokens = raw.get("total_tokens")
    try:
        input_int = int(input_tokens) if input_tokens is not None else None
    except (TypeError, ValueError):
        input_int = None
    try:
        output_int = int(output_tokens) if output_tokens is not None else None
    except (TypeError, ValueError):
        output_int = None
    try:
        total_int = int(total_tokens) if total_tokens is not None else None
    except (TypeError, ValueError):
        total_int = None
    if total_int is None and input_int is not None and output_int is not None:
        total_int = input_int + output_int
    return {
        "input_tokens": input_int,
        "output_tokens": output_int,
        "total_tokens": total_int,
        "raw": raw,
    }


def _extract_usage(response: Any) -> dict[str, Any]:
    normalized = [_normalize_usage(candidate) for candidate in _usage_candidates_from_response(response)]
    normalized = [item for item in normalized if any(item.get(key) is not None for key in ("input_tokens", "output_tokens", "total_tokens"))]
    if not normalized:
        return {"available": False}
    normalized.sort(key=lambda item: item.get("total_tokens") or 0, reverse=True)
    usage = normalized[0]
    usage["available"] = True
    return usage


class _TraceCallback(BaseCallbackHandler):
    def __init__(self, entry: dict[str, Any]) -> None:
        self.entry = entry

    def on_llm_end(self, response: Any, **kwargs: Any) -> None:
        self.entry["token_usage"] = _extract_usage(response)

    def on_llm_error(self, error: BaseException, **kwargs: Any) -> None:
        self.entry["callback_error"] = str(error)


class LLMTraceCollector:
    def __init__(self, *, run_id: str = "", started_at: str | None = None) -> None:
        self.run_id = run_id
        self.started_at = started_at or _now_iso()
        self.finished_at = ""
        self.elapsed_ms: int | None = None
        self.calls: list[dict[str, Any]] = []
        self._lock = threading.Lock()

    def start_call(self, *, name: str, llm: Any, schema: Any, messages: list[Any]) -> tuple[dict[str, Any], _TraceCallback]:
        with self._lock:
            entry = {
                "index": len(self.calls) + 1,
                "name": name,
                "model": _model_name(llm),
                "schema": _schema_name(schema),
                "started_at": _now_iso(),
                "elapsed_ms": None,
                "success": None,
                "message_summary": _message_summary(messages),
                "token_usage": {"available": False},
            }
            self.calls.append(entry)
        return entry, _TraceCallback(entry)

    def finish_call(self, entry: dict[str, Any], *, started_perf: float, success: bool, error: BaseException | None = None) -> None:
        with self._lock:
            entry["elapsed_ms"] = int(round((time.perf_counter() - started_perf) * 1000))
            entry["finished_at"] = _now_iso()
            entry["success"] = success
            if error is not None:
                entry["error"] = str(error)
                entry["error_type"] = type(error).__name__

    def finish_run(self, *, started_perf: float) -> None:
        with self._lock:
            self.finished_at = _now_iso()
            self.elapsed_ms = int(round((time.perf_counter() - started_perf) * 1000))

    def summary(self) -> dict[str, Any]:
        with self._lock:
            calls = [dict(call) for call in self.calls]
            finished_at = self.finished_at
            elapsed_ms = self.elapsed_ms
        totals = {
            "input_tokens": 0,
            "output_tokens": 0,
            "total_tokens": 0,
        }
        token_usage_available = False
        for call in calls:
            usage = call.get("token_usage") or {}
            if not usage.get("available"):
                continue
            token_usage_available = True
            for key in totals:
                value = usage.get(key)
                if isinstance(value, int):
                    totals[key] += value
        return {
            "run_id": self.run_id,
            "started_at": self.started_at,
            "finished_at": finished_at,
            "elapsed_ms": elapsed_ms,
            "call_count": len(calls),
            "token_usage_available": token_usage_available,
            "token_totals": totals if token_usage_available else {},
        }

    def to_json(self) -> dict[str, Any]:
        with self._lock:
            calls = [dict(call) for call in self.calls]
        return {
            "summary": self.summary(),
            "calls": calls,
        }


def set_current_llm_trace(trace: LLMTraceCollector | None) -> Token:
    return _CURRENT_TRACE.set(trace)


def reset_current_llm_trace(token: Token) -> None:
    _CURRENT_TRACE.reset(token)


def get_current_llm_trace() -> LLMTraceCollector | None:
    return _CURRENT_TRACE.get()


def make_structured_runnable(llm: Any, schema: Any) -> Any:
    try:
        return llm.with_structured_output(schema, method="json_schema")
    except TypeError:
        pass
    try:
        return llm.with_structured_output(schema=schema, method="json_schema")
    except TypeError:
        pass
    json_schema = schema.model_json_schema() if hasattr(schema, "model_json_schema") else schema
    return llm.with_structured_output(schema=json_schema, method="json_schema")


def invoke_structured_with_trace(
    llm: Any,
    schema: Any,
    messages: list[Any],
    *,
    trace_name: str | None = None,
) -> Any:
    runnable = make_structured_runnable(llm, schema)
    trace = get_current_llm_trace()
    if trace is None:
        return runnable.invoke(messages)

    name = trace_name or _schema_name(schema)
    entry, callback = trace.start_call(name=name, llm=llm, schema=schema, messages=messages)
    started_perf = time.perf_counter()
    try:
        try:
            result = runnable.invoke(messages, config={"callbacks": [callback], "run_name": name})
        except TypeError:
            entry["callback_config_supported"] = False
            result = runnable.invoke(messages)
        trace.finish_call(entry, started_perf=started_perf, success=True)
        return result
    except BaseException as exc:
        trace.finish_call(entry, started_perf=started_perf, success=False, error=exc)
        raise
