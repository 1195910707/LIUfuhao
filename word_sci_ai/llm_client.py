# -*- coding: utf-8 -*-
"""OpenAI-compatible streaming LLM client."""

from __future__ import annotations

import json
import threading
import time
from typing import Callable, Dict, List, Optional, Tuple

import requests

from config_store import get_active_profile, normalize_chat_completions_url
from dsh_backend import DshBackendError, stream_dsh_completion, test_dsh_connection


class LLMClientError(Exception):
    """User-friendly error raised by LLM client."""


def _extract_http_error(resp: requests.Response) -> str:
    status = resp.status_code
    detail = ""
    try:
        payload = resp.json()
        err = payload.get("error")
        if isinstance(err, dict):
            detail = err.get("message") or str(err)
        elif isinstance(err, str):
            detail = err
    except Exception:
        detail = (resp.text or "")[:300].strip()

    if status == 401:
        return f"API Key 无效或未授权 (HTTP 401): {detail}"
    if status == 403:
        return f"拒绝访问或余额/权限不足 (HTTP 403): {detail}"
    if status == 404:
        return f"接口地址或模型名称不存在 (HTTP 404): {detail}"
    if status == 429:
        return f"请求频率超限或配额耗尽 (HTTP 429): {detail}"
    return f"接口返回错误 (HTTP {status}): {detail}"


def stream_chat_completion(
    profile: Dict,
    messages: List[Dict[str, str]],
    on_chunk: Optional[Callable[[str], None]] = None,
    cancel_event: Optional[threading.Event] = None,
    on_reasoning_hint: Optional[Callable[[], None]] = None,
) -> str:
    """Stream chat completion from an OpenAI-compatible endpoint."""
    url = normalize_chat_completions_url(profile.get("base_url", ""))
    api_key = (profile.get("api_key") or "").strip()
    model = (profile.get("model") or "").strip()
    temperature = float(profile.get("temperature", 0.3))
    timeout = int(profile.get("timeout", 120))

    if not url:
        raise LLMClientError("请先在「设置与术语」中填写 API Base URL。")
    if not model:
        raise LLMClientError("请先在「设置与术语」中填写模型名称（Model）。")
    if not api_key and "127.0.0.1" not in url and "localhost" not in url:
        raise LLMClientError("请先在「设置与术语」中填写 API Key。")

    headers = {"Content-Type": "application/json"}
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"

    payload = {
        "model": model,
        "messages": messages,
        "temperature": temperature,
        "stream": True,
    }
    effort = (profile.get("reasoning_effort") or "").strip().lower()
    if effort and effort != "default":
        payload["reasoning_effort"] = "none" if effort == "off" else effort

    collected: List[str] = []
    reasoning_notified = False

    try:
        with requests.post(
            url,
            headers=headers,
            json=payload,
            stream=True,
            timeout=(15, timeout),
        ) as resp:
            if resp.status_code >= 400:
                raise LLMClientError(_extract_http_error(resp))

            for raw_line in resp.iter_lines(decode_unicode=True):
                if cancel_event is not None and cancel_event.is_set():
                    break
                if not raw_line:
                    continue
                line = raw_line.strip()
                if not line.startswith("data:"):
                    continue
                data_str = line[5:].strip()
                if data_str == "[DONE]":
                    break
                try:
                    chunk = json.loads(data_str)
                except json.JSONDecodeError:
                    continue

                choices = chunk.get("choices") or []
                if not choices:
                    continue
                delta = choices[0].get("delta") or {}

                if delta.get("reasoning_content") and not reasoning_notified:
                    reasoning_notified = True
                    if on_reasoning_hint:
                        on_reasoning_hint()

                text = delta.get("content")
                if text:
                    collected.append(text)
                    if on_chunk:
                        on_chunk("".join(collected))
    except LLMClientError:
        raise
    except requests.exceptions.Timeout:
        raise LLMClientError(f"请求超时（超过 {timeout} 秒），请检查网络或调大超时时间。")
    except requests.exceptions.ConnectionError as e:
        raise LLMClientError(f"无法连接到 API 服务器，请检查 Base URL 或网络/代理设置: {e}")
    except Exception as e:
        raise LLMClientError(f"调用大模型失败: {e}")

    return "".join(collected)


def test_connection(profile: Dict) -> Tuple[bool, str]:
    """Send a minimal non-streaming completion request to verify connectivity and credentials."""
    url = normalize_chat_completions_url(profile.get("base_url", ""))
    api_key = (profile.get("api_key") or "").strip()
    model = (profile.get("model") or "").strip()

    if not url or not model:
        return False, "请先填写 Base URL 和 Model。"
    if not api_key and "127.0.0.1" not in url and "localhost" not in url:
        return False, "请先填写 API Key。"

    headers = {"Content-Type": "application/json"}
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"

    payload = {
        "model": model,
        "messages": [{"role": "user", "content": "Reply with OK."}],
        "max_tokens": 10,
        "temperature": 0,
        "stream": False,
    }
    effort = (profile.get("reasoning_effort") or "").strip().lower()
    if effort and effort != "default":
        payload["reasoning_effort"] = "none" if effort == "off" else effort

    t0 = time.perf_counter()
    try:
        resp = requests.post(url, headers=headers, json=payload, timeout=(10, 30))
        elapsed = int((time.perf_counter() - t0) * 1000)
        if resp.status_code >= 400:
            return False, _extract_http_error(resp)
        data = resp.json()
        choices = data.get("choices") or []
        reply = ""
        if choices:
            reply = ((choices[0].get("message") or {}).get("content") or "").strip()
        return True, f"连接成功 ({elapsed} ms) · 模型响应: {reply or 'OK'}"
    except Exception as e:
        return False, f"连接失败: {e}"


def stream_llm(
    cfg: Dict,
    messages: List[Dict[str, str]],
    on_chunk: Optional[Callable[[str], None]] = None,
    cancel_event: Optional[threading.Event] = None,
    on_reasoning_hint: Optional[Callable[[], None]] = None,
) -> str:
    """Unified streaming LLM dispatcher supporting DeepSeek Harness and OpenAI-compatible APIs."""
    if cfg.get("backend") == "deepseek-harness":
        dsh_cfg = cfg.get("dsh") or {}
        try:
            return stream_dsh_completion(
                provider=str(dsh_cfg.get("provider") or "workbuddy-global"),
                model=str(dsh_cfg.get("model") or "deepseek-v4.1-flash"),
                messages=messages,
                on_chunk=on_chunk,
                cancel_event=cancel_event,
                on_reasoning_hint=on_reasoning_hint,
                custom_path=str(dsh_cfg.get("cli_path") or ""),
                timeout=int(dsh_cfg.get("timeout", 180)),
                reasoning_effort=str(dsh_cfg.get("reasoning_effort") or ""),
            )
        except DshBackendError as exc:
            raise LLMClientError(str(exc)) from exc

    profile = get_active_profile(cfg)
    return stream_chat_completion(
        profile,
        messages,
        on_chunk=on_chunk,
        cancel_event=cancel_event,
        on_reasoning_hint=on_reasoning_hint,
    )


def test_llm_connection(cfg: Dict) -> Tuple[bool, str]:
    """Unified connection test for active backend (DeepSeek Harness or OpenAI API)."""
    if cfg.get("backend") == "deepseek-harness":
        dsh_cfg = cfg.get("dsh") or {}
        return test_dsh_connection(
            provider=str(dsh_cfg.get("provider") or "workbuddy-global"),
            model=str(dsh_cfg.get("model") or "deepseek-v4.1-flash"),
            custom_path=str(dsh_cfg.get("cli_path") or ""),
            reasoning_effort=str(dsh_cfg.get("reasoning_effort") or ""),
        )
    return test_connection(get_active_profile(cfg))
