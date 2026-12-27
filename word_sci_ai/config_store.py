# -*- coding: utf-8 -*-
"""Configuration persistence for WordSciAI."""

from __future__ import annotations

import copy
import json
import os
from typing import Any, Dict, List

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")

DEFAULT_PROFILES: List[Dict[str, Any]] = [
    {
        "id": "deepseek",
        "name": "DeepSeek (官方)",
        "base_url": "https://api.deepseek.com/v1",
        "api_key": "",
        "model": "deepseek-chat",
        "temperature": 0.3,
        "reasoning_effort": "default",
        "timeout": 120,
    },
    {
        "id": "openai",
        "name": "OpenAI / 兼容中转",
        "base_url": "https://api.openai.com/v1",
        "api_key": "",
        "model": "gpt-4o",
        "temperature": 0.3,
        "reasoning_effort": "default",
        "timeout": 120,
    },
    {
        "id": "siliconflow",
        "name": "硅基流动 (SiliconFlow)",
        "base_url": "https://api.siliconflow.cn/v1",
        "api_key": "",
        "model": "Qwen/Qwen2.5-72B-Instruct",
        "temperature": 0.3,
        "reasoning_effort": "default",
        "timeout": 120,
    },
    {
        "id": "custom",
        "name": "自定义 OpenAI 兼容 / 本地 Ollama",
        "base_url": "http://127.0.0.1:11434/v1",
        "api_key": "ollama",
        "model": "qwen2.5:14b",
        "temperature": 0.3,
        "reasoning_effort": "default",
        "timeout": 180,
    },
]

DEFAULT_CONFIG: Dict[str, Any] = {
    "backend": "deepseek-harness",
    "dsh": {
        "provider": "workbuddy-global",
        "model": "deepseek-v4.1-flash",
        "reasoning_effort": "default",
        "cli_path": "",
        "timeout": 180,
    },
    "active_profile_id": "deepseek",
    "profiles": copy.deepcopy(DEFAULT_PROFILES),
    "glossary": [],
    "ui": {
        "dock_to_word": True,
        "sidebar_width": 450,
        "attach_summary_comment": False,
        "default_level": "standard",
        "default_section": "general",
    },
    "server_port": 18765,
}


def normalize_chat_completions_url(base_url: str) -> str:
    """Normalize a user-provided OpenAI-compatible base URL to the /chat/completions endpoint."""
    url = (base_url or "").strip().rstrip("/")
    if not url:
        return ""
    if url.endswith("/chat/completions"):
        return url
    if url.endswith("/v1"):
        return f"{url}/chat/completions"
    return f"{url}/v1/chat/completions"


def _merge_defaults(loaded: Dict[str, Any]) -> Dict[str, Any]:
    cfg = copy.deepcopy(DEFAULT_CONFIG)
    if not isinstance(loaded, dict):
        return cfg

    if loaded.get("backend") in ("deepseek-harness", "openai-api"):
        cfg["backend"] = loaded["backend"]

    if isinstance(loaded.get("dsh"), dict):
        dsh_loaded = loaded["dsh"]
        cfg["dsh"]["provider"] = str(dsh_loaded.get("provider") or cfg["dsh"]["provider"]).strip()
        cfg["dsh"]["model"] = str(dsh_loaded.get("model") or cfg["dsh"]["model"]).strip()
        cfg["dsh"]["reasoning_effort"] = (
            str(dsh_loaded.get("reasoning_effort") or "default").strip().lower() or "default"
        )
        cfg["dsh"]["cli_path"] = str(dsh_loaded.get("cli_path") or "").strip()
        cfg["dsh"]["timeout"] = max(30, min(600, int(dsh_loaded.get("timeout", 180))))

    if isinstance(loaded.get("active_profile_id"), str) and loaded["active_profile_id"]:
        cfg["active_profile_id"] = loaded["active_profile_id"]

    if isinstance(loaded.get("profiles"), list) and loaded["profiles"]:
        merged_profiles: List[Dict[str, Any]] = []
        for idx, p in enumerate(loaded["profiles"]):
            if not isinstance(p, dict):
                continue
            merged_profiles.append(
                {
                    "id": str(p.get("id") or f"profile_{idx}"),
                    "name": str(p.get("name") or f"配置 {idx + 1}"),
                    "base_url": str(p.get("base_url") or ""),
                    "api_key": str(p.get("api_key") or ""),
                    "model": str(p.get("model") or ""),
                    "temperature": float(p.get("temperature", 0.3)),
                    "reasoning_effort": (
                        str(p.get("reasoning_effort") or "default").strip().lower() or "default"
                    ),
                    "timeout": int(p.get("timeout", 120)),
                }
            )
        if merged_profiles:
            cfg["profiles"] = merged_profiles

    if isinstance(loaded.get("glossary"), list):
        cfg["glossary"] = [
            str(term).strip() for term in loaded["glossary"] if str(term).strip()
        ]

    if isinstance(loaded.get("ui"), dict):
        ui_loaded = loaded["ui"]
        cfg["ui"]["dock_to_word"] = bool(
            ui_loaded.get("dock_to_word", cfg["ui"]["dock_to_word"])
        )
        cfg["ui"]["sidebar_width"] = max(
            360, min(720, int(ui_loaded.get("sidebar_width", cfg["ui"]["sidebar_width"])))
        )
        cfg["ui"]["attach_summary_comment"] = bool(
            ui_loaded.get("attach_summary_comment", cfg["ui"]["attach_summary_comment"])
        )
        if ui_loaded.get("default_level") in ("minimal", "standard", "deep", "concise"):
            cfg["ui"]["default_level"] = ui_loaded["default_level"]
        if ui_loaded.get("default_section") in (
            "general",
            "abstract",
            "introduction",
            "methods",
            "results",
            "discussion",
            "conclusion",
        ):
            cfg["ui"]["default_section"] = ui_loaded["default_section"]

    if isinstance(loaded.get("server_port"), int) and 1024 <= loaded["server_port"] <= 65535:
        cfg["server_port"] = loaded["server_port"]

    return cfg


def load_config(config_path: str = CONFIG_PATH) -> Dict[str, Any]:
    """Load config from UTF-8 JSON file, falling back to defaults if missing or invalid."""
    if not os.path.exists(config_path):
        return copy.deepcopy(DEFAULT_CONFIG)
    try:
        with open(config_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return _merge_defaults(data)
    except Exception:
        return copy.deepcopy(DEFAULT_CONFIG)


def save_config(cfg: Dict[str, Any], config_path: str = CONFIG_PATH) -> None:
    """Persist config as UTF-8 (no BOM) JSON."""
    os.makedirs(os.path.dirname(os.path.abspath(config_path)), exist_ok=True)
    normalized = _merge_defaults(cfg)
    with open(config_path, "w", encoding="utf-8") as f:
        json.dump(normalized, f, ensure_ascii=False, indent=2)


def get_active_profile(cfg: Dict[str, Any]) -> Dict[str, Any]:
    """Return the currently active API profile."""
    profiles = cfg.get("profiles") or DEFAULT_PROFILES
    active_id = cfg.get("active_profile_id")
    for p in profiles:
        if p.get("id") == active_id:
            return p
    return profiles[0]
