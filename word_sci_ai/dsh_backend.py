# -*- coding: utf-8 -*-
"""Standalone DeepSeek Harness (`dsh`) auto-detection, model catalog parser, and streaming runner."""

from __future__ import annotations

import json
import os
import re
import shutil
import struct
import subprocess
import tempfile
import threading
import time
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

FALLBACK_OFFICIAL_MODELS: List[Dict[str, Any]] = [
    {"id": "deepseek-flash", "name": "DeepSeek-V4.1-Flash", "legacy": False},
    {"id": "deepseek-v4-pro", "name": "DeepSeek-V4-Pro", "legacy": False},
    {"id": "deepseek-chat", "name": "DeepSeek Chat", "legacy": True},
    {"id": "deepseek-reasoner", "name": "DeepSeek Reasoner", "legacy": True},
]

_ID_RE = re.compile(r"^[a-zA-Z0-9._:/-]{1,96}$")
_PROV_RE = re.compile(r"^[a-zA-Z0-9._-]{1,64}$")
_EFFORT_RE = re.compile(r"^[a-zA-Z0-9_-]{1,24}$")

EFFORT_ORDER = ("off", "minimal", "low", "medium", "high", "xhigh", "max")
EFFORT_LABELS = {
    "default": "默认",
    "off": "关闭 (Off)",
    "minimal": "极简 (Minimal)",
    "low": "低 (Low)",
    "medium": "中 (Medium)",
    "high": "高 (High)",
    "xhigh": "极高 (XHigh)",
    "max": "最大 (Max)",
}


def sanitize_reasoning_effort(raw: str) -> str:
    s = str(raw or "").strip().lower()
    if not s or s == "default":
        return ""
    return s if _EFFORT_RE.match(s) else ""


class DshBackendError(Exception):
    """User-friendly error raised by DeepSeek Harness backend."""


def _sanitize_id(raw: str, fallback: str = "") -> str:
    s = str(raw or "").strip()
    return s if _ID_RE.match(s) else fallback


def _sanitize_provider(raw: str, fallback: str = "") -> str:
    s = str(raw or "").strip()
    return s if _PROV_RE.match(s) else fallback


def _get_dsh_home() -> str:
    return os.environ.get("DSH_HOME") or os.path.join(os.path.expanduser("~"), ".dsh")


def _resolve_desktop_bundle(candidate: str) -> Optional[Dict[str, str]]:
    """Walk up to 5 parent directories to locate DeepSeek Harness electron-direct bundle."""
    if not candidate:
        return None
    try:
        cur = Path(str(candidate).strip().strip('"').strip("'")).resolve()
    except Exception:
        return None
    if not cur.exists():
        return None
    if cur.is_file():
        cur = cur.parent

    cli_rel = Path("dsh") / "node_modules" / "@deepseek-ai" / "dsh-desktop-host" / "lib" / "cli.js"
    for _ in range(6):
        exe_path = cur / "DeepSeek Harness.exe"
        res_dir = cur / "resources"
        dsh_cmd = res_dir / "runtime" / "cli" / "bin" / "dsh.cmd"
        app_asar = res_dir / "app.asar"
        app_unpacked = res_dir / "app.asar.unpacked"
        app_dir = res_dir / "app"

        app_root = None
        if app_asar.exists() and app_asar.is_file():
            app_root = app_asar
        elif (app_unpacked / cli_rel).exists():
            app_root = app_unpacked
        elif (app_dir / cli_rel).exists():
            app_root = app_dir

        if exe_path.exists() and app_root is not None:
            return {
                "mode": "electron-direct",
                "install_dir": str(cur),
                "exe_path": str(exe_path),
                "app_asar_path": str(app_root),
                "cli_js_path": str(app_root / cli_rel),
                "dsh_cmd_path": str(dsh_cmd) if dsh_cmd.exists() else "",
            }
        if cur.parent == cur:
            break
        cur = cur.parent
    return None


def _probe_windows_shortcuts_and_procs() -> List[str]:
    """Quickly check Windows shortcuts and running DeepSeek Harness processes."""
    found: List[str] = []
    if os.name != "nt":
        return found
    ps_cmd = (
        "$ErrorActionPreference='SilentlyContinue'; "
        "Get-Process | Where-Object { $_.ProcessName -match 'DeepSeek|dsh' -and $_.Path } "
        "| Select-Object -ExpandProperty Path -Unique; "
        "$ws = New-Object -ComObject WScript.Shell; "
        "foreach ($lnk in @("
        "\"$env:USERPROFILE\\Desktop\\DeepSeek Harness.lnk\", "
        "\"$env:APPDATA\\Microsoft\\Windows\\Start Menu\\Programs\\DeepSeek Harness.lnk\", "
        "\"$env:APPDATA\\Microsoft\\Windows\\Start Menu\\Programs\\DeepSeek Harness\\DeepSeek Harness.lnk\""
        ")) { if (Test-Path $lnk) { try { $t = $ws.CreateShortcut($lnk).TargetPath; if ($t) { Write-Output $t } } catch {} } }"
    )
    try:
        res = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", ps_cmd],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=3.5,
            creationflags=subprocess.CREATE_NO_WINDOW,
        )
        for line in (res.stdout or "").splitlines():
            p = line.strip()
            if p and p not in found:
                found.append(p)
    except Exception:
        pass
    return found


def detect_dsh(custom_path: str = "") -> Dict[str, Any]:
    """Detect local DeepSeek Harness Desktop / CLI installation."""
    dsh_home = _get_dsh_home()
    patch_path = os.path.join(dsh_home, "profiles", "desktop", "cordis.patch.yml")
    cred_path = os.path.join(dsh_home, ".credentials.yaml")

    candidates: List[str] = []

    def _add(p: str) -> None:
        clean = str(p or "").strip()
        if clean and clean not in candidates:
            candidates.append(clean)

    if custom_path:
        _add(custom_path)
    for name in ("dsh.cmd", "dsh.exe", "dsh"):
        hit = shutil.which(name)
        if hit:
            _add(hit)

    local_app = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local")
    prog_files = os.environ.get("ProgramFiles") or r"C:\Program Files"
    _add(os.path.join(local_app, "Programs", "DeepSeek Harness", "DeepSeek Harness.exe"))
    _add(os.path.join(local_app, "Programs", "@deepseek-ai", "dsh-desktop", "DeepSeek Harness.exe"))
    _add(os.path.join(prog_files, "DeepSeek Harness", "DeepSeek Harness.exe"))
    for drive in ("C:", "D:", "E:", "F:"):
        _add(f"{drive}\\deepseekharness\\DeepSeek Harness.exe")
        _add(f"{drive}\\DeepSeek Harness\\DeepSeek Harness.exe")
        _add(f"{drive}\\dsh\\DeepSeek Harness.exe")
        _add(f"{drive}\\Program Files\\DeepSeek Harness\\DeepSeek Harness.exe")

    for p in _probe_windows_shortcuts_and_procs():
        _add(p)

    resolved: Optional[Dict[str, str]] = None
    for cand in candidates:
        if not os.path.exists(cand):
            continue
        bundle = _resolve_desktop_bundle(cand)
        if bundle:
            resolved = bundle
            break
        resolved = {
            "mode": "cli-binary",
            "install_dir": os.path.dirname(os.path.abspath(cand)),
            "exe_path": "",
            "app_asar_path": "",
            "cli_js_path": "",
            "dsh_cmd_path": os.path.abspath(cand),
        }
        break

    return {
        "installed": resolved is not None,
        "mode": resolved["mode"] if resolved else "missing",
        "install_dir": resolved["install_dir"] if resolved else "",
        "exe_path": resolved["exe_path"] if resolved else "",
        "app_asar_path": resolved["app_asar_path"] if resolved else "",
        "cli_js_path": resolved["cli_js_path"] if resolved else "",
        "dsh_cmd_path": resolved["dsh_cmd_path"] if resolved else "",
        "dsh_home": dsh_home,
        "has_desktop_patch": os.path.exists(patch_path),
        "has_credentials": os.path.exists(cred_path),
    }


def _parse_default_models_from_js(text: str) -> List[Dict[str, Any]]:
    m = re.search(r"const\s+DEFAULT_MODELS\s*=\s*\[([\s\S]*?)\];", text or "")
    if not m:
        return []
    parsed: List[Dict[str, Any]] = []
    seen = set()
    for item in re.finditer(r"\{([\s\S]*?)\}", m.group(1)):
        body = item.group(1)
        id_m = re.search(r"""\bid\s*:\s*["']([^"']+)["']""", body)
        if not id_m:
            continue
        mid = _sanitize_id(id_m.group(1))
        if not mid or mid in seen:
            continue
        seen.add(mid)
        name_m = re.search(r"""\bname\s*:\s*["']([^"']+)["']""", body)
        parsed.append(
            {
                "id": mid,
                "name": (name_m.group(1).strip() if name_m else mid),
                "legacy": False,
            }
        )
    return parsed


def read_native_dsh_official_models(app_asar_path: str) -> List[Dict[str, Any]]:
    """Read built-in official DEFAULT_MODELS from app.asar without third-party dependencies."""
    fp = str(app_asar_path or "").strip()
    if not fp or not os.path.exists(fp):
        return []
    try:
        if os.path.isdir(fp):
            idx_path = os.path.join(
                fp, "dsh", "node_modules", "@deepseek-ai", "dsh-llm-deepseek", "lib", "index.js"
            )
            if not os.path.exists(idx_path):
                return []
            with open(idx_path, "r", encoding="utf-8", errors="replace") as f:
                return _parse_default_models_from_js(f.read(12000))

        with open(fp, "rb") as f:
            hdr = f.read(16)
            if len(hdr) < 16:
                return []
            header_size = struct.unpack("<I", hdr[4:8])[0]
            json_len = struct.unpack("<I", hdr[12:16])[0]
            if not json_len or json_len > 32 * 1024 * 1024:
                return []
            header_bytes = f.read(json_len)
            if len(header_bytes) < json_len:
                return []
            tree = json.loads(header_bytes.decode("utf-8"))
            node: Any = tree
            for seg in ("dsh", "node_modules", "@deepseek-ai", "dsh-llm-deepseek", "lib", "index.js"):
                node = (node or {}).get("files", {}).get(seg)
            if not node or not node.get("size"):
                return []
            base_offset = 8 + header_size
            read_len = min(int(node["size"]), 12000)
            f.seek(base_offset + int(node["offset"]))
            slice_bytes = f.read(read_len)
            return _parse_default_models_from_js(slice_bytes.decode("utf-8", errors="replace"))
    except Exception:
        return []


def load_dsh_model_catalog(detected: Optional[Dict[str, Any]] = None, custom_path: str = "") -> Dict[str, Any]:
    """Parse all non-secret model definitions from DeepSeek Harness Desktop profile."""
    det = detected or detect_dsh(custom_path=custom_path)
    dsh_home = det.get("dsh_home") or _get_dsh_home()
    patch_path = os.path.join(dsh_home, "profiles", "desktop", "cordis.patch.yml")

    models: List[Dict[str, Any]] = []
    seen = set()
    desktop_default = {"provider": "", "model": ""}

    def _push(item: Dict[str, Any]) -> Optional[Dict[str, Any]]:
        key = f"{item['provider']}::{item['id']}"
        if not item["provider"] or not item["id"] or key in seen:
            return None
        seen.add(key)
        item["key"] = key
        models.append(item)
        return item

    if os.path.exists(patch_path):
        try:
            with open(patch_path, "r", encoding="utf-8", errors="replace") as f:
                lines = f.read().splitlines()

            top_id = ""
            pi_provider = ""
            pi_display = ""
            wb_region = ""
            cur_model: Optional[Dict[str, Any]] = None
            in_pi_efforts = False
            in_wb_reasoning = False
            in_wb_sup_efforts = False

            for ln in lines:
                top_m = re.match(r"^- id:\s*([^\s#]+)", ln)
                if top_m:
                    top_id = top_m.group(1).strip()
                    pi_provider = ""
                    pi_display = ""
                    wb_region = ""
                    cur_model = None
                    in_pi_efforts = False
                    in_wb_reasoning = False
                    in_wb_sup_efforts = False
                    continue

                if top_id == "agent-default-model":
                    pm = re.match(r"""^\s+provider:\s*["']?([^"'\s#]+)["']?""", ln)
                    if pm:
                        desktop_default["provider"] = _sanitize_provider(pm.group(1))
                    mm = re.match(r"""^\s+model:\s*["']?([^"'\s#]+)["']?""", ln)
                    if mm:
                        desktop_default["model"] = _sanitize_id(mm.group(1))
                    continue

                if top_id == "llm-pi-ai":
                    prov_m = re.match(r"^      ([A-Za-z0-9_.-]+):\s*$", ln)
                    if prov_m:
                        pi_provider = _sanitize_provider(prov_m.group(1))
                        pi_display = pi_provider
                        cur_model = None
                        in_pi_efforts = False
                        continue
                    disp_m = re.match(r"""^        displayName:\s*["']?([^"'\r\n]+?)["']?\s*$""", ln)
                    if disp_m and pi_provider:
                        pi_display = disp_m.group(1).strip()
                        continue
                    id_m = re.match(r"""^          - id:\s*["']?([^"'\s]+)["']?""", ln)
                    if id_m and pi_provider:
                        mid = _sanitize_id(id_m.group(1))
                        in_pi_efforts = False
                        if mid:
                            cur_model = _push(
                                {
                                    "provider": pi_provider,
                                    "provider_label": pi_display,
                                    "id": mid,
                                    "name": mid,
                                    "free": bool(re.search(r"free", mid, re.I)),
                                    "multiplier": None,
                                    "source": "llm-pi-ai",
                                    "is_official": False,
                                    "supported_efforts": [],
                                    "default_effort": "",
                                }
                            )
                        else:
                            cur_model = None
                        continue
                    if cur_model is not None:
                        if in_pi_efforts:
                            eff_m = re.match(r"^              ([a-zA-Z0-9_-]+):\s*\S+", ln)
                            if eff_m:
                                eff_k = sanitize_reasoning_effort(eff_m.group(1))
                                if eff_k and eff_k not in cur_model["supported_efforts"]:
                                    cur_model["supported_efforts"].append(eff_k)
                                continue
                            if ln.strip() and (len(ln) - len(ln.lstrip(" "))) <= 12:
                                in_pi_efforts = False
                        if re.match(r"^            reasoningEfforts:\s*false\s*$", ln):
                            cur_model["supported_efforts"] = []
                            in_pi_efforts = False
                            continue
                        if re.match(r"^            reasoningEfforts:\s*$", ln):
                            in_pi_efforts = True
                            continue
                        name_m = re.match(r"""^            name:\s*["']?([^"'\r\n]+?)["']?\s*$""", ln)
                        if name_m:
                            cur_model["name"] = name_m.group(1).strip()
                    continue

                if top_id == "dsh-connect-workbuddy":
                    if re.match(r"^      global:\s*$", ln):
                        wb_region = "workbuddy-global"
                        cur_model = None
                        in_wb_reasoning = False
                        in_wb_sup_efforts = False
                        continue
                    if re.match(r"^      cn:\s*$", ln):
                        wb_region = "workbuddy"
                        cur_model = None
                        in_wb_reasoning = False
                        in_wb_sup_efforts = False
                        continue
                    id_m = re.match(r"""^          - id:\s*["']?([^"'\s]+)["']?""", ln)
                    if id_m and wb_region:
                        mid = _sanitize_id(id_m.group(1))
                        in_wb_reasoning = False
                        in_wb_sup_efforts = False
                        if mid:
                            cur_model = _push(
                                {
                                    "provider": wb_region,
                                    "provider_label": "WorkBuddy(国内)" if wb_region == "workbuddy" else "WorkBuddy(国际)",
                                    "id": mid,
                                    "name": mid,
                                    "free": bool(re.search(r"free", mid, re.I)),
                                    "multiplier": None,
                                    "source": "dsh-connect-workbuddy",
                                    "is_official": False,
                                    "supported_efforts": [],
                                    "default_effort": "",
                                    "can_disable_thinking": False,
                                }
                            )
                        else:
                            cur_model = None
                        continue
                    if cur_model is not None:
                        if in_wb_reasoning:
                            indent = len(ln) - len(ln.lstrip(" ")) if ln.strip() else 99
                            if ln.strip() and indent <= 12:
                                in_wb_reasoning = False
                                in_wb_sup_efforts = False
                            else:
                                if in_wb_sup_efforts:
                                    sup_m = re.match(r"^                -\s+([a-zA-Z0-9_-]+)\s*$", ln)
                                    if sup_m:
                                        eff_k = sanitize_reasoning_effort(sup_m.group(1))
                                        if eff_k and eff_k not in cur_model["supported_efforts"]:
                                            cur_model["supported_efforts"].append(eff_k)
                                        continue
                                    if ln.strip() and indent <= 14:
                                        in_wb_sup_efforts = False
                                if re.match(r"^              supportedEfforts:\s*$", ln):
                                    in_wb_sup_efforts = True
                                    continue
                                def_m = re.match(r"^              defaultEffort:\s*([a-zA-Z0-9_-]+)", ln)
                                if def_m:
                                    cur_model["default_effort"] = sanitize_reasoning_effort(def_m.group(1))
                                    continue
                                if re.match(r"^              canDisableThinking:\s*true\b", ln):
                                    cur_model["can_disable_thinking"] = True
                                    continue
                                continue
                        if re.match(r"^            reasoning:\s*$", ln):
                            in_wb_reasoning = True
                            in_wb_sup_efforts = False
                            continue
                        name_m = re.match(r"""^            name:\s*["']?([^"'\r\n]+?)["']?\s*$""", ln)
                        if name_m:
                            cur_model["name"] = name_m.group(1).strip()
                        cm = re.match(r"^            creditMultiplier:\s*([0-9.]+)", ln)
                        if cm:
                            try:
                                mult = float(cm.group(1))
                                cur_model["multiplier"] = mult
                                cur_model["free"] = mult == 0.0
                            except ValueError:
                                pass
        except Exception:
            pass

    # Append built-in DeepSeek official account models
    native_official = read_native_dsh_official_models(det.get("app_asar_path", ""))
    official_specs: List[Dict[str, Any]] = []
    seen_off = set()
    for spec in native_official + FALLBACK_OFFICIAL_MODELS:
        oid = _sanitize_id(spec.get("id", ""))
        if oid and oid not in seen_off:
            seen_off.add(oid)
            official_specs.append(
                {
                    "id": oid,
                    "name": str(spec.get("name") or oid).strip(),
                    "legacy": bool(spec.get("legacy")),
                }
            )

    for spec in official_specs:
        _push(
            {
                "provider": "deepseek-account",
                "provider_label": "DeepSeek 官方账号",
                "id": spec["id"],
                "name": spec["name"],
                "free": False,
                "multiplier": None,
                "source": "official",
                "is_official": True,
                "is_legacy": spec["legacy"],
                "supported_efforts": ["off", "low", "high", "max"],
                "default_effort": "",
            }
        )

    def _sort_efforts(effs: List[str]) -> List[str]:
        order_idx = {k: i for i, k in enumerate(EFFORT_ORDER)}
        uniq = list(dict.fromkeys(effs))
        return sorted(uniq, key=lambda x: (order_idx.get(x, 99), x))

    for m in models:
        effs = list(m.get("supported_efforts") or [])
        if m.get("can_disable_thinking") and effs and "off" not in effs:
            effs.insert(0, "off")
        m["supported_efforts"] = _sort_efforts(effs)
        m.setdefault("default_effort", "")

    def _sort_key(m: Dict[str, Any]) -> Tuple[int, float, str]:
        if m["free"] and not m["is_official"]:
            tier = 0 if m["provider"] == "workbuddy-global" else 1
        elif not m["is_official"] and m["source"] == "llm-pi-ai":
            tier = 2
        elif not m["is_official"] and m["multiplier"] is not None and m["multiplier"] <= 0.15:
            tier = 3
        elif not m["is_official"]:
            tier = 4
        elif not m.get("is_legacy"):
            tier = 5
        else:
            tier = 6
        mult = m["multiplier"] if m["multiplier"] is not None else 9999.0
        return (tier, mult, m["name"].lower())

    models.sort(key=_sort_key)

    for m in models:
        if m["free"] and not m["is_official"]:
            prefix = "[免费 0x] "
        elif m["multiplier"] is not None:
            prefix = f"[{m['multiplier']:g}x] "
        elif m["is_official"]:
            prefix = "[官方] "
        else:
            prefix = ""
        m["display_label"] = f"{prefix}{m['name']} · {m['provider_label']}"

    prov_map: Dict[str, Dict[str, Any]] = {}
    for m in models:
        pid = m["provider"]
        if pid not in prov_map:
            prov_map[pid] = {
                "id": pid,
                "label": m["provider_label"],
                "total_count": 0,
                "free_count": 0,
            }
        prov_map[pid]["total_count"] += 1
        if m["free"]:
            prov_map[pid]["free_count"] += 1

    return {
        "detected": det,
        "providers": list(prov_map.values()),
        "models": models,
        "free_count": sum(1 for m in models if m["free"] and not m["is_official"]),
        "desktop_default": desktop_default,
    }


def _split_cordis_patch_entries(yaml_text: str) -> Dict[str, List[str]]:
    entries: Dict[str, List[str]] = {}
    cur_id = ""
    cur_lines: List[str] = []
    for ln in (yaml_text or "").splitlines():
        m = re.match(r"^- id:\s*([^\s#]+)", ln)
        if m:
            if cur_id:
                entries[cur_id] = cur_lines
            cur_id = m.group(1).strip()
            cur_lines = [ln]
        elif cur_id:
            cur_lines.append(ln)
    if cur_id:
        entries[cur_id] = cur_lines
    return entries


def build_dsh_overlay_yaml(
    provider: str, model: str, dsh_home: str = "", reasoning_effort: str = ""
) -> str:
    """Build LF-only Cordis patch overlay YAML for `dsh --profile headless --patch <file>`."""
    eff_provider = _sanitize_provider(provider, "deepseek-account")
    eff_model = _sanitize_id(model, "deepseek-flash")
    eff_effort = sanitize_reasoning_effort(reasoning_effort)
    home_dir = dsh_home or _get_dsh_home()

    lines = [
        "- id: authorization",
        "  disabled: false",
        "- id: credentials",
        "  disabled: false",
    ]

    patch_path = os.path.join(home_dir, "profiles", "desktop", "cordis.patch.yml")
    desktop_entries: Dict[str, List[str]] = {}
    if os.path.exists(patch_path):
        try:
            with open(patch_path, "r", encoding="utf-8", errors="replace") as f:
                desktop_entries = _split_cordis_patch_entries(f.read())
        except Exception:
            desktop_entries = {}

    if eff_provider == "deepseek-account":
        acc_lines = [
            "- id: deepseek-account",
            "  disabled: false",
            "  config:",
            "    desktopPlatform: win32",
        ]
        if eff_effort in ("off", "low", "high", "max"):
            acc_lines.append(f"    reasoningEffort: {eff_effort}")
        lines.extend(acc_lines)
    elif eff_provider in ("workbuddy", "workbuddy-global"):
        wb_lines = desktop_entries.get("dsh-connect-workbuddy")
        wb_index = Path(home_dir) / "profiles" / "desktop" / "node_modules" / "dsh-connect-workbuddy" / "lib" / "index.js"
        if wb_lines and wb_index.exists():
            wb_uri = wb_index.resolve().as_uri()
            lines.append("- insert:")
            for ln in wb_lines:
                if re.match(r"""^  name:\s*["']?dsh-connect-workbuddy["']?\s*$""", ln):
                    lines.append(f'      name: "{wb_uri}"')
                else:
                    lines.append("    " + ln)
    elif eff_provider in ("qoder", "dsh-connect-qoder"):
        q_lines = desktop_entries.get("dsh-connect-qoder")
        q_index = Path(home_dir) / "profiles" / "desktop" / "node_modules" / "@dmh2002" / "dsh-connect-qoder" / "lib" / "index.js"
        if q_lines and q_index.exists():
            q_uri = q_index.resolve().as_uri()
            lines.append("- insert:")
            for ln in q_lines:
                if re.match(r"""^  name:\s*["']?@dmh2002/dsh-connect-qoder["']?\s*$""", ln):
                    lines.append(f'      name: "{q_uri}"')
                else:
                    lines.append("    " + ln)
    else:
        pi_lines = desktop_entries.get("llm-pi-ai")
        if pi_lines and any(
            re.match(rf"^      {re.escape(eff_provider)}:\s*$", ln) for ln in pi_lines
        ):
            lines.extend(pi_lines)

    adm_lines = [
        "- id: agent-default-model",
        "  config:",
        f"    provider: {eff_provider}",
        f"    model: {eff_model}",
    ]
    if eff_effort:
        adm_lines.append(f"    reasoningEffort: {eff_effort}")
    lines.extend(adm_lines)
    return "\n".join(lines) + "\n"


def build_dsh_env(provider: str, detected: Dict[str, Any]) -> Dict[str, str]:
    """Build proxy-safe environment for DeepSeek Harness subprocess."""
    env = dict(os.environ)
    if detected.get("mode") == "electron-direct":
        env["ELECTRON_RUN_AS_NODE"] = "1"

    existing = env.get("NO_PROXY") or env.get("no_proxy") or ""
    parts = [s.strip() for s in existing.split(",") if s.strip()]
    for host in ("127.0.0.1", "localhost", "::1"):
        if host not in parts:
            parts.insert(0, host)
    merged = ",".join(parts)
    env["NO_PROXY"] = merged
    env["no_proxy"] = merged

    if provider == "workbuddy":
        for k in (
            "HTTP_PROXY",
            "HTTPS_PROXY",
            "http_proxy",
            "https_proxy",
            "ALL_PROXY",
            "all_proxy",
            "NODE_USE_ENV_PROXY",
        ):
            env.pop(k, None)
    return env


def _kill_process_tree(pid: int) -> None:
    if pid <= 0:
        return
    try:
        if os.name == "nt":
            subprocess.run(
                ["taskkill", "/PID", str(pid), "/T", "/F"],
                capture_output=True,
                timeout=4,
                creationflags=subprocess.CREATE_NO_WINDOW,
            )
    except Exception:
        pass


def _format_messages_for_dsh(messages: List[Dict[str, str]]) -> str:
    sys_parts: List[str] = []
    user_parts: List[str] = []
    for msg in messages:
        role = msg.get("role", "user")
        content = str(msg.get("content") or "").strip()
        if not content:
            continue
        if role == "system":
            sys_parts.append(content)
        else:
            user_parts.append(content)

    header = (
        "[SYSTEM INSTRUCTION — PURE TEXT MODE: Do NOT call any tools, read files, "
        "search workspace, or run commands. Respond directly with the requested output only.]"
    )
    sections = [header]
    if sys_parts:
        sections.append("\n\n".join(sys_parts))
    if user_parts:
        sections.append("\n\n".join(user_parts))
    return "\n\n---\n\n".join(sections)


def stream_dsh_completion(
    provider: str,
    model: str,
    messages: List[Dict[str, str]],
    on_chunk: Optional[Callable[[str], None]] = None,
    cancel_event: Optional[threading.Event] = None,
    on_reasoning_hint: Optional[Callable[[], None]] = None,
    custom_path: str = "",
    timeout: int = 180,
    reasoning_effort: str = "",
) -> str:
    """Execute a single pure-text turn via DeepSeek Harness headless CLI and stream output."""
    det = detect_dsh(custom_path=custom_path)
    if not det.get("installed"):
        raise DshBackendError(
            "未检测到本地 DeepSeek Harness 客户端，请确认已安装 DeepSeek Harness 或切换为 OpenAI 兼容 API。"
        )

    eff_provider = _sanitize_provider(provider, "workbuddy-global")
    eff_model = _sanitize_id(model, "deepseek-v4.1-flash")
    dsh_home = det.get("dsh_home") or _get_dsh_home()

    overlay_yaml = build_dsh_overlay_yaml(
        eff_provider,
        eff_model,
        dsh_home=dsh_home,
        reasoning_effort=reasoning_effort,
    )
    tmp_fd, tmp_path = tempfile.mkstemp(prefix="wsa_dsh_", suffix=".yml")
    os.close(tmp_fd)

    proc: Optional[subprocess.Popen] = None
    stderr_lines: List[str] = []
    collected: List[str] = []
    final_text = ""
    err_msg = ""
    reasoning_notified = False
    timed_out = False
    done_flag = threading.Event()

    try:
        with open(tmp_path, "w", encoding="utf-8", newline="\n") as f:
            f.write(overlay_yaml)

        dsh_args = [
            "--profile",
            "headless",
            "--patch",
            tmp_path,
            "--json",
            "--permission-mode",
            "read-only",
            "--approval-policy",
            "never",
            "-",
        ]
        if det["mode"] == "electron-direct":
            cmd = [det["exe_path"], "--expose-internals", det["cli_js_path"], *dsh_args]
        else:
            cmd = [det["dsh_cmd_path"], *dsh_args]

        env = build_dsh_env(eff_provider, det)
        prompt_text = _format_messages_for_dsh(messages)

        proc = subprocess.Popen(
            cmd,
            cwd=tempfile.gettempdir(),
            env=env,
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            creationflags=subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0,
        )

        def _drain_stderr() -> None:
            if proc is None or proc.stderr is None:
                return
            try:
                for raw in proc.stderr:
                    txt = raw.decode("utf-8", errors="replace").strip()
                    if txt:
                        stderr_lines.append(txt)
                        if len(stderr_lines) > 30:
                            stderr_lines.pop(0)
            except Exception:
                pass

        def _watchdog() -> None:
            nonlocal timed_out
            deadline = time.monotonic() + max(15, int(timeout))
            while not done_flag.is_set():
                if cancel_event is not None and cancel_event.is_set():
                    if proc is not None and proc.poll() is None:
                        _kill_process_tree(proc.pid)
                    return
                if time.monotonic() >= deadline:
                    timed_out = True
                    if proc is not None and proc.poll() is None:
                        _kill_process_tree(proc.pid)
                    return
                done_flag.wait(0.2)

        threading.Thread(target=_drain_stderr, daemon=True).start()
        threading.Thread(target=_watchdog, daemon=True).start()

        if proc.stdin is not None:
            proc.stdin.write(prompt_text.encode("utf-8"))
            proc.stdin.close()

        if proc.stdout is not None:
            for raw_line in proc.stdout:
                if cancel_event is not None and cancel_event.is_set():
                    break
                line = raw_line.decode("utf-8", errors="replace").strip()
                if not line or not line.startswith("{"):
                    continue
                try:
                    ev = json.loads(line)
                except json.JSONDecodeError:
                    continue
                etype = ev.get("type")
                if etype == "thinking":
                    if not reasoning_notified:
                        reasoning_notified = True
                        if on_reasoning_hint:
                            on_reasoning_hint()
                elif etype == "text" and ev.get("text"):
                    collected.append(str(ev["text"]))
                    if on_chunk:
                        on_chunk("".join(collected))
                elif etype == "status":
                    reason = ev.get("reason") or {}
                    if reason.get("kind") == "error":
                        err_info = reason.get("error") or {}
                        if err_info.get("message"):
                            err_msg = str(err_info["message"])
                elif etype == "final":
                    if isinstance(ev.get("text"), str) and ev["text"]:
                        final_text = ev["text"]
                    reason = ev.get("reason") or {}
                    if reason.get("kind") == "error":
                        err_info = reason.get("error") or {}
                        if err_info.get("message"):
                            err_msg = str(err_info["message"])
                    break

        done_flag.set()
        if proc.poll() is None:
            try:
                proc.wait(timeout=0.5)
            except Exception:
                _kill_process_tree(proc.pid)

    except DshBackendError:
        raise
    except Exception as exc:
        raise DshBackendError(f"调用 DeepSeek Harness 失败: {exc}") from exc
    finally:
        done_flag.set()
        if proc is not None and proc.poll() is None:
            _kill_process_tree(proc.pid)
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except Exception:
            pass

    if cancel_event is not None and cancel_event.is_set():
        return "".join(collected) or final_text

    if timed_out:
        raise DshBackendError(f"DeepSeek Harness 响应超时（超过 {timeout} 秒）。")

    result_text = (final_text or "".join(collected)).strip()
    if err_msg and not result_text:
        raise DshBackendError(f"DeepSeek Harness 模型返回错误: {err_msg}")
    if not result_text:
        tail_err = " | ".join(stderr_lines[-3:]) if stderr_lines else "未返回文本内容"
        raise DshBackendError(f"DeepSeek Harness 未返回有效结果: {tail_err}")
    return result_text


def test_dsh_connection(
    provider: str, model: str, custom_path: str = "", reasoning_effort: str = ""
) -> Tuple[bool, str]:
    """Run a minimal pure-text ping against DeepSeek Harness to verify model availability."""
    t0 = time.perf_counter()
    try:
        reply = stream_dsh_completion(
            provider=provider,
            model=model,
            messages=[{"role": "user", "content": "Reply with OK only. Do not call any tools."}],
            custom_path=custom_path,
            timeout=45,
            reasoning_effort=reasoning_effort,
        )
        elapsed = int((time.perf_counter() - t0) * 1000)
        return True, f"连接成功 ({elapsed} ms) · 模型响应: {reply[:40]}"
    except Exception as exc:
        return False, str(exc)
