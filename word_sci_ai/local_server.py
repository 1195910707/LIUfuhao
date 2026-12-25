# -*- coding: utf-8 -*-
"""Lightweight local HTTP server receiving Ribbon Add-in commands."""

from __future__ import annotations

import json
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Callable, Optional
import threading


def start_command_server(
    port: int,
    on_command: Callable[[str], None],
) -> ThreadingHTTPServer:
    """Start a daemon ThreadingHTTPServer listening on 127.0.0.1:`port`."""

    class _Handler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args) -> None:  # noqa: A002
            return

        def _send_json(self, code: int, payload: dict) -> None:
            body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            self.send_response(code)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def do_GET(self) -> None:
            if self.path.rstrip("/") == "/health":
                self._send_json(200, {"status": "ok"})
            else:
                self._send_json(404, {"error": "not found"})

        def do_POST(self) -> None:
            if self.path.rstrip("/") != "/command":
                self._send_json(404, {"error": "not found"})
                return
            try:
                length = int(self.headers.get("Content-Length", "0"))
                raw = self.rfile.read(length) if length > 0 else b"{}"
                data = json.loads(raw.decode("utf-8"))
                action = str(data.get("action") or "toggle")
                on_command(action)
                self._send_json(200, {"status": "accepted", "action": action})
            except Exception as exc:
                self._send_json(400, {"error": str(exc)})

    server = ThreadingHTTPServer(("127.0.0.1", port), _Handler)
    t = threading.Thread(target=server.serve_forever, daemon=True)
    t.start()
    return server


def send_local_command(port: int, action: str = "toggle", timeout: float = 0.8) -> bool:
    """Send a command to an already-running WordSciAI instance. Returns True if delivered."""
    import requests

    try:
        resp = requests.post(
            f"http://127.0.0.1:{port}/command",
            json={"action": action},
            timeout=timeout,
        )
        return resp.status_code == 200
    except Exception:
        return False
