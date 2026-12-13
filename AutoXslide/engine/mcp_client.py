"""
AutoXslide MCP Client — Connect to external Model Context Protocol (JSON-RPC 2.0) servers
over HTTP/HTTPS or local stdio subprocesses with strict URL & payload guards.
"""

from __future__ import annotations
from dataclasses import dataclass
import json
import os
import shlex
import subprocess
from typing import Any, Dict, Tuple
import urllib.parse
import urllib.request


_MAX_RPC_RESPONSE_BYTES = 10 * 1024 * 1024


@dataclass
class McpServerEntry:
    name: str
    transport: str  # http | stdio
    target: str     # URL or command
    enabled: bool = True
    bearer_token: str = ""


def _http_jsonrpc(
    url: str, method: str, params: Dict[str, Any], req_id: int = 1, timeout: int = 12, bearer_token: str = "",
) -> Dict[str, Any]:
    parsed = urllib.parse.urlparse((url or "").strip())
    if parsed.scheme not in ("http", "https") or not parsed.netloc:
        raise ValueError("MCP HTTP endpoint must use http:// or https://")
    payload = json.dumps({"jsonrpc": "2.0", "id": req_id, "method": method, "params": params}).encode("utf-8")
    hdrs = {"Content-Type": "application/json", "Accept": "application/json"}
    if bearer_token:
        hdrs["Authorization"] = f"Bearer {bearer_token.strip()}"
    req = urllib.request.Request(url, data=payload, headers=hdrs, method="POST")
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        raw = resp.read(_MAX_RPC_RESPONSE_BYTES + 1)
        if len(raw) > _MAX_RPC_RESPONSE_BYTES:
            raise ValueError("MCP server response exceeded 10 MB limit.")
        return json.loads(raw.decode("utf-8"))


def _stdio_jsonrpc(cmd_str: str, method: str, params: Dict[str, Any], timeout: int = 15) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    args = shlex.split(cmd_str, posix=(os.name != "nt"))
    if not args:
        raise ValueError("Empty stdio MCP command")
    init_req = json.dumps({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {}})
    call_req = json.dumps({"jsonrpc": "2.0", "id": 2, "method": method, "params": params})
    proc = subprocess.run(
        args,
        input=f"{init_req}\n{call_req}\n",
        capture_output=True,
        text=True,
        timeout=timeout,
    )
    msgs = []
    for ln in proc.stdout.splitlines():
        s = ln.strip()
        if s.startswith("{"):
            try:
                msgs.append(json.loads(s))
            except Exception:
                pass
    if not msgs:
        raise RuntimeError(proc.stderr.strip() or "No JSON-RPC response from stdio MCP server.")
    by_id = {m.get("id"): m for m in msgs if isinstance(m, dict)}
    return by_id.get(1, msgs[0]), by_id.get(2, msgs[-1])


def test_mcp_server(entry: McpServerEntry) -> Dict[str, Any]:
    if entry.transport == "http":
        init_res = _http_jsonrpc(entry.target, "initialize", {}, req_id=1, bearer_token=entry.bearer_token)
        tools_res = _http_jsonrpc(entry.target, "tools/list", {}, req_id=2, bearer_token=entry.bearer_token)
    else:
        init_res, tools_res = _stdio_jsonrpc(entry.target, "tools/list", {})
    tools = (tools_res.get("result") or {}).get("tools") or []
    return {
        "ok": True,
        "server": (init_res.get("result") or {}).get("serverInfo") or {"name": entry.name},
        "tools": [t.get("name", "") for t in tools],
        "tool_count": len(tools),
    }
