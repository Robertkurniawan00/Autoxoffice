"""
AutoXword MCP Client — Connect to external Model Context Protocol (JSON-RPC 2.0) servers
over HTTP/HTTPS or local stdio subprocesses with strict URL & payload guards.
"""

from __future__ import annotations
from dataclasses import dataclass
import json
import subprocess
from typing import Any, Dict
import urllib.parse
import urllib.request


_MAX_RPC_RESPONSE_BYTES = 10 * 1024 * 1024


@dataclass
class McpServerEntry:
    name: str
    transport: str  # http | stdio
    target: str
    enabled: bool = True


def _http_jsonrpc(url: str, method: str, params: Dict[str, Any], req_id: int = 1, timeout: int = 12) -> Dict[str, Any]:
    parsed = urllib.parse.urlparse((url or "").strip())
    if parsed.scheme not in ("http", "https") or not parsed.netloc:
        raise ValueError("MCP HTTP endpoint must use http:// or https://")
    payload = json.dumps({"jsonrpc": "2.0", "id": req_id, "method": method, "params": params}).encode("utf-8")
    req = urllib.request.Request(
        url, data=payload,
        headers={"Content-Type": "application/json", "Accept": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        raw = resp.read(_MAX_RPC_RESPONSE_BYTES + 1)
        if len(raw) > _MAX_RPC_RESPONSE_BYTES:
            raise ValueError("MCP server response exceeded 10 MB limit.")
        return json.loads(raw.decode("utf-8"))


def test_mcp_server(entry: McpServerEntry) -> Dict[str, Any]:
    import os
    import shlex
    if entry.transport == "http":
        init_res = _http_jsonrpc(entry.target, "initialize", {}, req_id=1)
        tools_res = _http_jsonrpc(entry.target, "tools/list", {}, req_id=2)
    else:
        args = shlex.split(entry.target, posix=(os.name != "nt"))
        if not args:
            raise ValueError("Empty stdio MCP command")
        init_req = json.dumps({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {}})
        list_req = json.dumps({"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}})
        proc = subprocess.run(args, input=f"{init_req}\n{list_req}\n", capture_output=True, text=True, timeout=15)
        init_res, tools_res = {}, {}
        for ln in proc.stdout.splitlines():
            ln = ln.strip()
            if not ln.startswith("{"):
                continue
            try:
                obj = json.loads(ln)
                if isinstance(obj, dict) and obj.get("id") == 1:
                    init_res = obj
                elif isinstance(obj, dict) and obj.get("id") == 2:
                    tools_res = obj
            except Exception:
                continue
        if not tools_res:
            raise RuntimeError(proc.stderr.strip() or "No JSON-RPC response from stdio MCP server.")
    tools = (tools_res.get("result") or {}).get("tools") or []
    return {
        "ok": True,
        "server": (init_res.get("result") or {}).get("serverInfo") or {"name": entry.name},
        "tools": [t.get("name", "") for t in tools],
        "tool_count": len(tools),
    }
