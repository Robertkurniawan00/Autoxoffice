"""
AutoXsheet Enhanced MCP Client — Pure-Python JSON-RPC 2.0 Client.
Connects seamlessly to:
1. Built-in AutoXsheet Enhanced MCP Server (in-process)
2. External Stdio MCP Servers (command + args)
3. External HTTP JSON-RPC MCP Servers (http://.../mcp)
"""

from __future__ import annotations
import json
import subprocess
from typing import Any, Dict, List, Optional
import urllib.parse
import urllib.request

from .mcp_server import AutoXsheetMCPServer

_MAX_MCP_HTTP_BYTES = 10 * 1024 * 1024


def _http_jsonrpc(url: str, payload: Dict[str, Any], timeout: float = 10.0) -> Dict[str, Any]:
    parsed = urllib.parse.urlparse((url or "").strip())
    if parsed.scheme.lower() not in ("http", "https") or not parsed.netloc:
        raise ValueError("HTTP MCP URL must use http:// or https://.")
    req = urllib.request.Request(
        url.strip(),
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json", "Accept": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        raw = resp.read(_MAX_MCP_HTTP_BYTES + 1)
        if len(raw) > _MAX_MCP_HTTP_BYTES:
            raise ValueError("HTTP MCP response exceeded 10 MB safety limit.")
        return json.loads(raw.decode("utf-8"))


def _stdio_jsonrpc(command: str, args: List[str], requests: List[Dict[str, Any]], timeout: float = 15.0) -> List[Dict[str, Any]]:
    stdin_blob = "\n".join(json.dumps(r) for r in requests) + "\n"
    proc = subprocess.run(
        [command, *args],
        input=stdin_blob,
        text=True,
        capture_output=True,
        timeout=timeout,
    )
    if proc.returncode != 0 and not proc.stdout.strip():
        raise RuntimeError(proc.stderr.strip() or f"MCP process exited with code {proc.returncode}")
    responses: List[Dict[str, Any]] = []
    for line in proc.stdout.splitlines():
        s = line.strip()
        if s.startswith("{"):
            try:
                responses.append(json.loads(s))
            except Exception:
                continue
    return responses


def mcp_list_tools(server_cfg: Dict[str, Any], builtin_model: Any = None) -> List[Dict[str, Any]]:
    """Lists available tools from an MCP server config or built-in AutoXsheet server."""
    transport = str(server_cfg.get("transport", "builtin")).lower()
    if transport == "builtin":
        srv = AutoXsheetMCPServer(model=builtin_model)
        resp = srv.handle_request({"jsonrpc": "2.0", "id": 1, "method": "tools/list", "params": {}})
        return (resp or {}).get("result", {}).get("tools", [])

    if transport == "http":
        url = str(server_cfg.get("url", "")).strip()
        if not url:
            raise ValueError("HTTP MCP server URL is empty.")
        resp = _http_jsonrpc(url, {"jsonrpc": "2.0", "id": 1, "method": "tools/list", "params": {}})
        return resp.get("result", {}).get("tools", [])

    if transport == "stdio":
        cmd = str(server_cfg.get("command", "")).strip()
        args = [str(a) for a in (server_cfg.get("args") or [])]
        if not cmd:
            raise ValueError("Stdio MCP command is empty.")
        resps = _stdio_jsonrpc(cmd, args, [
            {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2024-11-05", "capabilities": {}, "clientInfo": {"name": "AutoXsheet", "version": "1.0.0"}}},
            {"jsonrpc": "2.0", "method": "notifications/initialized", "params": {}},
            {"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}},
        ])
        for r in resps:
            if r.get("id") == 2:
                return r.get("result", {}).get("tools", [])
        return []

    raise ValueError(f"Unsupported MCP transport: {transport}")


def mcp_call_tool(
    server_cfg: Dict[str, Any],
    tool_name: str,
    arguments: Optional[Dict[str, Any]] = None,
    builtin_model: Any = None,
) -> Dict[str, Any]:
    """Invokes an MCP tool via built-in, HTTP, or stdio transport."""
    transport = str(server_cfg.get("transport", "builtin")).lower()
    params = {"name": tool_name, "arguments": arguments or {}}

    if transport == "builtin":
        srv = AutoXsheetMCPServer(model=builtin_model)
        resp = srv.handle_request({"jsonrpc": "2.0", "id": 1, "method": "tools/call", "params": params})
        return (resp or {}).get("result", {})

    if transport == "http":
        url = str(server_cfg.get("url", "")).strip()
        resp = _http_jsonrpc(url, {"jsonrpc": "2.0", "id": 1, "method": "tools/call", "params": params})
        return resp.get("result", {})

    if transport == "stdio":
        cmd = str(server_cfg.get("command", "")).strip()
        args = [str(a) for a in (server_cfg.get("args") or [])]
        resps = _stdio_jsonrpc(cmd, args, [
            {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2024-11-05", "capabilities": {}, "clientInfo": {"name": "AutoXsheet", "version": "1.0.0"}}},
            {"jsonrpc": "2.0", "method": "notifications/initialized", "params": {}},
            {"jsonrpc": "2.0", "id": 2, "method": "tools/call", "params": params},
        ])
        for r in resps:
            if r.get("id") == 2:
                return r.get("result", {})
        raise RuntimeError("No response received for MCP tools/call.")

    raise ValueError(f"Unsupported MCP transport: {transport}")
