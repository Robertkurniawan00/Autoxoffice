"""
AutoXsheet MCP Server (Enhanced) — Pure-Python JSON-RPC 2.0 Model Context Protocol (2024-11-05).
Supports:
- In-process dispatch over a live AutoXsheet WorkbookModel
- Stdio transport (`python -m engine.mcp_server --workbook path.xlsx`)
- Local HTTP JSON-RPC transport (`python -m engine.mcp_server --http 8765 --workbook path.xlsx`)
Capabilities exposed:
- Tools: workbook_summary, read_range, write_cells, evaluate_formula, run_sql_query,
         run_spss_eviews, audit_and_fix, transpile_workbook
- Resources: autoxsheet://workbook/summary, autoxsheet://sheet/<name>
- Prompts: audit_financial_model, spss_apa_report, eviews_econometrics_report
"""

from __future__ import annotations
import argparse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import os
import re
import secrets
import sys
from typing import Any, Dict, List, Optional, Tuple
import urllib.parse

from .code_transpiler import export_workbook_code
from .data_engine import execute_readonly_sql, run_sql_on_workbook
from .formula_evaluator import FormulaEvaluator
from .formula_parser import col_to_idx, idx_to_col
from .pro_skills import audit_workbook_pro, auto_fix_workbook_issues
from .stats_engine import (
    eviews_ols, extract_sheet_numeric_table, run_monte_carlo_simulation,
    spss_chi_square, spss_correlation_matrix, spss_descriptives, spss_reliability_cronbach,
)
from .workbook_analyzer import WorkbookModel


MCP_PROTOCOL_VERSION = "2024-11-05"


def _parse_a1_range(ref: str) -> Tuple[int, int, int, int]:
    cleaned = ref.strip().upper().replace("$", "")
    parts = cleaned.split(":")
    m1 = re.fullmatch(r"([A-Z]{1,3})(\d+)", parts[0])
    if not m1:
        raise ValueError(f"Invalid A1 coordinate/range: {ref}")
    c1, r1 = col_to_idx(m1.group(1)), int(m1.group(2))
    if len(parts) == 1:
        return r1, c1, r1, c1
    m2 = re.fullmatch(r"([A-Z]{1,3})(\d+)", parts[1])
    if not m2:
        raise ValueError(f"Invalid end coordinate in range: {ref}")
    c2, r2 = col_to_idx(m2.group(1)), int(m2.group(2))
    return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


TOOL_DEFINITIONS: List[Dict[str, Any]] = [
    {
        "name": "workbook_summary",
        "description": "Summarize active AutoXsheet workbook sheets, headers, cell counts, errors, and Pro quality score.",
        "inputSchema": {
            "type": "object",
            "properties": {"sheet": {"type": "string", "description": "Optional specific sheet name"}},
        },
    },
    {
        "name": "read_range",
        "description": "Read evaluated values and raw formulas from an A1 range in a sheet.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "sheet": {"type": "string"},
                "range_a1": {"type": "string", "description": "e.g. A1:D15"},
            },
            "required": ["range_a1"],
        },
    },
    {
        "name": "write_cells",
        "description": "Write cell values or Excel formulas to a sheet, recalculate workbook, and save if disk-backed.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "sheet": {"type": "string"},
                "updates": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {"coord": {"type": "string"}, "value": {}},
                        "required": ["coord", "value"],
                    },
                },
            },
            "required": ["updates"],
        },
    },
    {
        "name": "evaluate_formula",
        "description": "Evaluate an Excel 2024 formula string against the current workbook without modifying cells.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "formula": {"type": "string"},
                "sheet": {"type": "string"},
            },
            "required": ["formula"],
        },
    },
    {
        "name": "run_sql_query",
        "description": "Execute SQL SELECT query across all sheets in the workbook.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "sql": {"type": "string"},
                "materialize_sheet": {"type": "string", "description": "Optional new sheet name to save result"},
            },
            "required": ["sql"],
        },
    },
    {
        "name": "run_spss_eviews",
        "description": "Run statistical / psychometric / econometric analysis (descriptives, correlation, cronbach, chi_square, ols) on a sheet.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "analysis": {"type": "string", "enum": ["descriptives", "correlation", "cronbach", "chi_square", "ols"]},
                "sheet": {"type": "string"},
            },
            "required": ["analysis"],
        },
    },
    {
        "name": "audit_and_fix",
        "description": "Audit workbook formulas, headers, and errors using Pro Audit; optionally apply safe auto-fix.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "sheet": {"type": "string"},
                "apply_fix": {"type": "boolean"},
            },
        },
    },
    {
        "name": "transpile_workbook",
        "description": "Generate standalone code (python, javascript, typescript, sql, csharp, vba) from workbook formulas.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "language": {"type": "string", "enum": ["python", "javascript", "typescript", "sql", "csharp", "vba"]},
            },
        },
    },
    {
        "name": "run_monte_carlo",
        "description": "Run non-destructive Monte Carlo probabilistic simulation on a formula target cell.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "sheet": {"type": "string"},
                "target_coord": {"type": "string"},
                "inputs": {"type": "array"},
                "n_runs": {"type": "integer"},
            },
            "required": ["target_coord", "inputs"],
        },
    },
]


PROMPT_DEFINITIONS: List[Dict[str, Any]] = [
    {
        "name": "audit_financial_model",
        "description": "Step-by-step audit checklist for DCF, 3-Statement, and spreadsheet errors.",
        "arguments": [{"name": "sheet", "required": False}],
    },
    {
        "name": "spss_apa_report",
        "description": "Interpret SPSS Descriptives, Cronbach's Alpha, t-test/ANOVA, or Correlation in APA format.",
        "arguments": [{"name": "sheet", "required": False}],
    },
    {
        "name": "eviews_econometrics_report",
        "description": "Interpret EViews OLS, VIF, Durbin-Watson, Jarque-Bera, Breusch-Pagan, and ADF Unit Root results.",
        "arguments": [{"name": "sheet", "required": False}],
    },
]


class AutoXsheetMCPServer:
    """In-process & transport-agnostic Enhanced MCP Server for AutoXsheet."""

    def __init__(self, model: Optional[WorkbookModel] = None, workbook_path: str = ""):
        self.workbook_path = workbook_path
        if model is not None:
            self.model = model
        elif workbook_path and os.path.exists(workbook_path):
            self.model = WorkbookModel(workbook_path)
        else:
            self.model = WorkbookModel.create_blank()

    def _default_sheet(self, args: Dict[str, Any]) -> str:
        sh = str(args.get("sheet") or "").strip()
        if sh and sh in self.model.sheets:
            return sh
        return self.model.sheets[0]

    def call_tool(self, name: str, arguments: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
        args = arguments or {}
        if name == "workbook_summary":
            target = args.get("sheet")
            sheets = [target] if (target and target in self.model.sheets) else list(self.model.sheets)
            info = []
            for sh in sheets:
                max_r, max_c = self.model.sheet_dims.get(sh, (1, 1))
                hdrs = [self.model.col_headers.get((sh, c), "") for c in range(1, min(max_c + 1, 20))]
                errs = [ci.coord for (s, _), ci in self.model.cells.items() if s == sh and ci.error_text]
                rep = audit_workbook_pro(self.model, sh)
                info.append({
                    "sheet": sh,
                    "dims": [max_r, max_c],
                    "headers": hdrs,
                    "error_cells": errs,
                    "quality_score": rep["quality_score"],
                })
            return {"file_path": self.model.file_path, "sheets": info}

        if name == "read_range":
            sh = self._default_sheet(args)
            r1, c1, r2, c2 = _parse_a1_range(str(args.get("range_a1", "A1:E10")))
            end_r = min(r2 + 1, r1 + 200)
            end_c = min(c2 + 1, c1 + 40)
            rows = []
            for r in range(r1, end_r):
                row_items = []
                for c in range(c1, end_c):
                    coord = f"{idx_to_col(c)}{r}"
                    ci = self.model.cells.get((sh, coord))
                    if ci:
                        val = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
                        cell_obj = {"coord": coord, "value": val}
                        if ci.is_formula:
                            cell_obj["formula"] = ci.raw
                        if ci.error_text:
                            cell_obj["error"] = ci.error_text
                        row_items.append(cell_obj)
                    else:
                        row_items.append({"coord": coord, "value": None})
                rows.append(row_items)
            return {
                "sheet": sh,
                "range": str(args.get("range_a1")),
                "truncated": (end_r < r2 + 1) or (end_c < c2 + 1),
                "rows": rows,
            }

        if name == "write_cells":
            sh = self._default_sheet(args)
            updates = args.get("updates") or []
            applied = 0
            for item in updates:
                coord = str(item.get("coord", "")).upper().strip()
                if re.fullmatch(r"[A-Z]{1,3}\d+", coord):
                    self.model.set_cell(sh, coord, item.get("value"), recalc=False)
                    applied += 1
            self.model.recalculate(only_missing=False)
            if self.workbook_path and os.path.exists(self.workbook_path):
                self.model.save_workbook(self.workbook_path)
            return {"sheet": sh, "updated": applied}

        if name == "evaluate_formula":
            sh = self._default_sheet(args)
            f_txt = str(args.get("formula", "")).strip()
            if not f_txt.startswith("="):
                f_txt = "=" + f_txt

            def _lookup(sn: str, cd: str) -> Any:
                ci = self.model.cells.get((sn, cd))
                if not ci:
                    return None
                return ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw

            ev = FormulaEvaluator(
                get_cell_value=_lookup,
                get_sheet_dims=lambda s: self.model.sheet_dims.get(s, (1, 1)),
                resolve_name_cb=lambda nm: self.model.defined_names.get(nm.upper()) if hasattr(self.model, "defined_names") else None,
            )
            val = ev.evaluate(f_txt, sh)
            return {"sheet": sh, "formula": f_txt, "result": val}

        if name == "run_sql_query":
            sql = str(args.get("sql", ""))
            mat = str(args.get("materialize_sheet") or "").strip()
            if mat:
                out_sh, cols, cnt = run_sql_on_workbook(self.model, sql, dest_sheet=mat)
                preview: List[Dict[str, Any]] = []
                max_r, _ = self.model.sheet_dims.get(out_sh, (1, 1))
                for r in range(2, min(max_r + 1, 52)):
                    row_d = {}
                    for c_i, col_nm in enumerate(cols, 1):
                        ci = self.model.cells.get((out_sh, f"{idx_to_col(c_i)}{r}"))
                        row_d[col_nm] = ci.raw if ci else None
                    preview.append(row_d)
                return {"columns": cols, "row_count": cnt, "rows_preview": preview, "sheet": out_sh}
            cols, rows = execute_readonly_sql(self.model, sql)
            preview = [dict(zip(cols, rec)) for rec in rows[:50]]
            return {"columns": cols, "row_count": len(rows), "rows_preview": preview, "sheet": None}

        if name == "run_spss_eviews":
            sh = self._default_sheet(args)
            analysis = str(args.get("analysis", "descriptives")).lower()
            headers, rows = extract_sheet_numeric_table(self.model, sh)
            if not rows or not headers:
                raise ValueError(f"No complete numeric columns in sheet '{sh}'.")
            if analysis == "descriptives":
                cols_dict = {headers[j]: [rows[i][j] for i in range(len(rows))] for j in range(len(headers))}
                return {"analysis": "descriptives", "rows": spss_descriptives(cols_dict)}
            if analysis == "correlation":
                return spss_correlation_matrix(rows, headers, method="pearson")
            if analysis == "cronbach":
                return spss_reliability_cronbach(rows, headers)
            if analysis == "chi_square":
                return spss_chi_square(rows)
            if analysis == "ols":
                if len(headers) < 2:
                    raise ValueError("OLS requires at least 2 numeric columns.")
                return eviews_ols(rows, len(headers) - 1, list(range(len(headers) - 1)), headers)
            raise ValueError(f"Unknown analysis type: {analysis}")

        if name == "audit_and_fix":
            sh = self._default_sheet(args)
            fix_stats: Dict[str, int] = {}
            if args.get("apply_fix"):
                fix_stats = auto_fix_workbook_issues(self.model, sh)
            rep = audit_workbook_pro(self.model, sh)
            return {"sheet": sh, "fixed": fix_stats, **rep}

        if name == "transpile_workbook":
            lang = str(args.get("language", "python")).lower()
            return {"language": lang, "code": export_workbook_code(self.model, lang)}

        if name == "run_monte_carlo":
            sh = self._default_sheet(args)
            return run_monte_carlo_simulation(
                self.model,
                sh,
                str(args.get("target_coord", "A1")),
                list(args.get("inputs") or []),
                n_runs=int(args.get("n_runs", 500)),
            )

        raise ValueError(f"Unknown MCP tool: {name}")

    def read_resource(self, uri: str) -> str:
        if uri == "autoxsheet://workbook/summary":
            return json.dumps(self.call_tool("workbook_summary", {}), indent=2, default=str)
        if uri.startswith("autoxsheet://sheet/"):
            sh = urllib.parse.unquote(uri[len("autoxsheet://sheet/"):])
            if sh not in self.model.sheets:
                raise ValueError(f"Sheet not found: {sh}")
            max_r, max_c = self.model.sheet_dims.get(sh, (1, 1))
            rng = f"A1:{idx_to_col(min(max_c, 26))}{min(max_r, 80)}"
            return json.dumps(self.call_tool("read_range", {"sheet": sh, "range_a1": rng}), indent=2, default=str)
        raise ValueError(f"Unknown resource URI: {uri}")

    def handle_request(self, req: Dict[str, Any]) -> Optional[Dict[str, Any]]:
        """Handles a single JSON-RPC 2.0 MCP request; returns None for notifications."""
        method = req.get("method", "")
        req_id = req.get("id")
        params = req.get("params") or {}

        if req_id is None and method.startswith("notifications/"):
            return None

        def _ok(result: Any) -> Dict[str, Any]:
            return {"jsonrpc": "2.0", "id": req_id, "result": result}

        def _err(code: int, message: str) -> Dict[str, Any]:
            return {"jsonrpc": "2.0", "id": req_id, "error": {"code": code, "message": message}}

        try:
            if method == "initialize":
                return _ok({
                    "protocolVersion": MCP_PROTOCOL_VERSION,
                    "capabilities": {"tools": {}, "resources": {}, "prompts": {}},
                    "serverInfo": {"name": "AutoXsheet MCP", "version": "1.0.0"},
                })
            if method == "ping":
                return _ok({})
            if method == "tools/list":
                return _ok({"tools": TOOL_DEFINITIONS})
            if method == "tools/call":
                tool_name = str(params.get("name", ""))
                tool_args = params.get("arguments") or {}
                res = self.call_tool(tool_name, tool_args)
                return _ok({
                    "content": [{"type": "text", "text": json.dumps(res, indent=2, default=str, ensure_ascii=False)}],
                    "structuredContent": res,
                    "isError": False,
                })
            if method == "resources/list":
                res_list = [
                    {"uri": "autoxsheet://workbook/summary", "name": "Workbook Summary", "mimeType": "application/json"}
                ] + [
                    {"uri": f"autoxsheet://sheet/{sh}", "name": f"Sheet: {sh}", "mimeType": "application/json"}
                    for sh in self.model.sheets
                ]
                return _ok({"resources": res_list})
            if method == "resources/read":
                uri = str(params.get("uri", ""))
                txt = self.read_resource(uri)
                return _ok({"contents": [{"uri": uri, "mimeType": "application/json", "text": txt}]})
            if method == "prompts/list":
                return _ok({"prompts": PROMPT_DEFINITIONS})
            if method == "prompts/get":
                pname = str(params.get("name", ""))
                sh = str((params.get("arguments") or {}).get("sheet") or self.model.sheets[0])
                summary = json.dumps(self.call_tool("workbook_summary", {"sheet": sh}), default=str)
                return _ok({
                    "description": f"AutoXsheet prompt: {pname}",
                    "messages": [{
                        "role": "user",
                        "content": {"type": "text", "text": f"Task: {pname} on sheet '{sh}'.\nContext: {summary}"},
                    }],
                })
            return _err(-32601, f"Method not found: {method}")
        except Exception as exc:
            if method == "tools/call":
                return _ok({"content": [{"type": "text", "text": f"Error: {exc}"}], "isError": True})
            return _err(-32603, str(exc))


def build_mcp_client_config(workbook_path: str = "", python_exe: str = "") -> Dict[str, Any]:
    """Builds standard mcp.json snippet for Claude Desktop / Cursor / Antigravity."""
    py = python_exe or sys.executable
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    args = [os.path.join(root, "main.py"), "--mcp"]
    if workbook_path:
        args.extend(["--workbook", workbook_path])
    return {
        "mcpServers": {
            "autoxsheet": {
                "command": py,
                "args": args,
            }
        }
    }


def serve_stdio(server: AutoXsheetMCPServer) -> int:
    for line in sys.stdin:
        raw = line.strip()
        if not raw:
            continue
        try:
            req = json.loads(raw)
        except Exception as exc:
            resp = {"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": f"Parse error: {exc}"}}
            sys.stdout.write(json.dumps(resp) + "\n")
            sys.stdout.flush()
            continue
        resp = server.handle_request(req)
        if resp is not None:
            sys.stdout.write(json.dumps(resp, ensure_ascii=False) + "\n")
            sys.stdout.flush()
    return 0


def serve_http(server: AutoXsheetMCPServer, host: str = "127.0.0.1", port: int = 8765) -> int:
    auth_token = os.environ.get("AUTOXSHEET_MCP_TOKEN", "").strip() or secrets.token_urlsafe(24)
    allowed_hosts = {f"{host}:{int(port)}", f"localhost:{int(port)}", host, "localhost"}
    print(f"AutoXsheet MCP HTTP listening on http://{host}:{int(port)} (Bearer token: {auth_token})", file=sys.stderr)

    class _Handler(BaseHTTPRequestHandler):
        def do_POST(self) -> None:
            host_hdr = (self.headers.get("Host") or "").strip()
            if host_hdr and host_hdr not in allowed_hosts:
                self.send_error(403, "Forbidden Host header")
                return
            auth_hdr = (self.headers.get("Authorization") or "").strip()
            if auth_hdr != f"Bearer {auth_token}":
                self.send_error(401, "Unauthorized")
                return
            try:
                length = int(self.headers.get("Content-Length", "0"))
            except ValueError:
                self.send_error(400, "Invalid Content-Length")
                return
            if length < 0 or length > 10 * 1024 * 1024:
                self.send_error(413, "Payload too large")
                return
            body = self.rfile.read(length).decode("utf-8", errors="replace")
            try:
                req = json.loads(body)
                resp = server.handle_request(req) or {"jsonrpc": "2.0", "id": req.get("id"), "result": {}}
                out = json.dumps(resp, ensure_ascii=False).encode("utf-8")
                self.send_response(200)
            except Exception as exc:
                out = json.dumps({"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": str(exc)}}).encode("utf-8")
                self.send_response(400)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(out)))
            self.end_headers()
            self.wfile.write(out)

        def log_message(self, format: str, *args: Any) -> None:
            return

    httpd = ThreadingHTTPServer((host, int(port)), _Handler)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        httpd.server_close()
    return 0


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="AutoXsheet MCP Server (Enhanced)")
    parser.add_argument("--workbook", default="", help="Path to .xlsx workbook")
    parser.add_argument("--http", type=int, default=0, help="Run HTTP JSON-RPC server on given port instead of stdio")
    args = parser.parse_args(argv)
    srv = AutoXsheetMCPServer(workbook_path=args.workbook)
    if args.http > 0:
        return serve_http(srv, port=args.http)
    return serve_stdio(srv)


if __name__ == "__main__":
    raise SystemExit(main())
