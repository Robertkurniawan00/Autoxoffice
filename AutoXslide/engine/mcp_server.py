"""
AutoXslide MCP Server — Pure-Python JSON-RPC 2.0 Model Context Protocol (2024-11-05).
Supports:
- In-process dispatch over live DeckModel
- Stdio transport (`python -m engine.mcp_server --deck path.pptx`)
- Hardened Local HTTP transport (`python -m engine.mcp_server --http 8766 --deck path.pptx`)
"""

from __future__ import annotations
import argparse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import os
import secrets
import sys
import threading
from typing import Any, Dict, List, Optional
import urllib.parse

from .deck_audit import audit_deck, auto_fix_deck_issues
from .deck_model import DECK_THEMES, DeckModel, SlideElement, create_sample_deck
from .pptx_io import export_markdown_outline, open_any_deck_file, save_pptx
from .recipe_engine import find_replace_in_deck
from .slide_renderer import export_deck_html, export_deck_pdf


MCP_PROTOCOL_VERSION = "2024-11-05"
_MAX_HTTP_BODY_BYTES = 10 * 1024 * 1024
_DECK_LOCK = threading.Lock()


def list_mcp_tools() -> List[Dict[str, Any]]:
    return [
        {
            "name": "deck_summary",
            "description": "Return deck title, theme, slide count, aspect ratio, and per-slide titles.",
            "inputSchema": {"type": "object", "properties": {}},
        },
        {
            "name": "read_slide",
            "description": "Read elements and speaker notes of a 1-based slide index.",
            "inputSchema": {
                "type": "object",
                "properties": {"slide_number": {"type": "integer", "minimum": 1}},
                "required": ["slide_number"],
            },
        },
        {
            "name": "add_slide",
            "description": "Add a new slide using a layout (title, title_content, two_column, section_header, comparison, kpi_dashboard, blank).",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "layout": {"type": "string"},
                    "title": {"type": "string"},
                    "body": {"type": "string"},
                    "notes": {"type": "string"},
                },
                "required": ["title"],
            },
        },
        {
            "name": "update_element",
            "description": "Update text, fill, font size, or geometry on an existing slide element.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "slide_number": {"type": "integer", "minimum": 1},
                    "element_id": {"type": "string"},
                    "text": {"type": "string"},
                    "font_size": {"type": "number"},
                    "fill_color": {"type": "string"},
                    "text_color": {"type": "string"},
                    "border_color": {"type": "string"},
                    "x": {"type": "number"},
                    "y": {"type": "number"},
                    "w": {"type": "number"},
                    "h": {"type": "number"},
                    "rotation": {"type": "number"},
                },
                "required": ["slide_number", "element_id"],
            },
        },
        {
            "name": "add_element",
            "description": "Add a text box or geometric shape onto a slide.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "slide_number": {"type": "integer", "minimum": 1},
                    "kind": {"type": "string"},
                    "text": {"type": "string"},
                    "x": {"type": "number"}, "y": {"type": "number"},
                    "w": {"type": "number"}, "h": {"type": "number"},
                },
                "required": ["slide_number"],
            },
        },
        {
            "name": "delete_slide",
            "description": "Delete a 1-based slide index (if more than 1 slide exists).",
            "inputSchema": {"type": "object", "properties": {"slide_number": {"type": "integer", "minimum": 1}}, "required": ["slide_number"]},
        },
        {
            "name": "duplicate_slide",
            "description": "Duplicate a 1-based slide index.",
            "inputSchema": {"type": "object", "properties": {"slide_number": {"type": "integer", "minimum": 1}}, "required": ["slide_number"]},
        },
        {
            "name": "find_replace",
            "description": "Find and replace text across the entire deck.",
            "inputSchema": {"type": "object", "properties": {"find": {"type": "string"}, "replace": {"type": "string"}}, "required": ["find", "replace"]},
        },
        {
            "name": "add_chart_or_table",
            "description": "Insert a vector chart (chart_bar, chart_line, chart_pie) or table onto a slide.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "slide_number": {"type": "integer", "minimum": 1},
                    "kind": {"type": "string"},
                    "title": {"type": "string"},
                    "categories": {"type": "array", "items": {"type": "string"}},
                    "values": {"type": "array", "items": {"type": "number"}},
                    "table_data": {"type": "array"},
                },
                "required": ["slide_number", "kind"],
            },
        },
        {
            "name": "apply_theme",
            "description": "Apply a curated presentation theme preset across the deck.",
            "inputSchema": {
                "type": "object",
                "properties": {"theme_id": {"type": "string", "enum": list(DECK_THEMES.keys())}},
                "required": ["theme_id"],
            },
        },
        {
            "name": "audit_deck",
            "description": "Audit readability, fonts, bounds, contrast, and optionally auto-fix fixable issues.",
            "inputSchema": {
                "type": "object",
                "properties": {"auto_fix": {"type": "boolean", "default": False}},
            },
        },
        {
            "name": "export_deck",
            "description": "Export presentation to .pptx, .html, or .md on disk.",
            "inputSchema": {
                "type": "object",
                "properties": {"output_path": {"type": "string"}},
                "required": ["output_path"],
            },
        },
    ]


def dispatch_tool(deck: DeckModel, name: str, args: Dict[str, Any]) -> Dict[str, Any]:
    if name == "deck_summary":
        return {
            "title": deck.title,
            "aspect": deck.aspect,
            "dimensions_pt": [deck.slide_w, deck.slide_h],
            "theme_id": deck.theme_id,
            "slide_count": len(deck.slides),
            "slides": [
                {
                    "slide_number": i + 1,
                    "title": s.title,
                    "layout": s.layout,
                    "element_count": len(s.elements),
                    "has_notes": bool(s.notes.strip()),
                    "transition": s.transition,
                }
                for i, s in enumerate(deck.slides)
            ],
        }

    if name == "read_slide":
        if "slide_number" not in args or args["slide_number"] is None:
            raise ValueError("Missing required parameter 'slide_number'.")
        n = int(args["slide_number"])
        if not (1 <= n <= len(deck.slides)):
            raise ValueError(f"Slide {n} out of range (1..{len(deck.slides)}).")
        s = deck.slides[n - 1]
        return {"slide_number": n, **s.to_dict()}

    if name == "add_slide":
        slide = deck.add_slide(
            layout=str(args.get("layout") or "title_content"),
            insert_after=len(deck.slides) - 1 if deck.slides else None,
            title_text=str(args.get("title") or "New Slide"),
            body_text=str(args.get("body") or ""),
            notes=str(args.get("notes") or ""),
        )
        return {"ok": True, "slide_number": len(deck.slides), "slide_id": slide.id, "title": slide.title}

    if name == "delete_slide":
        n = int(args["slide_number"])
        if not deck.delete_slide(n - 1):
            raise ValueError(f"Cannot delete slide {n}.")
        return {"ok": True, "slide_count": len(deck.slides)}

    if name == "duplicate_slide":
        n = int(args["slide_number"])
        dup = deck.duplicate_slide(n - 1)
        if dup is None:
            raise ValueError(f"Slide {n} out of range.")
        return {"ok": True, "slide_id": dup.id, "slide_count": len(deck.slides)}

    if name == "find_replace":
        cnt = find_replace_in_deck(deck, str(args.get("find") or ""), str(args.get("replace") or ""))
        return {"ok": True, "replaced": cnt}

    if name == "add_element":
        n = int(args["slide_number"])
        if not (1 <= n <= len(deck.slides)):
            raise ValueError(f"Slide {n} out of range.")
        th = deck.theme
        deck.push_undo()
        el = SlideElement(
            kind=str(args.get("kind") or "text"),
            x=float(args.get("x") or 80.0), y=float(args.get("y") or 120.0),
            w=max(20.0, float(args.get("w") or 320.0)), h=max(20.0, float(args.get("h") or 120.0)),
            text=str(args.get("text") or ""), fill_color=th.surface, border_color=th.primary,
            border_width=1.0, text_color=th.text,
        )
        deck.slides[n - 1].elements.append(el)
        deck.is_dirty = True
        return {"ok": True, "element_id": el.id}

    if name == "update_element":
        if "slide_number" not in args or args["slide_number"] is None:
            raise ValueError("Missing required parameter 'slide_number'.")
        n = int(args["slide_number"])
        if not (1 <= n <= len(deck.slides)):
            raise ValueError(f"Slide {n} out of range.")
        el_id = str(args.get("element_id") or "")
        el = deck.slides[n - 1].get_element(el_id)
        if el is None:
            raise ValueError(f"Element '{el_id}' not found on slide {n}.")
        deck.push_undo()
        for key in ("text", "fill_color", "text_color", "border_color"):
            if key in args and args[key] is not None:
                setattr(el, key, str(args[key]))
        if "font_size" in args and args["font_size"] is not None:
            el.font_size = max(8.0, min(96.0, float(args["font_size"])))
        for gkey in ("x", "y", "w", "h", "rotation"):
            if gkey in args and args[gkey] is not None:
                val = float(args[gkey])
                if gkey in ("w", "h"):
                    val = max(8.0, val)
                setattr(el, gkey, val)
        deck.is_dirty = True
        return {"ok": True, "element_id": el.id}

    if name == "add_chart_or_table":
        n = int(args.get("slide_number") or 1)
        if not (1 <= n <= len(deck.slides)):
            raise ValueError(f"Slide {n} out of range.")
        kind = str(args.get("kind") or "chart_bar")
        th = deck.theme
        deck.push_undo()
        if kind == "table":
            tdata = args.get("table_data") or [["Metric", "Q3", "Q4"], ["Revenue", "$1.1M", "$1.4M"], ["Margin", "28%", "32%"]]
            el = SlideElement(
                kind="table", x=80.0, y=130.0, w=500.0, h=240.0,
                fill_color=th.surface, border_color=th.primary, border_width=1.0,
                text_color=th.text, font_size=13.0, table_data=tdata,
            )
        else:
            cats = [str(c) for c in (args.get("categories") or ["Q1", "Q2", "Q3", "Q4"])]
            vals = [float(v) for v in (args.get("values") or [25, 42, 58, 76])]
            el = SlideElement(
                kind=kind if kind in ("chart_bar", "chart_line", "chart_pie") else "chart_bar",
                x=80.0, y=130.0, w=520.0, h=280.0,
                fill_color=th.surface, border_color=th.border, border_width=1.0, corner_radius=10.0,
                text_color=th.text,
                chart_data={
                    "title": str(args.get("title") or "Performance Overview"),
                    "categories": cats,
                    "series": [{"name": "Metric", "values": vals}],
                    "palette": list(th.chart_palette),
                    "text_color": th.text,
                },
            )
        deck.slides[n - 1].elements.append(el)
        deck.is_dirty = True
        return {"ok": True, "element_id": el.id, "kind": el.kind}

    if name == "apply_theme":
        tid = str(args.get("theme_id") or "")
        if tid not in DECK_THEMES:
            raise ValueError(f"Unknown theme_id '{tid}'. Valid: {', '.join(DECK_THEMES.keys())}")
        deck.apply_theme(tid, recolor_slides=True)
        return {"ok": True, "theme_id": deck.theme_id}

    if name == "audit_deck":
        findings = audit_deck(deck)
        fixed = 0
        if args.get("auto_fix"):
            fixed = auto_fix_deck_issues(deck)
            findings = audit_deck(deck)
        return {
            "issue_count": len(findings),
            "fixed_count": fixed,
            "findings": [
                {"slide_number": f.slide_idx + 1, "severity": f.severity, "code": f.code, "message": f.message, "fixable": f.fixable}
                for f in findings
            ],
        }

    if name == "export_deck":
        out = os.path.abspath(str(args.get("output_path") or ""))
        ext = os.path.splitext(out)[1].lower()
        if ext == ".pptx":
            save_pptx(deck, out)
        elif ext == ".pdf":
            export_deck_pdf(deck, out)
        elif ext == ".html":
            export_deck_html(deck, out)
        elif ext in (".md", ".markdown"):
            export_markdown_outline(deck, out)
        else:
            raise ValueError(f"Unsupported export extension '{ext}'. Use .pptx, .pdf, .html, or .md.")
        return {"ok": True, "output_path": out}

    raise ValueError(f"Unknown MCP tool: {name}")


def handle_mcp_request(deck: DeckModel, req: Any) -> Optional[Dict[str, Any]]:
    if not isinstance(req, dict):
        return {"jsonrpc": "2.0", "id": None, "error": {"code": -32600, "message": "Invalid Request: expected JSON object"}}
    method = str(req.get("method") or "")
    req_id = req.get("id")
    params = req.get("params") if isinstance(req.get("params"), dict) else {}
    if req_id is None and method.startswith("notifications/"):
        return None
    try:
        with _DECK_LOCK:
            if method == "initialize":
                res: Any = {
                    "protocolVersion": MCP_PROTOCOL_VERSION,
                    "capabilities": {"tools": {}, "resources": {}, "prompts": {}},
                    "serverInfo": {"name": "AutoXslide-MCP", "version": "1.0.0"},
                }
            elif method == "ping":
                res = {}
            elif method == "tools/list":
                res = {"tools": list_mcp_tools()}
            elif method == "tools/call":
                tname = str(params.get("name") or "")
                targs = params.get("arguments") if isinstance(params.get("arguments"), dict) else {}
                payload = dispatch_tool(deck, tname, targs)
                res = {"content": [{"type": "text", "text": json.dumps(payload, indent=2, ensure_ascii=False)}], "isError": False}
            elif method == "resources/list":
                resources = [{"uri": "autoxslide://deck/summary", "name": "Deck Summary", "mimeType": "application/json"}]
                for idx, s in enumerate(deck.slides, start=1):
                    resources.append({"uri": f"autoxslide://slide/{idx}", "name": f"Slide {idx}: {s.title}", "mimeType": "application/json"})
                res = {"resources": resources}
            elif method == "resources/read":
                uri = str(params.get("uri") or "")
                if uri == "autoxslide://deck/summary":
                    txt = json.dumps(dispatch_tool(deck, "deck_summary", {}), indent=2, ensure_ascii=False)
                elif uri.startswith("autoxslide://slide/"):
                    num_str = urllib.parse.unquote(uri[len("autoxslide://slide/"):])
                    txt = json.dumps(dispatch_tool(deck, "read_slide", {"slide_number": int(num_str)}), indent=2, ensure_ascii=False)
                else:
                    raise ValueError(f"Unknown resource URI: {uri}")
                res = {"contents": [{"uri": uri, "mimeType": "application/json", "text": txt}]}
            elif method == "prompts/list":
                res = {
                    "prompts": [
                        {"name": "build_executive_deck", "description": "Structure a 5-slide board presentation from raw notes."},
                        {"name": "audit_deck_clarity", "description": "Audit slides for density, font size, contrast, and notes."},
                    ]
                }
            elif method == "prompts/get":
                pname = str(params.get("name") or "")
                res = {
                    "description": pname,
                    "messages": [
                        {"role": "user", "content": {"type": "text", "text": f"Analyze '{deck.title}' ({len(deck.slides)} slides) using prompt '{pname}'."}}
                    ],
                }
            else:
                return {"jsonrpc": "2.0", "id": req_id, "error": {"code": -32601, "message": f"Method not found: {method}"}}
        return {"jsonrpc": "2.0", "id": req_id, "result": res}
    except Exception as ex:
        if method == "tools/call":
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {"content": [{"type": "text", "text": str(ex)}], "isError": True},
            }
        return {"jsonrpc": "2.0", "id": req_id, "error": {"code": -32602, "message": str(ex)}}


def serve_stdio(deck: DeckModel) -> None:
    for line in sys.stdin:
        raw = line.strip()
        if not raw:
            continue
        try:
            req = json.loads(raw)
        except Exception as ex:
            sys.stdout.write(json.dumps({"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": str(ex)}}) + "\n")
            sys.stdout.flush()
            continue
        resp = handle_mcp_request(deck, req)
        if resp is not None:
            sys.stdout.write(json.dumps(resp, ensure_ascii=False) + "\n")
            sys.stdout.flush()


def serve_http(deck: DeckModel, port: int) -> None:
    token = os.environ.get("AUTOXSLIDE_MCP_TOKEN") or secrets.token_urlsafe(24)
    allowed_hosts = {f"127.0.0.1:{port}", f"localhost:{port}", "127.0.0.1", "localhost"}

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: Any) -> None:
            return

        def do_POST(self) -> None:
            host = (self.headers.get("Host") or "").strip().lower()
            if host not in allowed_hosts:
                self.send_error(403, "Forbidden Host header")
                return
            auth = (self.headers.get("Authorization") or "").strip()
            if auth != f"Bearer {token}":
                self.send_error(401, "Unauthorized")
                return
            try:
                clen = int(self.headers.get("Content-Length") or "0")
            except ValueError:
                self.send_error(400, "Invalid Content-Length")
                return
            if clen < 0 or clen > _MAX_HTTP_BODY_BYTES:
                self.send_error(413, "Payload Too Large")
                return
            body = self.rfile.read(clen).decode("utf-8")
            try:
                req = json.loads(body)
                resp = handle_mcp_request(deck, req)
            except Exception as ex:
                resp = {"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": str(ex)}}
            out = json.dumps(resp or {}, ensure_ascii=False).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(out)))
            self.end_headers()
            self.wfile.write(out)

    print(f"AutoXslide MCP HTTP listening on http://127.0.0.1:{port} (Bearer token: {token})", file=sys.stderr)
    ThreadingHTTPServer(("127.0.0.1", port), Handler).serve_forever()


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="AutoXslide MCP Server")
    parser.add_argument("--deck", default="", help="Path to .pptx / .axslide / .md file")
    parser.add_argument("--http", type=int, default=0, help="Run localhost HTTP JSON-RPC server on given port")
    args = parser.parse_args(argv)
    deck = open_any_deck_file(args.deck) if args.deck else create_sample_deck()
    if args.http > 0:
        serve_http(deck, args.http)
    else:
        serve_stdio(deck)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
