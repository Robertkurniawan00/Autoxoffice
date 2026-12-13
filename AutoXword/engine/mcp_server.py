"""
AutoXword Built-in Model Context Protocol (MCP) JSON-RPC 2.0 Server (stdio & HTTP):
Exposes document statistics, section drafting, find/replace, comments, page setup,
readability audit, and .docx / .pdf export tools to external AI agents.
"""

from __future__ import annotations
import html as _html
from http.server import BaseHTTPRequestHandler, HTTPServer
import json
import os
import sys
from typing import Any, Dict, List, Optional

from .doc_audit import audit_document
from .doc_model import DOC_THEME_PRESETS, DocComment, WordDocumentModel, create_sample_document, extract_body_inner_html
from .docx_io import export_document_pdf, export_html5_document, open_any_document_file, save_docx
from .mail_merge import render_merged_html
from .recipe_engine import find_replace_in_document


MCP_TOOLS: List[Dict[str, Any]] = [
    {
        "name": "get_doc_stats",
        "description": "Return document title, word/character/paragraph counts, headings, and review stats.",
        "inputSchema": {"type": "object", "properties": {}},
    },
    {
        "name": "read_document_text",
        "description": "Return the extracted plain text and heading outline of the active Word document.",
        "inputSchema": {"type": "object", "properties": {}},
    },
    {
        "name": "insert_section",
        "description": "Append a structured heading + body paragraph section to the document.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "heading": {"type": "string"},
                "body": {"type": "string"},
            },
            "required": ["heading", "body"],
        },
    },
    {
        "name": "replace_text",
        "description": "Find and replace text across the document.",
        "inputSchema": {
            "type": "object",
            "properties": {"find": {"type": "string"}, "replace": {"type": "string"}},
            "required": ["find", "replace"],
        },
    },
    {
        "name": "add_comment",
        "description": "Attach a reviewer comment to the document.",
        "inputSchema": {
            "type": "object",
            "properties": {"author": {"type": "string"}, "text": {"type": "string"}, "quote": {"type": "string"}},
            "required": ["text"],
        },
    },
    {
        "name": "run_audit",
        "description": "Run typography, heading hierarchy, and readability audit on the document.",
        "inputSchema": {"type": "object", "properties": {}},
    },
    {
        "name": "export_docx",
        "description": "Save the document as an OOXML .docx file.",
        "inputSchema": {"type": "object", "properties": {"path": {"type": "string"}}, "required": ["path"]},
    },
    {
        "name": "export_pdf",
        "description": "Export the document to a paginated vector PDF.",
        "inputSchema": {"type": "object", "properties": {"path": {"type": "string"}}, "required": ["path"]},
    },
    {
        "name": "apply_style_theme",
        "description": "Apply a built-in typography & color theme preset to the document.",
        "inputSchema": {
            "type": "object",
            "properties": {"theme_id": {"type": "string", "enum": list(DOC_THEME_PRESETS.keys())}},
            "required": ["theme_id"],
        },
    },
    {
        "name": "set_page_setup",
        "description": "Configure page size, orientation, columns, margins, header, footer, or watermark.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "page_size": {"type": "string"},
                "orientation": {"type": "string", "enum": ["portrait", "landscape"]},
                "columns": {"type": "integer", "minimum": 1, "maximum": 3},
                "watermark": {"type": "string"},
                "header_text": {"type": "string"},
                "footer_text": {"type": "string"},
            },
        },
    },
    {
        "name": "export_html",
        "description": "Export the document as a responsive standalone HTML5 file.",
        "inputSchema": {"type": "object", "properties": {"path": {"type": "string"}}, "required": ["path"]},
    },
    {
        "name": "mail_merge_preview",
        "description": "Preview rendered document text for a single {{Field}} record dictionary.",
        "inputSchema": {"type": "object", "properties": {"record": {"type": "object"}}, "required": ["record"]},
    },
]


def dispatch_tool(doc: WordDocumentModel, name: str, args: Dict[str, Any]) -> Dict[str, Any]:
    if name == "get_doc_stats":
        return {"stats": doc.get_statistics(), "section": doc.section.to_dict()}
    if name == "read_document_text":
        return {"headings": doc.extract_headings(), "text": doc.plain_text()}
    if name == "insert_section":
        heading = str(args.get("heading") or "New Section")
        body = str(args.get("body") or "")
        doc.push_undo()
        inner = extract_body_inner_html(doc.body_html)
        doc.body_html = (
            inner
            + f'\n<h2 style="color:{doc.doc_theme.heading_color};">{_html.escape(heading)}</h2>'
            + f'\n<p>{_html.escape(body)}</p>'
        ).strip()
        doc.is_dirty = True
        return {"ok": True, "stats": doc.get_statistics()}
    if name == "replace_text":
        cnt = find_replace_in_document(doc, str(args.get("find") or ""), str(args.get("replace") or ""))
        return {"ok": True, "replaced": cnt}
    if name == "add_comment":
        doc.push_undo()
        c = DocComment(
            author=str(args.get("author") or "MCP Agent"),
            quote=str(args.get("quote") or ""),
            text=str(args.get("text") or ""),
        )
        doc.comments.append(c)
        doc.is_dirty = True
        return {"ok": True, "comment_id": c.id}
    if name == "run_audit":
        issues = audit_document(doc)
        return {"issues": [{"severity": x.severity, "category": x.category, "message": x.message} for x in issues]}
    if name == "export_docx":
        p = os.path.abspath(str(args.get("path") or f"{doc.title}.docx"))
        save_docx(doc, p)
        return {"ok": True, "path": p}
    if name == "export_pdf":
        p = os.path.abspath(str(args.get("path") or f"{doc.title}.pdf"))
        export_document_pdf(doc, p)
        return {"ok": True, "path": p}
    if name == "export_html":
        p = os.path.abspath(str(args.get("path") or f"{doc.title}.html"))
        export_html5_document(doc, p)
        return {"ok": True, "path": p}
    if name == "apply_style_theme":
        tid = str(args.get("theme_id") or "")
        if tid not in DOC_THEME_PRESETS:
            raise ValueError(f"Unknown theme_id '{tid}'. Valid: {list(DOC_THEME_PRESETS.keys())}")
        doc.apply_theme(tid)
        return {"ok": True, "theme_id": doc.theme_id}
    if name == "set_page_setup":
        doc.push_undo()
        for fld in ("page_size", "orientation", "watermark", "header_text", "footer_text"):
            if fld in args and args[fld] is not None:
                setattr(doc.section, fld, str(args[fld]))
        if "columns" in args and args["columns"] is not None:
            doc.section.columns = max(1, min(3, int(args["columns"])))
        doc.is_dirty = True
        return {"ok": True, "section": doc.section.to_dict()}
    if name == "mail_merge_preview":
        rec = {str(k): str(v) for k, v in (args.get("record") or {}).items()}
        rendered = render_merged_html(extract_body_inner_html(doc.body_html), rec)
        return {"ok": True, "preview_html": rendered}
    raise ValueError(f"Unknown MCP tool: {name}")


def handle_mcp_request(doc: WordDocumentModel, req: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    if not isinstance(req, dict):
        return {"jsonrpc": "2.0", "id": None, "error": {"code": -32600, "message": "Invalid Request"}}
    rid = req.get("id")
    method = str(req.get("method") or "")
    raw_params = req.get("params")
    params = raw_params if isinstance(raw_params, dict) else {}

    if method.startswith("notifications/"):
        return None
    if method == "initialize":
        return {
            "jsonrpc": "2.0", "id": rid,
            "result": {
                "protocolVersion": "2024-11-05",
                "capabilities": {"tools": {}, "resources": {}, "prompts": {}},
                "serverInfo": {"name": "AutoXword-MCP", "version": "1.0.0"},
            },
        }
    if method == "tools/list":
        return {"jsonrpc": "2.0", "id": rid, "result": {"tools": MCP_TOOLS}}
    if method == "tools/call":
        try:
            res = dispatch_tool(doc, str(params.get("name") or ""), dict(params.get("arguments") or {}))
            return {"jsonrpc": "2.0", "id": rid, "result": {"content": [{"type": "text", "text": json.dumps(res, ensure_ascii=False)}]}}
        except Exception as ex:
            return {"jsonrpc": "2.0", "id": rid, "error": {"code": -32000, "message": str(ex)}}
    if method == "resources/list":
        return {
            "jsonrpc": "2.0", "id": rid,
            "result": {"resources": [{"uri": "autoxword://active/text", "name": doc.title, "mimeType": "text/plain"}]},
        }
    if method == "resources/read":
        uri = str(params.get("uri") or "")
        if uri != "autoxword://active/text":
            return {"jsonrpc": "2.0", "id": rid, "error": {"code": -32002, "message": f"Unknown resource URI: {uri}"}}
        return {"jsonrpc": "2.0", "id": rid, "result": {"contents": [{"uri": uri, "mimeType": "text/plain", "text": doc.plain_text()}]}}
    if method == "prompts/list":
        return {"jsonrpc": "2.0", "id": rid, "result": {"prompts": [{"name": "executive_memo", "description": "Draft a formal executive memo section"}]}}
    if method == "prompts/get":
        pname = str(params.get("name") or "")
        if pname == "executive_memo":
            return {
                "jsonrpc": "2.0", "id": rid,
                "result": {
                    "description": "Draft a formal executive memo section",
                    "messages": [{
                        "role": "user",
                        "content": {"type": "text", "text": f"Draft an executive memo section continuing '{doc.title}' ({doc.get_statistics()['words']} words)."},
                    }],
                },
            }
        return {"jsonrpc": "2.0", "id": rid, "error": {"code": -32602, "message": f"Unknown prompt: {pname}"}}
    return {"jsonrpc": "2.0", "id": rid, "error": {"code": -32601, "message": f"Method not found: {method}"}}


def main(argv: Optional[List[str]] = None) -> int:
    args = list(argv or [])
    doc_path = ""
    http_port = 0
    i = 0
    while i < len(args):
        if args[i] == "--doc" and i + 1 < len(args):
            doc_path = args[i + 1]
            i += 2
        elif args[i] == "--http":
            http_port = int(args[i + 1]) if (i + 1 < len(args) and args[i + 1].isdigit()) else 8767
            i += 2 if (i + 1 < len(args) and args[i + 1].isdigit()) else 1
        else:
            i += 1
    doc = open_any_document_file(doc_path) if (doc_path and os.path.exists(doc_path)) else create_sample_document()

    if http_port:
        class _Handler(BaseHTTPRequestHandler):
            def do_POST(self):
                length = min(int(self.headers.get("Content-Length", "0") or 0), 2 * 1024 * 1024)
                try:
                    req = json.loads(self.rfile.read(length).decode("utf-8"))
                    resp = handle_mcp_request(doc, req) or {"jsonrpc": "2.0", "id": None, "result": {}}
                except Exception as ex:
                    resp = {"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": f"Parse error: {ex}"}}
                raw = json.dumps(resp).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.end_headers()
                self.wfile.write(raw)

            def log_message(self, *_args):
                pass

        HTTPServer(("127.0.0.1", http_port), _Handler).serve_forever()
        return 0

    for line in sys.stdin:
        raw = line.strip()
        if not raw:
            continue
        try:
            req = json.loads(raw)
        except Exception:
            continue
        resp = handle_mcp_request(doc, req)
        if resp is not None:
            sys.stdout.write(json.dumps(resp, ensure_ascii=False) + "\n")
            sys.stdout.flush()
    return 0
