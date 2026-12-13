"""
AutoXword Mail Merge Engine:
- Load CSV recipient lists
- Extract and substitute {{Field}} placeholders inside body HTML
- Generate personalized previews and multi-page merged HTML5 / DOCX / PDF batches
"""

from __future__ import annotations
import csv
import html as _html
import os
import re
from typing import Dict, List, Tuple

from .doc_model import WordDocumentModel, extract_body_inner_html
from .docx_io import export_document_pdf, export_html5_document, save_docx


def load_recipients_csv(csv_path: str) -> Tuple[List[str], List[Dict[str, str]]]:
    with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        raw_fields = list(reader.fieldnames or [])
        headers = [h.strip() for h in raw_fields if h and h.strip()]
        rows: List[Dict[str, str]] = []
        for row in reader:
            cleaned = {str(k).strip(): str(v or "").strip() for k, v in row.items() if k is not None and str(k).strip()}
            rows.append({h: cleaned.get(h, "") for h in headers})
    return headers, rows


def extract_merge_fields(html_str: str) -> List[str]:
    found = re.findall(r"\{\{\s*([a-zA-Z0-9_ .-]+?)\s*\}\}", html_str or "")
    seen = set()
    ordered: List[str] = []
    for f in found:
        if f not in seen:
            seen.add(f)
            ordered.append(f)
    return ordered


def render_merged_html(template_html: str, record: Dict[str, str]) -> str:
    def _sub(match: re.Match) -> str:
        key = match.group(1).strip()
        if key in record:
            return _html.escape(str(record[key]))
        low = key.lower()
        for rk, rv in record.items():
            if rk.lower() == low:
                return _html.escape(str(rv))
        return match.group(0)

    return re.sub(r"\{\{\s*([a-zA-Z0-9_ .-]+?)\s*\}\}", _sub, template_html or "")


def run_mail_merge_batch(
    doc: WordDocumentModel,
    out_dir: str,
    fmt: str = "docx",  # docx | pdf | html | combined_pdf
) -> List[str]:
    if not doc.mail_merge_rows:
        raise ValueError("No mail merge recipients loaded.")
    os.makedirs(out_dir, exist_ok=True)
    written: List[str] = []

    if fmt == "combined_pdf":
        combined = WordDocumentModel(title=f"{doc.title}_Merged", author=doc.author)
        combined.restore_snapshot(doc.snapshot())
        tmpl = extract_body_inner_html(doc.body_html) or "<p></p>"
        pages = [
            render_merged_html(tmpl, row)
            for row in doc.mail_merge_rows
        ]
        combined.body_html = '\n<div style="page-break-before:always;"></div>\n'.join(pages)
        safe_title = re.sub(r'[<>:"/\\|?*]+', "_", doc.title or "Document").strip() or "Document"
        out_p = os.path.join(out_dir, f"{safe_title}_MailMerge_All.pdf")
        export_document_pdf(combined, out_p)
        return [out_p]

    for idx, row in enumerate(doc.mail_merge_rows, start=1):
        clone = WordDocumentModel(title=f"{doc.title}_{idx:03d}", author=doc.author)
        clone.restore_snapshot(doc.snapshot())
        clone.body_html = render_merged_html(doc.body_html, row)
        label = next((v for v in row.values() if v), f"Recipient_{idx:03d}")
        safe_lbl = re.sub(r"[^a-zA-Z0-9_-]+", "_", label)[:28] or f"Rec_{idx:03d}"
        if fmt == "pdf":
            p = os.path.join(out_dir, f"{idx:03d}_{safe_lbl}.pdf")
            export_document_pdf(clone, p)
        elif fmt == "html":
            p = os.path.join(out_dir, f"{idx:03d}_{safe_lbl}.html")
            export_html5_document(clone, p)
        else:
            p = os.path.join(out_dir, f"{idx:03d}_{safe_lbl}.docx")
            save_docx(clone, p)
        written.append(p)
    return written
