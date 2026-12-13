"""
AutoXword AI Writing Assistant & Persona Engine:
- Offline Built-in Word Writer (Zero API key required): grammar polish, summarize, formal rewrite,
  executive memo draft, SWOT / action table generator, outline expansion
- Live Multi-Provider HTTPS clients (Gemini, DeepSeek, OpenAI, Copilot, Ollama, Custom OpenAI-compat)
"""

from __future__ import annotations
from dataclasses import dataclass
from datetime import datetime
import html as _html
import json
import re
from typing import Any, Dict, List, Optional, Tuple
import urllib.parse
import urllib.request

from .doc_audit import audit_academic_readiness, audit_document, compute_readability_score
from .doc_model import WordDocumentModel, extract_body_inner_html


PROVIDER_INFO: Dict[str, Dict[str, Any]] = {
    "local": {"label": "Built-in Free AI (Offline)", "url": "", "default_model": "builtin-word-v1"},
    "ollama": {"label": "Ollama (Local LLM)", "url": "http://127.0.0.1:11434", "default_model": "llama3.2"},
    "lmstudio": {"label": "LM Studio (Local LLM)", "url": "http://127.0.0.1:1234/v1", "default_model": "local-model"},
    "llamacpp": {"label": "llama.cpp Server (Local LLM)", "url": "http://127.0.0.1:8080/v1", "default_model": "local-gguf"},
    "gemini": {"label": "Google Gemini API", "url": "https://generativelanguage.googleapis.com", "default_model": "gemini-2.5-flash"},
    "groq": {"label": "Groq (Free Tier)", "url": "https://api.groq.com/openai/v1", "default_model": "llama-3.3-70b-versatile"},
    "openrouter": {"label": "OpenRouter (:free Models)", "url": "https://openrouter.ai/api/v1", "default_model": "openrouter/free"},
    "deepseek": {"label": "DeepSeek API", "url": "https://api.deepseek.com/v1", "default_model": "deepseek-chat"},
    "openai": {"label": "OpenAI ChatGPT API", "url": "https://api.openai.com/v1", "default_model": "gpt-4o-mini"},
    "copilot": {"label": "GitHub / Copilot Models", "url": "https://models.inference.ai.azure.com", "default_model": "openai/gpt-4o"},
}

AI_PERSONA_PRESETS: List[Tuple[str, str, str]] = [
    ("direct", "Direct Concise Editor", "Edit concisely with clear structure and zero fluff."),
    ("executive", "Executive Strategy Chief", "Frame drafts with KPIs, risks, and decision bullets."),
    ("academic", "Academic Peer Reviewer", "Formal scholarly tone with rigorous logic and citations."),
    ("legal_formal", "Corporate Legal & Compliance", "Precise unambiguous clauses and formal obligations."),
    ("creative", "Editorial Copywriter", "Engaging narrative flow with vivid clarity."),
]


@dataclass
class DocActionSuggestion:
    action_type: str  # append_html | insert_toc | autofix | none
    label: str
    payload: str = ""


def _ensure_http_url(url: str) -> str:
    parsed = urllib.parse.urlparse((url or "").strip())
    if parsed.scheme not in ("http", "https") or not parsed.netloc:
        raise ValueError("Provider endpoint URL must begin with http:// or https://")
    return url.strip().rstrip("/")


def list_ollama_models(base_url: str = "http://127.0.0.1:11434") -> List[str]:
    clean = _ensure_http_url(base_url)
    req = urllib.request.Request(f"{clean}/api/tags", method="GET")
    with urllib.request.urlopen(req, timeout=4) as resp:
        data = json.loads(resp.read(2 * 1024 * 1024).decode("utf-8"))
    return [str(m.get("name") or "") for m in (data.get("models") or []) if m.get("name")]


_GREETING_RE = re.compile(
    r"^(hi|hey|hello|halo|hai|yo|hola|bonjour|nihao|你好|apa kabar|good morning|good afternoon|"
    r"good evening|selamat pagi|selamat siang|selamat sore|selamat malam|thanks|thank you|makasih|terima kasih)[!.? ]*$"
)


def _handle_meta_or_datetime_query(
    prompt: str,
    lang: str = "id",
    provider_label: str = "Local Free AI",
    model_name: str = "builtin-word-v1",
    persona: str = "direct",
) -> Optional[str]:
    ql = (prompt or "").strip().lower()
    if not ql:
        return None
    if re.search(
        r"\b(hari ini hari apa|sekarang hari apa|hari apa sekarang|hari apa ini|tanggal berapa|jam berapa|"
        r"what day is (?:it|today)|what is today'?s date|what date is it|what time is it)\b",
        ql,
    ):
        now = datetime.now()
        if lang == "id":
            days_id = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
            months_id = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"]
            return f"Hari ini: {days_id[now.weekday()]}, {now.day} {months_id[now.month - 1]} {now.year} ({now.strftime('%H:%M')} waktu lokal)."
        return f"Today is {now.strftime('%A, %B %d, %Y (%H:%M local time)')}."

    if re.search(
        r"\b(apa model ai|model ai apa|pakai ai apa|pakai model apa|siapa kamu|siapa anda|"
        r"what ai model|which model|what model are you|who are you|active model)\b",
        ql,
    ):
        p_name = next((p[1] for p in AI_PERSONA_PRESETS if p[0] == persona), AI_PERSONA_PRESETS[0][1])
        if lang == "id":
            if "built-in" in provider_label.lower() or "local" in provider_label.lower():
                return (
                    f"Engine aktif: Built-in Local Word AI (offline, tanpa model LLM eksternal).\n"
                    f"Persona aktif: {p_name}.\n"
                    "Untuk memakai model LLM (Ollama, Gemini, Groq, OpenRouter, DeepSeek, atau OpenAI), klik 'API'."
                )
            return f"Engine aktif: {provider_label}\nModel aktif: {model_name}\nPersona aktif: {p_name}."
        return f"Active Engine: {provider_label}\nActive Model: {model_name}\nActive Persona: {p_name}."
    return None


def _is_non_doc_general_question(ql: str) -> bool:
    doc_terms = (
        "doc", "dokumen", "document", "word", "paragraf", "paragraph", "kalimat", "sentence",
        "ringkas", "summar", "grammar", "ejaan", "audit", "perbaiki", "fix", "formal", "rewrite",
        "tulis ulang", "memo", "proposal", "surat", "draft", "toc", "daftar isi", "heading",
        "judul", "readability", "flesch", "terjemah", "translate", "halaman", "page", "kata", "words",
    )
    if any(t in ql for t in doc_terms):
        return False
    general_cues = (
        "siapa", "siapakah", "artis", "aktor", "presiden", "menteri", "ibukota", "ibu kota",
        "negara", "kota", "film", "lagu", "bola", "sejarah", "cuaca", "berita", "terbaik",
        "menurutmu", "menurut anda", "kenapa ", "mengapa ", "kapan ", "dimana ", "di mana ",
        "who is ", "who are ", "what is the capital", "weather", "best ",
    )
    return any(c in ql for c in general_cues)


def _run_offline_writer(
    doc: WordDocumentModel, prompt: str, selected_text: str, skill: str, lang: str = "id",
) -> Tuple[str, Optional[DocActionSuggestion]]:
    stats = doc.get_statistics()
    q = (prompt or "").strip()
    p_low = q.lower()
    src_txt = (selected_text or "").strip()

    if not q:
        return (
            "Masukkan instruksi atau pertanyaan tentang dokumen Anda." if lang == "id"
            else "Enter a writing request or question about your document.",
            None,
        )

    meta_ans = _handle_meta_or_datetime_query(q, lang=lang)
    if meta_ans:
        return meta_ans, None

    if _GREETING_RE.fullmatch(p_low):
        if lang == "id":
            msg = (
                f"Halo! Saya Local Free AI untuk AutoXword (Offline, Tanpa Kredit).\n"
                f"Dokumen aktif: '{doc.title}' ({stats['words']} kata, {stats['headings']} heading, ~{stats['pages']} halaman).\n"
                "Contoh perintah yang bisa Anda ketik:\n"
                "- 'ringkas dokumen ini'\n"
                "- 'audit tata bahasa & ejaan'\n"
                "- 'tulis ulang paragraf lebih formal'\n"
                "- 'buatkan memo proyek Q1'\n"
                "- 'perbarui daftar isi'"
            )
        else:
            msg = (
                f"Hello! I am Local Free AI for AutoXword (Offline, Zero Credit).\n"
                f"Active document: '{doc.title}' ({stats['words']} words, {stats['headings']} headings, ~{stats['pages']} page(s)).\n"
                "Try asking:\n"
                "- 'summarize document'\n"
                "- 'audit & fix grammar'\n"
                "- 'rewrite selection formally'\n"
                "- 'draft an executive memo'\n"
                "- 'refresh table of contents'"
            )
        return msg, None

    if p_low in ("help", "bantuan", "menu", "what can you do", "bisa apa", "?"):
        msg = (
            f"Workspace aktif: '{doc.title}' ({stats['words']} kata, {stats['paragraphs']} paragraf).\n"
            "Kemampuan offline: ringkas isi dokumen, audit struktur/ejaan/keterbacaan, tulis ulang formal, "
            "buat draft memo/proposal/bagian baru, dan sisipkan/perbarui Daftar Isi."
            if lang == "id" else
            f"Active document: '{doc.title}' ({stats['words']} words, {stats['paragraphs']} paragraphs).\n"
            "Offline capabilities: summarize document, audit structure/grammar/readability, formal rewrite, "
            "draft memo/proposal sections, and insert/refresh Table of Contents."
        )
        return msg, None

    if skill == "abstract" or any(k in p_low for k in ("abstrak", "abstract", "intisar")):
        sents = [s.strip() for s in re.split(r"(?<=[.!?])\s+", doc.plain_text()) if len(s.strip()) > 25]
        core = sents[:3] if sents else ["Penelitian ini mengkaji penyelesaian masalah berbasis data secara sistematis."]
        if lang == "id":
            abs_html = (
                '<h2 style="color:#185ABD;">ABSTRAK</h2>'
                f'<p><b>Latar Belakang:</b> {_html.escape(core[0])}</p>'
                f'<p><b>Metode &amp; Hasil:</b> {_html.escape(" ".join(core[1:]) if len(core) > 1 else "Pendekatan sistematis diterapkan untuk mengevaluasi objek kajian dan menghasilkan temuan terukur.")}</p>'
                '<p><i>Kata Kunci: Skripsi, Analisis, Metodologi, Evaluasi.</i></p>'
            )
            return "Menyiapkan draf Abstrak terstruktur dari isi dokumen aktif.", DocActionSuggestion("append_html", "Sisipkan Abstrak Terstruktur", abs_html)
        abs_html = (
            '<h2 style="color:#185ABD;">Abstract</h2>'
            f'<p><b>Background &amp; Objective:</b> {_html.escape(core[0])}</p>'
            f'<p><b>Methods &amp; Findings:</b> {_html.escape(" ".join(core[1:]) if len(core) > 1 else "A structured empirical evaluation was performed to validate research hypotheses.")}</p>'
            '<p><i>Keywords: Thesis, Methodology, Empirical Analysis.</i></p>'
        )
        return "Drafted a structured Academic Abstract from current document content.", DocActionSuggestion("append_html", "Insert Academic Abstract", abs_html)

    if skill == "literature" or any(k in p_low for k in ("matriks", "matrix", "terdahulu", "literature review", "tinjauan pustaka")):
        hc = doc.doc_theme.heading_color
        mat_html = (
            f'<h2 style="color:{hc};">Matriks Penelitian Terdahulu / Literature Review Matrix</h2>'
            '<table border="1" cellspacing="0" cellpadding="6" width="100%">'
            f'<tr style="background:{hc}; color:#FFFFFF;"><th>Peneliti (Tahun)</th><th>Topik / Fokus</th><th>Metode</th><th>Temuan &amp; Research Gap</th></tr>'
            '<tr><td>Creswell (2018)</td><td>Desain Penelitian Campuran</td><td>Mixed Methods</td><td>Kerangka validasi triangulasi data; perlu adaptasi domain lokal.</td></tr>'
            '<tr><td>Sugiyono (2022)</td><td>Metodologi Kuantitatif</td><td>Survei &amp; Regresi</td><td>Instrumen uji validitas/reliabilitas; belum membahas otomasi laporan.</td></tr>'
            '</table><p></p>'
        )
        return "Disiapkan tabel Matriks Penelitian Terdahulu (Bab II Tinjauan Pustaka).", DocActionSuggestion("append_html", "Sisipkan Matriks Pustaka", mat_html)

    if skill == "thesis_check" or any(k in p_low for k in ("skripsi", "thesis", "bimbingan", "sidang", "plagiar", "sitasi", "daftar pustaka")):
        issues = audit_document(doc) + audit_academic_readiness(doc)
        if not issues:
            msg_ok = "Dokumen lolos pemeriksaan kelayakan skripsi: heading, nada akademik, dan sitasi rapi." if lang == "id" else "Thesis compliance check passed: structure, academic tone, and citations look clean."
            return msg_ok, None
        rep = "\n".join(f"[{it.severity.upper()}] {it.category}: {it.message}" for it in issues)
        return f"Hasil Audit Skripsi ({len(issues)} temuan):\n{rep}", DocActionSuggestion("autofix", "Jalankan Perbaikan Otomatis", "")

    if skill == "summarize" or "summar" in p_low or "ringkas" in p_low:
        sentences = [s.strip() for s in re.split(r"(?<=[.!?])\s+", doc.plain_text()) if len(s.strip()) > 20]
        bullets = sentences[:4] or ["No body sentences found yet; add paragraphs to summarize."]
        html_out = (
            f'<div style="background:#EFF6FF; border-left:4px solid #185ABD; padding:10px 14px; margin:8px 0;">'
            f'<p style="font-weight:bold; color:#185ABD;">Executive Summary</p><ul>'
            + "".join(f"<li>{_html.escape(b)}</li>" for b in bullets)
            + "</ul></div>"
        )
        plain_out = "Executive Summary:\n" + "\n".join(f"- {b}" for b in bullets)
        return plain_out, DocActionSuggestion("append_html", "Insert Executive Summary Box", html_out)

    if skill == "grammar" or any(k in p_low for k in ("grammar", "clarity", "audit", "perbaiki", "ejaan")):
        issues = audit_document(doc)
        if not issues:
            return "Document audit passed with 0 issues. Structure, spacing, and heading hierarchy look crisp.", DocActionSuggestion("autofix", "Run Clean Whitespace Pass", "")
        rep = "\n".join(f"[{it.severity.upper()}] {it.category}: {it.message}" for it in issues)
        return f"Found {len(issues)} issue(s):\n{rep}", DocActionSuggestion("autofix", "Auto-Fix Formatting & Headings", "")

    if skill == "formal" or any(k in p_low for k in ("formal", "rewrite", "tulis ulang", "rapikan kalimat")):
        target = src_txt or (doc.plain_text().splitlines()[-1] if doc.plain_text() else "We will proceed with the plan shortly.")
        polished = re.sub(r"\bcan't\b", "cannot", target, flags=re.I)
        polished = re.sub(r"\bwon't\b", "will not", polished, flags=re.I)
        polished = re.sub(r"\bdon't\b", "do not", polished, flags=re.I)
        polished = re.sub(r"\bASAP\b", "at the earliest opportunity", polished, flags=re.I)
        polished = re.sub(r"\s{2,}", " ", polished).strip()
        if not polished.endswith("."):
            polished += "."
        return (
            f"Polished Formal Revision:\n{polished}",
            DocActionSuggestion("append_html", "Insert Polished Paragraph", f"<p>{_html.escape(polished)}</p>"),
        )

    if any(k in p_low for k in ("toc", "daftar isi", "table of contents")):
        return (
            f"Ready to insert or refresh Table of Contents from {stats['headings']} heading(s) in '{doc.title}'.",
            DocActionSuggestion("insert_toc", "Insert / Refresh Table of Contents", ""),
        )

    if any(k in p_low for k in ("stat", "readability", "flesch", "skor", "hitung kata", "word count")):
        flesch = compute_readability_score(doc.plain_text())
        return (
            f"Document '{doc.title}': {stats['words']} words, {stats['paragraphs']} paragraphs, "
            f"{stats['headings']} headings (~{stats['pages']} page(s)), Flesch Readability: {flesch}/100.",
            None,
        )

    if skill == "memo" or any(k in p_low for k in ("memo", "proposal", "surat", "draft")) or (
        "buatkan" in p_low and not _is_non_doc_general_question(p_low)
    ):
        topic = q or "Operational Initiative"
        draft_html = (
            f'<h2 style="color:#185ABD;">{_html.escape(topic[:80])}</h2>'
            '<p><b>1. Objective:</b> Establish clear accountability, measurable deliverables, and predictable timeline milestones.</p>'
            '<ul><li><b>Phase 1 (Weeks 1-2):</b> Baseline requirements &amp; stakeholder alignment.</li>'
            '<li><b>Phase 2 (Weeks 3-4):</b> Pilot execution, telemetry review, and quality audit.</li></ul>'
        )
        return (
            f"Drafted structured section for: '{topic[:60]}' ({stats['words']} existing doc words).",
            DocActionSuggestion("append_html", "Insert Drafted Section into Document", draft_html),
        )

    if _is_non_doc_general_question(p_low):
        return (
            (
                f"Pertanyaan '{q}' bersifat pengetahuan umum dan tidak tersedia pada mode offline AutoXword.\n"
                "Built-in Free AI berjalan offline khusus untuk ringkasan, audit, dan penulisan dokumen Word.\n"
                "Untuk tanya-jawab umum, pilih LLM eksternal (Gemini / Groq / OpenRouter / Ollama) via tombol 'API'."
                if lang == "id" else
                f"'{q}' is a general-knowledge question outside offline Word document editing.\n"
                "Choose an external LLM (Gemini / Groq / OpenRouter / Ollama) via 'API' for general Q&A."
            ),
            None,
        )

    return (
        (
            f"Belum ada perintah dokumen yang cocok untuk '{q}'.\n"
            "Coba ketik: 'ringkas dokumen', 'audit ejaan', 'tulis ulang formal', 'buatkan memo ...', atau 'perbarui daftar isi'."
            if lang == "id" else
            f"No matching Word editing command for '{q}'.\n"
            "Try: 'summarize document', 'audit grammar', 'rewrite formally', 'draft memo ...', or 'refresh table of contents'."
        ),
        None,
    )


def _call_openai_compat(
    url: str,
    api_key: str,
    model: str,
    system_prompt: str,
    user_prompt: str,
    history: Optional[List[Tuple[str, str]]] = None,
) -> str:
    clean = _ensure_http_url(url)
    ep = clean if clean.endswith("/chat/completions") else f"{clean}/chat/completions"
    messages: List[Dict[str, str]] = [{"role": "system", "content": system_prompt}]
    if history:
        for h_role, h_txt in history[-6:]:
            role = "assistant" if str(h_role).lower() == "assistant" else "user"
            clean_h = str(h_txt or "").strip()
            if clean_h:
                messages.append({"role": role, "content": clean_h[:800]})
    messages.append({"role": "user", "content": user_prompt})
    body = json.dumps({
        "model": model,
        "messages": messages,
        "temperature": 0.4,
    }).encode("utf-8")
    headers = {"Content-Type": "application/json"}
    if api_key.strip():
        headers["Authorization"] = f"Bearer {api_key.strip()}"
    req = urllib.request.Request(ep, data=body, headers=headers, method="POST")
    with urllib.request.urlopen(req, timeout=25) as resp:
        data = json.loads(resp.read(4 * 1024 * 1024).decode("utf-8"))
    choices = data.get("choices") or []
    return str(((choices[0] if choices else {}).get("message") or {}).get("content") or "").strip()


def ask_document_assistant(
    doc: WordDocumentModel,
    cfg: Dict[str, Any],
    prompt: str,
    selected_text: str = "",
    skill: str = "auto",
    lang: Optional[str] = None,
    history: Optional[List[Tuple[str, str]]] = None,
) -> Tuple[str, str, Optional[DocActionSuggestion]]:
    eff_lang = str(lang or cfg.get("language") or "id")
    prov = str(cfg.get("ai_provider") or "local")
    persona = str(cfg.get("ai_persona") or "direct")
    if prov == "local":
        ans, sug = _run_offline_writer(doc, prompt, selected_text, skill, lang=eff_lang)
        return PROVIDER_INFO["local"]["label"], ans, sug

    info = PROVIDER_INFO.get(prov, PROVIDER_INFO["openai"])
    model_name = str(cfg.get(f"{prov}_model") or info["default_model"])
    meta_ans = _handle_meta_or_datetime_query(
        prompt, lang=eff_lang, provider_label=info["label"], model_name=model_name, persona=persona
    )
    if meta_ans:
        return info["label"], meta_ans, None

    sys_msg = next((p[2] for p in AI_PERSONA_PRESETS if p[0] == persona), AI_PERSONA_PRESETS[0][2])
    context = doc.plain_text()[:3500]
    full_user = f"Document Title: {doc.title}\nExcerpt:\n{context}\n\nSelected Text:\n{selected_text[:800]}\n\nUser Request:\n{prompt}"

    try:
        if prov == "ollama":
            clean = _ensure_http_url("http://127.0.0.1:11434")
            body = json.dumps({
                "model": str(cfg.get("ollama_model") or "llama3.2"),
                "prompt": f"{sys_msg}\n\n{full_user}",
                "stream": False,
            }).encode("utf-8")
            req = urllib.request.Request(f"{clean}/api/generate", data=body, headers={"Content-Type": "application/json"}, method="POST")
            with urllib.request.urlopen(req, timeout=25) as resp:
                data = json.loads(resp.read(4 * 1024 * 1024).decode("utf-8"))
            txt = str(data.get("response") or "").strip()
            return "Ollama (Local LLM)", txt, DocActionSuggestion("append_html", "Insert AI Output into Doc", f"<p>{_html.escape(txt)}</p>")

        if prov == "gemini":
            key = str(cfg.get("gemini_api_key") or "").strip()
            model = str(cfg.get("gemini_model") or "gemini-2.5-flash")
            ep = f"https://generativelanguage.googleapis.com/v1beta/models/{urllib.parse.quote(model)}:generateContent?key={urllib.parse.quote(key)}"
            body = json.dumps({"contents": [{"parts": [{"text": f"{sys_msg}\n\n{full_user}"}]}]}).encode("utf-8")
            req = urllib.request.Request(ep, data=body, headers={"Content-Type": "application/json"}, method="POST")
            with urllib.request.urlopen(req, timeout=25) as resp:
                data = json.loads(resp.read(4 * 1024 * 1024).decode("utf-8"))
            cands = data.get("candidates") or []
            parts = (((cands[0] if cands else {}).get("content") or {}).get("parts") or [])
            txt = str((parts[0] if parts else {}).get("text") or "").strip()
            return "Google Gemini API", txt, DocActionSuggestion("append_html", "Insert AI Output into Doc", f"<p>{_html.escape(txt)}</p>")

        info = PROVIDER_INFO.get(prov, PROVIDER_INFO["openai"])
        key = str(cfg.get(f"{prov}_api_key") or "").strip()
        model = str(cfg.get(f"{prov}_model") or info["default_model"])
        txt = _call_openai_compat(info["url"], key, model, sys_msg, full_user, history=history)
        return info["label"], txt, DocActionSuggestion("append_html", "Insert AI Output into Doc", f"<p>{_html.escape(txt)}</p>")
    except Exception as ex:
        ans, sug = _run_offline_writer(doc, prompt, selected_text, skill, lang=eff_lang)
        return f"Built-in Fallback (API error: {str(ex)[:60]})", ans, sug


def apply_ai_suggestion(doc: WordDocumentModel, suggestion: DocActionSuggestion) -> str:
    if suggestion.action_type == "append_html" and suggestion.payload:
        doc.push_undo()
        inner = extract_body_inner_html(doc.body_html)
        doc.body_html = (inner + "\n" + suggestion.payload).strip()
        doc.is_dirty = True
        return "Inserted AI content into document."
    if suggestion.action_type == "insert_toc":
        doc.push_undo()
        doc.upsert_toc_into_body()
        doc.is_dirty = True
        return "Inserted refreshed Table of Contents."
    if suggestion.action_type == "autofix":
        n = auto_fix_document_issues(doc)
        return f"Auto-fixed {n} document issue(s)."
    return "No changes applied."
