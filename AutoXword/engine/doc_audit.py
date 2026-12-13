"""
AutoXword Readability, Formatting & Document Consistency Audit Engine.
Computes authentic Flesch Reading Ease, checks Heading hierarchy, paragraph density,
unresolved review comments, double spacing, and executes one-click Auto-Fix.
"""

from __future__ import annotations
from dataclasses import dataclass
import re
from typing import List

from .doc_model import WordDocumentModel, extract_body_inner_html


@dataclass
class DocAuditIssue:
    severity: str   # warning | info | error
    category: str   # Structure | Typography | Readability | Review
    message: str


def _count_syllables(word: str) -> int:
    w = re.sub(r"[^a-z]", "", word.lower())
    if not w:
        return 0
    if len(w) <= 3:
        return 1
    w = re.sub(r"(?:[^laeiouy]es|ed|[^laeiouy]e)$", "", w)
    w = re.sub(r"^y", "", w)
    groups = re.findall(r"[aeiouy]{1,2}", w)
    return max(1, len(groups))


def compute_readability_score(plain_text: str) -> float:
    words = re.findall(r"\b[a-zA-Z]+\b", plain_text)
    sentences = [s for s in re.split(r"[.!?]+", plain_text) if s.strip()]
    if not words or not sentences:
        return 100.0
    syllables = sum(_count_syllables(w) for w in words)
    wps = len(words) / max(1, len(sentences))
    spw = syllables / max(1, len(words))
    score = 206.835 - 1.015 * wps - 84.6 * spw
    return round(max(0.0, min(100.0, score)), 1)


def audit_document(doc: WordDocumentModel) -> List[DocAuditIssue]:
    issues: List[DocAuditIssue] = []
    stats = doc.get_statistics()
    plain = doc.plain_text()
    headings = doc.extract_headings()

    if not headings:
        issues.append(DocAuditIssue("warning", "Structure", "Document has no H1/H2/H3 headings (Navigation Pane outline is empty)."))
    else:
        levels = [lvl for lvl, _ in headings]
        for i in range(1, len(levels)):
            if levels[i] - levels[i - 1] > 1:
                issues.append(DocAuditIssue(
                    "warning", "Structure",
                    f"Heading level jumps from H{levels[i - 1]} to H{levels[i]} ('{headings[i][1]}').",
                ))
                break

    if "  " in plain:
        issues.append(DocAuditIssue("info", "Typography", "Detected redundant consecutive spaces in paragraphs."))

    for idx_p, para in enumerate(plain.splitlines(), start=1):
        wc = len(para.split())
        if wc > 140:
            issues.append(DocAuditIssue(
                "warning", "Readability",
                f"Paragraph {idx_p} has {wc} words (>140); consider splitting for executive scanning.",
            ))

    flesch = compute_readability_score(plain)
    if stats["words"] >= 20 and flesch < 35.0:
        issues.append(DocAuditIssue(
            "info", "Readability",
            f"Flesch Reading Ease is {flesch} (dense/technical prose); consider shorter sentences.",
        ))

    open_cmts = stats["open_comments"]
    if open_cmts > 0:
        issues.append(DocAuditIssue("info", "Review", f"{open_cmts} unresolved review comment(s) remain."))

    pending_chg = sum(1 for c in doc.track_changes if c.accepted is None)
    if pending_chg > 0:
        issues.append(DocAuditIssue("info", "Review", f"{pending_chg} pending tracked change(s) await Accept/Reject."))

    if stats["words"] == 0:
        issues.append(DocAuditIssue("error", "Content", "Document body contains no words."))

    return issues


_INFORMAL_EXPANSIONS = {
    "yg": "yang", "dgn": "dengan", "utk": "untuk", "tsb": "tersebut", "krn": "karena",
    "sdh": "sudah", "blm": "belum", "tdk": "tidak", "dg": "dengan", "dlm": "dalam",
    "dr": "dari", "pd": "pada", "shg": "sehingga", "spy": "supaya", "bhw": "bahwa",
    "enggak": "tidak", "nggak": "tidak", "gak": "tidak", "gk": "tidak",
    "don't": "do not", "can't": "cannot", "won't": "will not", "isn't": "is not",
    "aren't": "are not", "wasn't": "was not", "weren't": "were not", "didn't": "did not",
    "doesn't": "does not", "haven't": "have not", "hasn't": "has not",
}


def audit_academic_readiness(doc: WordDocumentModel) -> List[DocAuditIssue]:
    """Audit thesis/skripsi readiness: informal abbreviations, orphaned citations, margins & spacing."""
    issues: List[DocAuditIssue] = []
    plain = doc.plain_text()
    low = plain.lower()
    headings = doc.extract_headings()

    # 1. Informal / texting abbreviations & English contractions in academic text
    found_inf: List[str] = []
    for abbr in _INFORMAL_EXPANSIONS:
        if re.search(rf"(?<!\w){re.escape(abbr)}(?!\w)", low):
            found_inf.append(abbr)
    for pron in ("aku", "gue", "gw", "lo", "lu", "banget", "kayak", "gimana", "gonna", "wanna", "kinda"):
        if re.search(rf"\b{pron}\b", low):
            found_inf.append(pron)
    if found_inf:
        sample = ", ".join(sorted(set(found_inf))[:8])
        issues.append(DocAuditIssue(
            "warning",
            "Academic Tone",
            f"Found informal/abbreviation token(s): {sample}. Expand to formal Indonesian/English before submission.",
        ))

    # 2. In-text citation vs References check
    in_text_numeric = set(re.findall(r"\[(\d{1,3})\]", plain))
    in_text_author_yr = re.findall(r"\(([A-Z][A-Za-z\-]+(?:\s+et\s+al\.)?,\s*(?:19|20)\d{2}[a-z]?)\)", plain)
    if (in_text_numeric or in_text_author_yr) and not doc.citations:
        issues.append(DocAuditIssue(
            "warning",
            "Citations",
            f"Detected {len(in_text_numeric) + len(in_text_author_yr)} in-text citation(s), but Reference List is empty.",
        ))
    elif in_text_numeric and doc.citations:
        max_ref = max((int(n) for n in in_text_numeric if n.isdigit()), default=0)
        if max_ref > len(doc.citations):
            issues.append(DocAuditIssue(
                "error",
                "Citations",
                f"In-text citation [{max_ref}] exceeds registered References count ({len(doc.citations)}).",
            ))

    # 3. Thesis chapter & abstract completeness heuristics
    if any("bab " in t.lower() or "chapter " in t.lower() for _, t in headings):
        if "abstrak" not in low and "abstract" not in low:
            issues.append(DocAuditIssue("info", "Thesis Structure", "Consider adding an Abstrak / Abstract section before BAB I / Chapter 1."))
        if round(doc.section.line_spacing, 2) < 1.45:
            issues.append(DocAuditIssue(
                "info",
                "Thesis Formatting",
                f"Line spacing is {doc.section.line_spacing}; most university theses require 1.5 or 2.0 spacing.",
            ))
        if doc.section.margin_left_mm < 35.0:
            issues.append(DocAuditIssue(
                "info",
                "Thesis Margins",
                f"Left margin is {doc.section.margin_left_mm} mm; Indonesian standard thesis binding uses 4-4-3-3 cm (40 mm left/top, 30 mm right/bottom).",
            ))

    return issues


def auto_fix_academic_style(doc: WordDocumentModel) -> int:
    """Expand casual abbreviations & contractions in text nodes without touching HTML tags."""
    doc.push_undo()
    html = extract_body_inner_html(doc.body_html) or "<p></p>"
    parts = re.split(r"(<[^>]+>)", html)
    fixes = 0
    for i in range(0, len(parts), 2):
        seg = parts[i]
        if not seg:
            continue
        for abbr, repl in _INFORMAL_EXPANSIONS.items():
            pat = re.compile(rf"(?<!\w)({re.escape(abbr)})(?!\w)", re.I)
            def _sub(m: re.Match, r_txt: str = repl) -> str:
                nonlocal fixes
                orig = m.group(1)
                fixes += 1
                if orig and orig[0].isupper():
                    return r_txt[0].upper() + r_txt[1:]
                return r_txt
            seg = pat.sub(_sub, seg)
        parts[i] = seg
    if fixes > 0:
        doc.body_html = "".join(parts)
        doc.is_dirty = True
    return fixes


def auto_fix_document_issues(doc: WordDocumentModel) -> int:
    """Clean double spaces outside HTML tags, ensure primary H1 heading exists, normalize empty breaks."""
    doc.push_undo()
    fixed = 0
    html = extract_body_inner_html(doc.body_html) or "<p></p>"

    parts = re.split(r"(<[^>]+>)", html)
    changed_space = False
    for i in range(0, len(parts), 2):
        if parts[i] and "  " in parts[i]:
            parts[i] = re.sub(r" {2,}", " ", parts[i])
            changed_space = True
    if changed_space:
        html = "".join(parts)
        fixed += 1

    # Add top H1 heading from document title if none exist
    if not doc.extract_headings():
        import html as _h
        html = f'<h1 style="color:{doc.doc_theme.heading_color};">{_h.escape(doc.title)}</h1>\n' + html
        fixed += 1

    if fixed > 0:
        doc.body_html = html
        doc.is_dirty = True
    return fixed


COMMON_MISSPELLINGS: dict[str, str] = {
    "teh": "the", "recieve": "receive", "seperate": "separate", "definately": "definitely",
    "occured": "occurred", "managment": "management", "goverment": "government",
    "acheive": "achieve", "accomodate": "accommodate", "arguement": "argument",
    "beleive": "believe", "calender": "calendar", "commitee": "committee",
    "concious": "conscious", "embarass": "embarrass", "enviroment": "environment",
    "existance": "existence", "foward": "forward", "guarentee": "guarantee",
    "independant": "independent", "knowlege": "knowledge", "maintainance": "maintenance",
    "neccessary": "necessary", "ocassion": "occasion", "persue": "pursue",
    "prefered": "preferred", "priviledge": "privilege", "publically": "publicly",
    "recomend": "recommend", "refered": "referred", "relavant": "relevant",
    "rythm": "rhythm", "succesful": "successful", "tommorow": "tomorrow",
    "untill": "until", "wether": "whether", "wich": "which",
    "absense": "absence", "acceptible": "acceptable", "accidentaly": "accidentally",
    "acknowlege": "acknowledge", "acquaintence": "acquaintance", "addres": "address",
    "agressive": "aggressive", "alot": "a lot", "amatuer": "amateur",
    "apparant": "apparent", "appearence": "appearance", "appreciate": "appreciate",
    "assasination": "assassination", "basicly": "basically", "begining": "beginning",
    "benificial": "beneficial", "buisness": "business", "catagory": "category",
    "changable": "changeable", "collegue": "colleague", "comming": "coming",
    "committment": "commitment", "comparision": "comparison", "competant": "competent",
    "completly": "completely", "congradulations": "congratulations", "consistant": "consistent",
    "continous": "continuous", "criterias": "criteria", "curiculum": "curriculum",
    "decieve": "deceive", "desparate": "desperate", "develope": "develop",
    "developement": "development", "diffrence": "difference", "dilema": "dilemma",
    "disapear": "disappear", "disapoint": "disappoint", "doccument": "document",
    "ecstacy": "ecstasy", "efficent": "efficient", "eigth": "eighth",
    "eligable": "eligible", "equiptment": "equipment", "especialy": "especially",
    "exagerate": "exaggerate", "excellant": "excellent", "excersize": "exercise",
    "expierience": "experience", "extreemly": "extremely", "faciliate": "facilitate",
    "familar": "familiar", "finaly": "finally", "florescent": "fluorescent",
    "foriegn": "foreign", "fourty": "forty", "freind": "friend",
    "fulfil": "fulfill", "futher": "further", "grammer": "grammar",
    "greatful": "grateful", "happend": "happened", "harasss": "harass",
    "hieght": "height", "humorous": "humorous", "hygeine": "hygiene",
    "ignorence": "ignorance", "imediate": "immediate", "immediatly": "immediately",
    "incidently": "incidentally", "influencial": "influential", "iniciative": "initiative",
    "innoculate": "inoculate", "inteligence": "intelligence", "intresting": "interesting",
    "irresistable": "irresistible", "jealousy": "jealousy", "judgement": "judgment",
    "liason": "liaison", "libary": "library", "licenese": "license",
    "lightening": "lightning", "likelyhood": "likelihood", "logistical": "logistical",
    "lonliness": "loneliness", "maby": "maybe", "milenium": "millennium",
    "miniture": "miniature", "mischevious": "mischievous", "mispell": "misspell",
    "natuarlly": "naturally", "negociate": "negotiate", "noticable": "noticeable",
    "occurence": "occurrence", "omision": "omission", "oportunity": "opportunity",
    "optimisim": "optimism", "orginal": "original", "outragous": "outrageous",
    "parrallel": "parallel", "particuarly": "particularly", "pasttime": "pastime",
    "percieve": "perceive", "performence": "performance", "permenant": "permanent",
    "personel": "personnel", "pharoah": "pharaoh", "plagarize": "plagiarize",
    "posession": "possession", "potencial": "potential", "practicle": "practical",
    "precede": "precede", "preformance": "performance", "preperation": "preparation",
    "presense": "presence", "principaly": "principally", "proccess": "process",
    "professer": "professor", "programing": "programming", "promiss": "promise",
    "pronounciation": "pronunciation", "proove": "prove", "questionaire": "questionnaire",
    "realy": "really", "reccomend": "recommend", "referrence": "reference",
    "rehersal": "rehearsal", "religous": "religious", "rememeber": "remember",
    "repitition": "repetition", "resistence": "resistance", "responsability": "responsibility",
    "restarant": "restaurant", "schedual": "schedule", "scedule": "schedule",
    "secratary": "secretary", "seige": "siege", "sentance": "sentence",
    "seperated": "separated", "sergeant": "sergeant", "severly": "severely",
    "similiar": "similar", "sincerly": "sincerely", "speach": "speech",
    "strenght": "strength", "submited": "submitted", "sucess": "success",
    "suceed": "succeed", "supercede": "supersede", "suprise": "surprise",
    "sysytem": "system", "technicaly": "technically", "temperture": "temperature",
    "tendancy": "tendency", "therefor": "therefore", "threshhold": "threshold",
    "togeather": "together", "tounge": "tongue", "truley": "truly",
    "tyrany": "tyranny", "unforseen": "unforeseen", "unfortunatly": "unfortunately",
    "unnecessery": "unnecessary", "useable": "usable", "vacume": "vacuum",
    "vegtable": "vegetable", "vehical": "vehicle", "visious": "vicious",
    "warrrent": "warrant", "weild": "wield", "whereever": "wherever",
    "wholly": "wholly", "writen": "written", "yeild": "yield",
}


THESAURUS_MAP: dict[str, list[str]] = {
    "good": ["excellent", "effective", "favorable", "robust", "valuable"],
    "bad": ["adverse", "deficient", "suboptimal", "detrimental", "unsatisfactory"],
    "fast": ["rapid", "swift", "expedited", "agile", "responsive"],
    "slow": ["gradual", "deliberate", "delayed", "measured", "sluggish"],
    "big": ["substantial", "significant", "expansive", "major", "comprehensive"],
    "small": ["modest", "concise", "compact", "minimal", "targeted"],
    "important": ["critical", "essential", "paramount", "pivotal", "strategic"],
    "show": ["demonstrate", "illustrate", "reveal", "indicate", "present"],
    "make": ["create", "develop", "produce", "establish", "construct"],
    "use": ["utilize", "employ", "leverage", "apply", "deploy"],
    "help": ["assist", "facilitate", "support", "enable", "advance"],
    "change": ["transform", "modify", "revise", "adapt", "refine"],
    "increase": ["expand", "accelerate", "elevate", "boost", "amplify"],
    "decrease": ["reduce", "minimize", "curtail", "mitigate", "streamline"],
    "plan": ["strategy", "roadmap", "blueprint", "framework", "initiative"],
    "problem": ["challenge", "bottleneck", "discrepancy", "obstacle", "risk"],
    "solution": ["resolution", "remedy", "approach", "mechanism", "countermeasure"],
    "report": ["briefing", "dossier", "memorandum", "summary", "analysis"],
    "clear": ["transparent", "concise", "unambiguous", "lucid", "explicit"],
    "strong": ["resilient", "compelling", "durable", "decisive", "formidable"],
    "team": ["department", "workgroup", "taskforce", "cohort", "unit"],
    "result": ["outcome", "deliverable", "finding", "impact", "output"],
    "goal": ["objective", "target", "benchmark", "milestone", "mandate"],
    "start": ["initiate", "launch", "commence", "establish", "inaugurate"],
    "finish": ["finalize", "complete", "conclude", "accomplish", "execute"],
    "improve": ["enhance", "optimize", "strengthen", "elevate", "upgrade"],
    "explain": ["clarify", "articulate", "elaborate", "detail", "outline"],
    "check": ["verify", "audit", "validate", "inspect", "review"],
    "find": ["identify", "discover", "locate", "uncover", "detect"],
    "need": ["require", "necessitate", "mandate", "demand", "warrant"],
    "give": ["provide", "deliver", "supply", "furnish", "allocate"],
    "get": ["obtain", "acquire", "procure", "secure", "retrieve"],
    "keep": ["maintain", "retain", "preserve", "sustain", "uphold"],
    "send": ["transmit", "dispatch", "forward", "submit", "deliver"],
    "buy": ["purchase", "procure", "acquire", "invest", "source"],
    "sell": ["market", "distribute", "offer", "commercialize", "supply"],
    "cost": ["expense", "expenditure", "outlay", "overhead", "investment"],
    "profit": ["margin", "earnings", "surplus", "yield", "return"],
    "growth": ["expansion", "progression", "upswing", "momentum", "scaling"],
    "risk": ["exposure", "vulnerability", "hazard", "uncertainty", "liability"],
    "safe": ["secure", "protected", "compliant", "reliable", "resilient"],
    "new": ["novel", "modern", "innovative", "updated", "emerging"],
    "old": ["legacy", "previous", "established", "prior", "outdated"],
    "high": ["elevated", "substantial", "peak", "superior", "pronounced"],
    "low": ["modest", "minimal", "subdued", "reduced", "baseline"],
    "hard": ["challenging", "complex", "rigorous", "demanding", "intricate"],
    "easy": ["straightforward", "seamless", "effortless", "streamlined", "intuitive"],
    "true": ["accurate", "factual", "verified", "authentic", "valid"],
    "false": ["inaccurate", "erroneous", "invalid", "unfounded", "misleading"],
    "work": ["operate", "function", "execute", "perform", "collaborate"],
    "meeting": ["briefing", "session", "summit", "conference", "review"],
    "agree": ["concur", "endorse", "approve", "align", "ratify"],
    "decide": ["determine", "resolve", "select", "conclude", "authorize"],
    "write": ["draft", "author", "compose", "document", "compile"],
    "read": ["review", "examine", "evaluate", "peruse", "assess"],
    "think": ["evaluate", "consider", "hypothesize", "conclude", "assess"],
    "know": ["understand", "comprehend", "recognize", "ascertain", "grasp"],
    "build": ["construct", "engineer", "architect", "assemble", "establish"],
    "fix": ["resolve", "remediate", "rectify", "repair", "correct"],
    "stop": ["halt", "suspend", "cease", "discontinue", "terminate"],
    "move": ["transfer", "relocate", "transition", "migrate", "shift"],
    "lead": ["direct", "spearhead", "guide", "supervise", "orchestrate"],
    "manage": ["administer", "oversee", "coordinate", "govern", "supervise"],
    "measure": ["quantify", "evaluate", "gauge", "benchmark", "track"],
    "compare": ["contrast", "benchmark", "juxtapose", "correlate", "evaluate"],
    "focus": ["concentrate", "prioritize", "center", "emphasize", "target"],
    "support": ["bolster", "reinforce", "sustain", "endorse", "underpin"],
    "create": ["generate", "formulate", "originate", "design", "produce"],
    "analyze": ["examine", "dissect", "investigate", "evaluate", "scrutinize"],
    "summary": ["synopsis", "overview", "abstract", "recap", "digest"],
    "example": ["illustration", "instance", "case", "specimen", "prototype"],
    "standard": ["benchmark", "protocol", "specification", "criterion", "norm"],
    "policy": ["guideline", "mandate", "regulation", "charter", "protocol"],
    "system": ["platform", "infrastructure", "architecture", "framework", "ecosystem"],
    "data": ["metrics", "records", "telemetry", "analytics", "datasets"],
    "error": ["defect", "anomaly", "discrepancy", "fault", "inaccuracy"],
    "success": ["achievement", "milestone", "attainment", "triumph", "efficacy"],
    "future": ["upcoming", "prospective", "forthcoming", "projected", "horizon"],
    "current": ["present", "prevailing", "ongoing", "existing", "contemporary"],
    "global": ["international", "worldwide", "enterprise-wide", "universal", "transnational"],
    "local": ["regional", "domestic", "on-premise", "localized", "community"],
}


def lookup_synonyms(word: str) -> List[str]:
    key = re.sub(r"[^a-zA-Z]", "", word or "").lower()
    if key in THESAURUS_MAP:
        return list(THESAURUS_MAP[key])
    for base, syns in THESAURUS_MAP.items():
        if key in syns:
            return [base] + [s for s in syns if s != key]
    return []


def check_spelling_and_grammar(plain_text: str) -> List[tuple[str, str, str]]:
    """Return list of (found_token, suggested_fix, reason)."""
    findings: List[tuple[str, str, str]] = []
    words = re.findall(r"\b[a-zA-Z]+\b", plain_text or "")
    seen = set()
    for i, w in enumerate(words):
        lw = w.lower()
        if lw in COMMON_MISSPELLINGS and lw not in seen:
            seen.add(lw)
            findings.append((w, COMMON_MISSPELLINGS[lw], "Spelling"))
        if i > 0 and lw == words[i - 1].lower() and f"dup:{lw}" not in seen:
            seen.add(f"dup:{lw}")
            findings.append((f"{words[i - 1]} {w}", words[i - 1], "Repeated word"))
    return findings


def audit_accessibility(doc: WordDocumentModel) -> List[DocAuditIssue]:
    issues: List[DocAuditIssue] = []
    html = doc.body_html or ""
    for m in re.finditer(r"<img\b([^>]*)>", html, re.I):
        attrs = m.group(1)
        if not re.search(r'\balt\s*=\s*"[^"]+"', attrs, re.I):
            issues.append(DocAuditIssue("warning", "Accessibility", "Embedded image is missing descriptive Alt Text attribute."))
    if "<table" in html.lower() and "<th" not in html.lower():
        first_tr = re.search(r"<tr\b([^>]*)>(.*?)</tr>", html, re.I | re.S)
        has_styled_hdr = bool(
            first_tr and (
                re.search(r"background(?:-color)?\s*:", first_tr.group(1), re.I)
                or re.search(r"(<b\b|font-weight\s*:\s*(bold|[6-9]00))", first_tr.group(2), re.I)
            )
        )
        if not has_styled_hdr:
            issues.append(DocAuditIssue("warning", "Accessibility", "Table lacks <th> or styled header row cells for screen readers."))
    if not doc.extract_headings():
        issues.append(DocAuditIssue("info", "Accessibility", "Add Heading 1 / Heading 2 structure for assistive keyboard navigation."))
    return issues
