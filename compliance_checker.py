from __future__ import annotations

# compliance_checker.py

import os, re, json, csv, sys, subprocess, datetime, shutil, difflib
from pathlib import Path
from dataclasses import dataclass
from typing import List, Dict, Tuple, Optional
from zipfile import ZipFile, is_zipfile, BadZipFile

# ---- load .env (no shell export needed) ----
try:
    from dotenv import load_dotenv
    load_dotenv()
except Exception:
    pass  # ok if python-dotenv not installed yet

# ---- OpenAI client ----
import openai
openai.api_key = os.getenv("OPEN_AI_API") or os.getenv("OPENAI_API_KEY")
LLM_MODEL = os.getenv("LLM_MODEL", "gpt-4o")

# ---- deps for parsing ----
import fitz  # PyMuPDF
from rapidfuzz import fuzz
from docx import Document

# -----------------------
# Tunables / guardrails
# -----------------------
MIN_FUZZ = int(os.getenv("MIN_FUZZ", "40"))              # below this, treat as missing and skip LLM
MIN_CLAUSE_LEN = int(os.getenv("MIN_CLAUSE_LEN", "40"))  # skip micro-snippets after merging

CERT_HINTS = [
    "GROUP ACCIDENT CERTIFICATE OF INSURANCE",
    "SECTION 5 – EXCLUSIONS", "SECTION 5 - EXCLUSIONS",
    "SECTION 7 – CLAIMS", "SECTION 7 - CLAIMS",
    "GENERAL PROVISIONS", "DEFINITIONS", "OUTLINE OF COVERAGE",
]
CRITERIA_HINTS = [
    "this will print", "available options for", "revision history",
    "the plan includes", "if this benefit is part of the plan",
    "this section is not variable", "forms available", "variability",
]

BENEFIT_KEYS = [
    "Accidental Death","Common Carrier","Double Dismemberment","Single Dismemberment","Finger","Toe",
    "Coma","Paralysis","Hospital Admission","Hospital Confinement","ICU Admission","ICU Confinement",
    "Inpatient Rehabilitation","Dislocation","Fracture","Severe Burns","Skin Graft","Laceration",
    "Inpatient Surgery","Outpatient Surgery","Exploratory Surgery","Ambulance","Emergency Room",
    "Urgent Care","Physician","Emergency Dental","Physical Therapy","Appliance","Prosthesis",
    "Non-Local Transportation","Blood","X-Ray","Major Diagnostic","Brain Injury","Epidural","Extended Treatment","Accident Screening"
]

HOUSEKEEPING_PAT = re.compile(
    r'^(Deleted:|Inserted:|Comment(ed|:)|Track\s*Changes\b|Table of Contents$)',
    re.I
)
CRITERIA_LINE_PAT = re.compile(
    r'(If this benefit is part of the plan|Available options for|This section is not variable)',
    re.I
)

AUX_WORDS = set("""
a an the was were is are be been being to of and or for in on at by from that which who whom whose into upon with as
""".split())

# ------ Generic boilerplate stripper to de-bias fuzz matching ------
GENERIC_SNIPPETS = [
    "we will pay",
    "benefit amount shown in the schedule of benefits",
    "as shown in the schedule of benefits",
    "this benefit is payable",
    "covered accident", "covered person",
    "benefit percentage",
    "plan year",
    "once per covered accident",
    "for each covered person",
]
def _strip_generic(text: str) -> str:
    t = text.lower()
    for g in GENERIC_SNIPPETS:
        t = t.replace(g, "")
    t = re.sub(r'\s{2,}', ' ', t).strip()
    return t

# ------ Anchor words to ensure semantic overlap ------
ANCHORS = [
    "ambulance","fracture","chip fracture","dislocation","x-ray","anesthesia","general anesthesia",
    "prosthetic","observation unit","emergency room","deductible","icu","hospital confinement",
    "physical therapy","dental","vision","hospice","glasgow coma scale","common carrier",
    "adopted child","newborn","accidental death","death","loss of life","dismemberment","treatment","hospital","confinement","surgery"
]
def _anchors(text: str) -> set:
    t = text.lower()
    return {a for a in ANCHORS if a in t}

# ----- Numeric parsing helpers (range-aware) -----
RANGE_UNIT_RE = re.compile(
    r'\[(\d{1,6})\s*[-–]\s*(\d{1,6})\]\s*(day|days|hour|hours|round trip|round trips|month|months|mile|miles|year|years)?',
    re.I
)
NUM_WITH_UNIT_RE = re.compile(
    r'(\d{1,3}(?:,\d{3})*|\d+)(?:\s*(day|days|hour|hours|round trip|round trips|month|months|mile|miles|year|years))?',
    re.I
)

def _ranges_from_placeholders(placeholders: List[str]):
    out = []
    for ph in placeholders or []:
        for m in RANGE_UNIT_RE.finditer(ph):
            lo, hi = int(m.group(1)), int(m.group(2))
            unit = (m.group(3) or '').lower()
            if lo <= hi:
                out.append((lo, hi, unit))
    return out

def _numbers_with_units(text: str):
    vals = []
    for m in NUM_WITH_UNIT_RE.finditer(text or ""):
        n = int(m.group(1).replace(",", ""))
        unit = (m.group(2) or '').lower()
        vals.append((n, unit))
    return vals

def _strip_placeholder_content(text: str, placeholders: List[str]) -> str:
    out = text
    for ph in placeholders or []:
        out = out.replace(ph, "〈PH〉")
    return out

def _cert_nums_inside_any_rl_range(cert_nums, rl_ranges) -> bool:
    if not rl_ranges or not cert_nums:
        return False
    for n, u in cert_nums:
        for lo, hi, unit in rl_ranges:
            if (not unit) or (u == unit):
                if lo <= n <= hi:
                    return True
    return False

# ---- Timeframe sentence extraction (anchored) ----
SENT_SPLIT_RE = re.compile(r'(?<=[.!?])\s+')
# generic detector for "within N days"
CERT_TIME_RE = re.compile(r'\b(within|no later than|not later than)\b[^.]{0,150}?\b(\d{1,4})\s+days\b', re.I)

# extra anchors to require event relevance (prevents grabbing unrelated admin “within N days”)
EVENT_WORDS = [
    "accident","covered accident","death","loss of life","dismemberment","fracture","dislocation",
    "treatment","hospital","confinement","surgery","common carrier","benefit"
]

def _find_cert_timeframe_sentence_anchored(text: str, rl_text: str) -> Tuple[Optional[str], Optional[int]]:
    if not text:
        return None, None
    rl_anch = _anchors(rl_text)
    must_have = set(a.lower() for a in (rl_anch or set())) | set(EVENT_WORDS)
    # scan sentences in order, prefer ones containing any RL anchor or generic event term
    for s in SENT_SPLIT_RE.split(text):
        if not CERT_TIME_RE.search(s):
            continue
        s_low = s.lower()
        if any(w in s_low for w in must_have):
            m = CERT_TIME_RE.search(s)
            n = int(m.group(2)) if m else None
            return s.strip(), n
    return None, None

# -----------------------
# Utility / normalization
# -----------------------
def _drop_noise_lines(lines: List[str]) -> List[str]:
    out = []
    for ln in lines:
        s = ln.strip()
        if not s:
            out.append(ln); continue
        if HOUSEKEEPING_PAT.search(s):
            continue
        if CRITERIA_LINE_PAT.search(s):
            continue
        # RL page/form markers like "GAO21APLCUT [3]" or "GAO21APLSBUT [2]"
        if re.search(r'\bGAO21APL(?:CUT|SBUT)\s*\[\d+\]\b', s):
            continue
        # "Commented [CC...]" lines
        if re.match(r'^Commented\s*\[[^\]]+\]\s*:?', s, re.I):
            continue
        out.append(ln)
    return out

def norm(s: str) -> str:
    s = s.replace('\xa0', ' ').replace('–', '-').replace('—', '-')
    s = re.sub(r'[ \t]+', ' ', s)
    s = re.sub(r'\s+\n', '\n', s)
    s = re.sub(r'\bGAO21APL(?:CUT|SBUT)\s*\[\d+\]\b', '', s)  # strip form/page markers
    return s.strip()

# Accept SECTION [10] – DEFINITIONS and common heads
HEADING_RE = re.compile(
    r'^(?:SECTION\s+\[?\d+\]?\s*-\s*.+|TABLE OF CONTENTS|OUTLINE OF COVERAGE|DEFINITIONS|GENERAL PROVISIONS|CLAIMS|EXCLUSIONS|TERMINATION|CERTIFICATE SCHEDULE)$',
    re.I
)

def looks_like_heading(line: str) -> bool:
    line = norm(line).upper()
    return bool(HEADING_RE.match(line)) or (line.isupper() and len(line) <= 70)

def _is_meaningful_short(c: str) -> bool:
    return bool(re.match(r'^(coverage\b|coverage for\b|we may\b|we will\b|you must\b|benefit\b)', c.strip(), re.I))

# -------- OPEN TAIL & bridging tweaks --------
OPEN_TAIL_RE = re.compile(
    r'(?:[,:;]|'
    r'\b(?:and|or|if|unless|except|provided|including|such as|as|for|to|of|within|under|over|after|before)\b'
    r'(?:\s+(?:a|an|the|any))?'
    r')$',
    re.I
)

# -----------------------
# Clause splitter
# -----------------------
def split_into_clauses(text: str) -> List[str]:
    parts = [p for p in re.split(r'\n{2,}', text) if p.strip()]
    prelim: List[str] = []
    for p in parts:
        plines = _drop_noise_lines(p.splitlines())
        p = "\n".join(plines)
        chunks = re.split(r'(?m)^(?:\d+\.\s+|[a-zA-Z]\)\s+|•\s+|-\s+)', p)
        for ch in chunks:
            ch = norm(ch)
            if ch:
                prelim.append(ch)

    clauses = [c.strip() for c in prelim if c.strip()]
    if not clauses:
        return []

    WEAK_START = re.compile(r'^(and|or|unless|except|provided|are|is|be|if|when|whereas|such|that)\b', re.I)
    DEPENDENT_START = re.compile(r'^(coverage\b|coverage for\b|coverage shall\b)', re.I)

    merged: List[str] = []
    skip_next = set()
    for idx, c in enumerate(clauses):
        if idx in skip_next:
            continue

        if len(c) < MIN_CLAUSE_LEN and not _is_meaningful_short(c):
            if idx + 1 < len(clauses):
                nxt = clauses[idx + 1].lstrip()
                if nxt and (nxt[0].islower() or WEAK_START.match(nxt) or DEPENDENT_START.match(nxt) or nxt.lower().startswith(("covered ", "common carrier", "the ", "a ", "an ", "we ", "you "))):
                    glued = (c.rstrip(', ') + ' ' + nxt).strip()
                    merged.append(glued)
                    skip_next.add(idx + 1)
                    continue

        if merged:
            prev = merged[-1].rstrip()
            prev_ends_open = bool(OPEN_TAIL_RE.search(prev))
            starts_weak = bool(WEAK_START.match(c.strip()))
            starts_cont = c and (c[0].islower() or c.lower().startswith(("covered ", "common carrier", "the ", "a ", "an ", "we ", "you ")))
            if prev_ends_open or starts_weak or starts_cont:
                merged[-1] = (prev.rstrip(', ') + ' ' + c.lstrip()).strip()
                continue

        if (len(c) < 120) and (idx + 1 < len(clauses)) and DEPENDENT_START.match(clauses[idx + 1].strip()):
            glued = (c.rstrip(', ') + ' ' + clauses[idx + 1].lstrip()).strip()
            merged.append(glued)
            skip_next.add(idx + 1)
            continue

        if len(c) < MIN_CLAUSE_LEN and not _is_meaningful_short(c):
            if idx + 1 < len(clauses):
                nxt = clauses[idx + 1].lstrip()
                if nxt and (nxt[0].islower() or WEAK_START.match(nxt)):
                    glued = (c.rstrip(', ') + ' ' + nxt).strip()
                    merged.append(glued)
                    skip_next.add(idx + 1)
                else:
                    continue
            else:
                continue
        else:
            merged.append(c)

    return merged

# -----------------------
# File-type sniffers / converters
# -----------------------
def is_valid_docx(p: Path) -> bool:
    if p.suffix.lower() != ".docx" or not is_zipfile(p):
        return False
    try:
        with ZipFile(p) as z:
            return "word/document.xml" in z.namelist()
    except BadZipFile:
        return False

def convert_to_docx(src: Path) -> Optional[Path]:
    safe_dir = src.parent / "_converted"
    safe_dir.mkdir(exist_ok=True)
    out = safe_dir / f"{src.stem}.converted.docx"

    if src.suffix.lower() == ".docx" and is_valid_docx(src):
        return src

    if shutil.which("textutil"):
        try:
            subprocess.run(["textutil", "-convert", "docx", str(src), "-output", str(out)], check=True)
            if is_valid_docx(out):
                return out
        except Exception:
            pass

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        try:
            subprocess.run([soffice, "--headless", "--convert-to", "docx", str(src), "--outdir", str(safe_dir)], check=True)
            if is_valid_docx(out):
                return out
        except Exception:
            pass

    return None

def sniff_pdf_kind(pdf_path: Path) -> str:
    try:
        doc = fitz.open(pdf_path)
        sample_lines = []
        for p in range(min(len(doc), 5)):
            lines = norm(doc[p].get_text("text")).splitlines()
            lines = _drop_noise_lines(lines)
            sample_lines.extend(lines)
        sample = " ".join(sample_lines).upper()
    finally:
        try:
            doc.close()
        except Exception:
            pass
    if any(h in sample for h in CERT_HINTS):
        return "certificate"
    if any(h in sample for h in CRITERIA_HINTS):
        return "criteria"
    return "unknown"

# -----------------------
# Data models
# -----------------------
@dataclass
class CertClause:
    section: str
    clause_text: str
    page: int  # CERT PDF 1-based page
    para_text: str  # paragraph context

@dataclass
class RLClause:
    section: str
    clause_text: str
    is_state_block: bool
    bracket_placeholders: List[str]
    rl_page: Optional[int] = None  # RL page if RL is PDF
    para_text: str = ""  # paragraph context

@dataclass
class Pair:
    rl: RLClause
    cert: Optional[CertClause]
    similarity: int
    rl_index: int
    cert_index: int
    pool_tag: str                 # 'section' or 'global'
    cert_section_name: Optional[str]

# -----------------------
# DOCX helpers
# -----------------------
def _runs_text_with_color(paragraph) -> List[Tuple[str, Optional[str]]]:
    out = []
    for run in paragraph.runs:
        color = None
        if run.font.color and run.font.color.rgb:
            color = str(run.font.color.rgb).lower()
        out.append((run.text, color))
    return out

# -----------------------
# Cross-paragraph bridging (generic)
# -----------------------
SENTENCE_END_RE = re.compile(r'[.!?]$')
LOWER_START_RE = re.compile(r'^[a-z]')
NEXT_CONT_STARTS = (
    "coverage ", "coverage for ", "and ", "or ", "covered ", "common carrier",
    "the ", "a ", "an ", "we ", "you "
)

def _should_bridge(prev_para: str, next_para: str) -> bool:
    prev = prev_para.strip()
    nexts = next_para.strip()
    if not prev or not nexts:
        return False
    prev_open = bool(OPEN_TAIL_RE.search(prev)) or (not SENTENCE_END_RE.search(prev))
    next_l = nexts.lower()
    next_cont = bool(LOWER_START_RE.match(nexts)) or any(next_l.startswith(s) for s in NEXT_CONT_STARTS)
    return prev_open and next_cont

# -----------------------
# Extractors (DOCX RL)
# -----------------------
def extract_docx_sections(docx_path: Path) -> Dict[str, List[RLClause]]:
    doc = Document(docx_path)
    sections: Dict[str, List[RLClause]] = {}
    current_section = "UNLABELED"
    buf: List[Tuple[str, Optional[str]]] = []

    def flush_buf():
        nonlocal buf, current_section
        if not buf:
            return
        para_text = norm("".join([t for t, _ in buf]))
        if not para_text:
            buf = []
            return
        bracket_vars = re.findall(r'(\[[^\]]+\]|\{\{[^}]+\}\})', para_text)
        is_state = bool(bracket_vars) or any(('[' in t or ']' in t or '{' in t or '}' in t) and (c in ('ff0000', 'ff0000ff')) for t, c in buf)
        for cl in split_into_clauses(para_text):
            if HOUSEKEEPING_PAT.search(cl) or CRITERIA_LINE_PAT.search(cl):
                continue
            if len(cl) < MIN_CLAUSE_LEN and not _is_meaningful_short(cl):
                continue
            sections.setdefault(current_section, []).append(
                RLClause(section=current_section, clause_text=cl, is_state_block=is_state,
                         bracket_placeholders=bracket_vars, rl_page=None, para_text=para_text)
            )
        buf = []

    for p in doc.paragraphs:
        text = norm(p.text)
        if looks_like_heading(text):
            flush_buf()
            current_section = norm(text)
            sections.setdefault(current_section, [])
            continue
        if p.runs:
            buf.extend(_runs_text_with_color(p))
        else:
            if text:
                buf.append((text, None))
    flush_buf()
    return sections

# -----------------------
# Extractors (PDF CERT with bridging)
# -----------------------
def extract_pdf_sections(pdf_path: Path) -> Dict[str, List[CertClause]]:
    doc = fitz.open(pdf_path)
    page_paras: List[Tuple[str, int, str]] = []  # (paragraph_text, page_no, section_name)
    current_section = "UNLABELED"
    for pno in range(len(doc)):
        page = doc[pno]
        text_raw = page.get_text("text")
        lines = _drop_noise_lines(norm(text_raw).splitlines())  # keep blanks after dropping noise
        i = 0
        while i < len(lines):
            line = lines[i].strip()
            if looks_like_heading(line):
                current_section = norm(line)
                i += 1
                continue
            para = [line]
            i += 1
            while i < len(lines) and not looks_like_heading(lines[i]):
                para.append(lines[i]); i += 1
            paragraph = norm("\n".join(para))
            if paragraph:
                page_paras.append((paragraph, pno+1, current_section))
    doc.close()

    # bridge adjacent paras if prior ends open and next looks like continuation
    bridged: List[Tuple[str,int,str]] = []
    for idx, (para, pg, sec) in enumerate(page_paras):
        if bridged:
            prev_para, prev_pg, prev_sec = bridged[-1]
            if prev_sec == sec and _should_bridge(prev_para, para):
                bridged[-1] = (prev_para.rstrip() + " " + para.lstrip(), prev_pg, sec)
                continue
        bridged.append((para, pg, sec))

    # split into clauses
    sections: Dict[str, List[CertClause]] = {}
    for paragraph, page_no, sec in bridged:
        for clause in split_into_clauses(paragraph):
            if HOUSEKEEPING_PAT.search(clause) or CRITERIA_LINE_PAT.search(clause):
                continue
            if len(clause) < MIN_CLAUSE_LEN and not _is_meaningful_short(clause):
                continue
            sections.setdefault(sec, []).append(
                CertClause(section=sec, clause_text=clause, page=page_no, para_text=paragraph)
            )
    return sections

# -----------------------
# Extractors (PDF RL with bracket-aware merge + bridging)
# -----------------------
def extract_rl_sections(rl_path: Path) -> Dict[str, List[RLClause]]:
    if is_valid_docx(rl_path):
        return extract_docx_sections(rl_path)

    if rl_path.suffix.lower() in (".doc", ".rtf") or (rl_path.suffix.lower() == ".docx" and not is_valid_docx(rl_path)):
        print(f"NOTE: {rl_path.name} is not a valid .docx. Creating a non-destructive conversion copy…")
        converted = convert_to_docx(rl_path)
        if converted and is_valid_docx(converted):
            print(f"Converted to: {converted}")
            return extract_docx_sections(converted)
        raise RuntimeError("Could not convert RL to a valid .docx. Please open in Word and Save As .docx.")

    if rl_path.suffix.lower() == ".pdf":
        doc = fitz.open(rl_path)
        lines_all: List[Tuple[str,int]] = []  # (line_text, page_no)
        for pno in range(len(doc)):
            text_raw = doc[pno].get_text("text")
            lines = _drop_noise_lines(norm(text_raw).splitlines())
            for ln in lines:
                lines_all.append((ln, pno+1))
        doc.close()

        sections: Dict[str, List[RLClause]] = {}
        current_section = "UNLABELED"

        def add_paragraph(paragraph_text: str, first_page: int):
            if not paragraph_text.strip():
                return
            bracket_vars = re.findall(r'(\[[^\]]+\]|\{\{[^}]+\}\})', paragraph_text)
            is_state = paragraph_text.strip().startswith('[') or bool(bracket_vars)
            for clause in split_into_clauses(paragraph_text):
                if HOUSEKEEPING_PAT.search(clause) or CRITERIA_LINE_PAT.search(clause):
                    continue
                if len(clause) < MIN_CLAUSE_LEN and not _is_meaningful_short(clause):
                    continue
                sections.setdefault(current_section, []).append(
                    RLClause(section=current_section, clause_text=clause,
                             is_state_block=is_state, bracket_placeholders=bracket_vars,
                             rl_page=first_page, para_text=paragraph_text)
                )

        buf_lines: List[str] = []
        buf_first_page: Optional[int] = None
        bracket_depth = 0

        idx = 0
        while idx < len(lines_all):
            line, pg = lines_all[idx]
            line_stripped = line.strip()

            if bracket_depth == 0 and looks_like_heading(line_stripped):
                if buf_lines:
                    add_paragraph(norm("\n".join(buf_lines)), buf_first_page or pg)
                    buf_lines, buf_first_page = [], None
                current_section = norm(line_stripped)
                sections.setdefault(current_section, [])
                idx += 1
                continue

            if not buf_lines:
                buf_first_page = pg

            bracket_depth += line.count('[')
            bracket_depth -= line.count(']')

            buf_lines.append(line)
            idx += 1

            if bracket_depth == 0:
                if idx < len(lines_all):
                    next_line, _ = lines_all[idx]
                    if looks_like_heading(next_line.strip()):
                        add_paragraph(norm("\n".join(buf_lines)), buf_first_page or pg)
                        buf_lines, buf_first_page = [], None

        if buf_lines:
            add_paragraph(norm("\n".join(buf_lines)), buf_first_page or (lines_all[-1][1] if lines_all else 1))

        return sections

    raise RuntimeError(f"Unsupported RL file type: {rl_path.suffix}. Provide a real .docx or .pdf.")

# -----------------------
# Alignment (RL -> CERT)
# -----------------------
def best_match(rl_clause: RLClause, cert_pool: List[CertClause]) -> Tuple[Optional[CertClause], int, int]:
    best, best_score, best_idx = None, -1, -1
    rl_clean = _strip_generic(rl_clause.clause_text)
    for idx, cc in enumerate(cert_pool):
        cc_clean = _strip_generic(cc.clause_text)
        score = fuzz.token_set_ratio(rl_clean, cc_clean)
        if score > best_score:
            best, best_score, best_idx = cc, score, idx
    return best, best_score, best_idx

def _narrow_pool_by_benefit(rl_text: str, cert_pool: List[CertClause]) -> List[CertClause]:
    key = next((k for k in BENEFIT_KEYS if rl_text.lower().startswith(k.lower())), None)
    if key:
        narrowed = [c for c in cert_pool if key.lower() in c.clause_text.lower()]
        if narrowed:
            return narrowed
    return cert_pool

def _window_text(pool: List[CertClause], center_idx: int, radius: int = 2) -> str:
    if center_idx < 0 or not pool:
        return ""
    lo = max(0, center_idx - radius)
    hi = min(len(pool), center_idx + radius + 1)
    return " ".join([c.clause_text for c in pool[lo:hi]])

@dataclass
class Pair:
    rl: RLClause
    cert: Optional[CertClause]
    similarity: int
    rl_index: int
    cert_index: int
    pool_tag: str
    cert_section_name: Optional[str]

def align(rl_sections: Dict[str, List[RLClause]], cert_sections: Dict[str, List[CertClause]]) -> List[Pair]:
    global_cert_pool: List[CertClause] = [c for lst in cert_sections.values() for c in lst]
    pairs: List[Pair] = []
    for sec, rl_clauses in rl_sections.items():
        if cert_sections:
            cert_sec_name = max(cert_sections.keys(), key=lambda s: fuzz.token_set_ratio(sec, s))
            section_pool = cert_sections.get(cert_sec_name, [])
        else:
            cert_sec_name, section_pool = "", []
        for r_idx, rl_clause in enumerate(rl_clauses):
            cert_pool1 = _narrow_pool_by_benefit(rl_clause.clause_text, section_pool)
            cc, score, c_idx = best_match(rl_clause, cert_pool1)
            rl_anch = _anchors(rl_clause.clause_text)
            cert_anch = _anchors((cc.clause_text if cc else "") + " " + (cc.para_text if cc else ""))
            pool_tag = "section"
            cert_section_name = cert_sec_name

            if rl_anch and not (cert_anch & rl_anch):
                cc2, score2, c_idx2 = best_match(rl_clause, global_cert_pool)
                cert_anch2 = _anchors((cc2.clause_text if cc2 else "") + " " + (cc2.para_text if cc2 else ""))
                if cc2 and (cert_anch2 & rl_anch) and (score2 >= score):
                    cc, score, c_idx = cc2, score2, global_cert_pool.index(cc2)
                    pool_tag = "global"
                    cert_section_name = None

            pairs.append(Pair(
                rl=rl_clause, cert=cc, similarity=score,
                rl_index=r_idx, cert_index=c_idx,
                pool_tag=pool_tag, cert_section_name=cert_section_name
            ))
    return pairs

# -----------------------
# LLM evaluation (with paragraph + window context)
# -----------------------
def llm_compare(rl_text: str, cert_text: str, placeholders: List[str],
                rl_context: str = "", cert_context: str = "", rl_window: str = "", cert_window: str = "") -> Dict:
    prompt = f"""
You are an insurance compliance analyst. Compare the two texts of the SAME CLAUSE.
- RL = state-approved reference language (authoritative).
- CERT = as-issued certificate language to the customer.
Treat tokens that look like placeholders as flexible: {placeholders or []}.
Flag only MEANINGFUL deviations (rights/obligations, coverage scope, time frames, exclusions, who/what/when/amounts).
Ignore harmless editorial changes (articles, auxiliary verbs like "is/was", punctuation, minor reordering).

Return STRICT JSON only:
{{
 "compliant": true|false,
 "severity": "material"|"editorial"|null,
 "category": "omission"|"addition"|"altered_wording"|"wrong_numeric"|null,
 "why": "short reason",
 "should_say": "concise RL excerpt",
 "what_it_says": "concise CERT excerpt",
 "suggested_fix": "single-sentence fix"
}}

RL clause:
\"\"\"{rl_text}\"\"\"

CERT clause:
\"\"\"{cert_text}\"\"\"

Additional context (paragraph + neighboring sentences):
RL paragraph:
\"\"\"{rl_context}\"\"\"
RL window (±2 clauses):
\"\"\"{rl_window}\"\"\"

CERT paragraph:
\"\"\"{cert_context}\"\"\"
CERT window (±2 clauses):
\"\"\"{cert_window}\"\"\"
"""
    try:
        resp = openai.chat.completions.create(
            model=LLM_MODEL,
            messages=[
                {"role": "system", "content": "Be precise and focus on legal/compliance substance."},
                {"role": "user", "content": prompt}
            ],
            temperature=0
        )
        raw = resp.choices[0].message.content.strip()
        m = re.search(r'\{.*\}', raw, re.S)
        return json.loads(m.group(0)) if m else {"compliant": None, "error": raw}
    except Exception as e:
        return {"compliant": None, "error": str(e)}

def _aux_only_diff(rl_text: str, cert_text: str) -> bool:
    rl_tokens = [t.lower() for t in re.findall(r"[A-Za-z']+", rl_text)]
    ct_tokens = [t.lower() for t in re.findall(r"[A-Za-z']+", cert_text)]
    sm = difflib.SequenceMatcher(a=rl_tokens, b=ct_tokens)
    if sm.quick_ratio() < 0.96:
        return False
    rl_set, ct_set = set(rl_tokens), set(ct_tokens)
    missing = rl_set - ct_set
    added = ct_set - rl_set
    small_missing = all((w in AUX_WORDS or len(w) <= 3) for w in missing) if missing else True
    small_added = all((w in AUX_WORDS or len(w) <= 3) for w in added) if added else True
    return small_missing and small_added

# -----------------------
# Main check
# -----------------------
def run_check(rl_doc: Path, cert_pdf: Path, out_csv: Path) -> Path:
    print(f"• RL (preferred language): {rl_doc}")
    print(f"• CERT (as-issued):        {cert_pdf}")

    kind = sniff_pdf_kind(cert_pdf)
    print(f"• CERT sniff: {kind}")
    if kind == "criteria":
        raise RuntimeError(f"{cert_pdf.name} looks like a variability/criteria guide, not a customer-facing certificate.")

    rl_sections = extract_rl_sections(rl_doc)
    cert_sections = extract_pdf_sections(cert_pdf)

    # Cache full CERT text for whole-doc sanity check
    try:
        _doc = fitz.open(cert_pdf)
        cert_full_text = " ".join(norm(_doc[p].get_text("text")) for p in range(len(_doc)))
    finally:
        try: _doc.close()
        except Exception: pass

    pairs = align(rl_sections, cert_sections)

    cert_section_map = {sec: lst for sec, lst in cert_sections.items()}
    rl_section_map = {sec: lst for sec, lst in rl_sections.items()}
    global_cert_pool: List[CertClause] = [c for lst in cert_sections.values() for c in lst]

    rows = []
    for pr in pairs:
        rl = pr.rl
        cc = pr.cert

        if cc is None or pr.similarity < MIN_FUZZ:
            rows.append({
                "section": rl.section, "rl_page": rl.rl_page or "", "page": "", "similarity": pr.similarity,
                "status": "MISSING_IN_CERT",
                "category": "omission",
                "severity": "material" if rl.is_state_block else "editorial",
                "why": "RL clause not found or could not be reliably aligned (low similarity).",
                "what_it_says": "",
                "should_say": rl.clause_text,
                "suggested_fix": "Insert the RL clause verbatim (subject to placeholders).",
            })
            continue

        # ----- range-aware numeric comparison -----
        rl_text_no_ph = _strip_placeholder_content(rl.clause_text, rl.bracket_placeholders)
        num_rl_simple = re.findall(r'\$?\d[\d,]*(?:\.\d+)?', rl_text_no_ph)

        cert_nums = _numbers_with_units(cc.clause_text if cc else "")
        rl_ranges = _ranges_from_placeholders(rl.bracket_placeholders)

        if rl_ranges and cert_nums:
            numeric_issue = not _cert_nums_inside_any_rl_range(cert_nums, rl_ranges)
        else:
            num_cc_simple = re.findall(r'\$?\d[\d,]*(?:\.\d+)?', cc.clause_text if cc else "")
            numeric_issue = bool(num_rl_simple and num_cc_simple and set(num_rl_simple) != set(num_cc_simple))

        # Build ±2 clause windows for extra context
        if pr.pool_tag == "section" and pr.cert_section_name and pr.cert_section_name in cert_section_map:
            cert_pool_for_window = cert_section_map[pr.cert_section_name]
        else:
            cert_pool_for_window = global_cert_pool
        cert_window = _window_text(cert_pool_for_window, pr.cert_index, radius=2)

        rl_pool_for_window = rl_section_map.get(rl.section, [])
        rl_window = _window_text(rl_pool_for_window, pr.rl_index, radius=2)

        # ---- LLM verdict ----
        verdict = llm_compare(
            rl.clause_text, cc.clause_text, rl.bracket_placeholders,
            rl_context=rl.para_text, cert_context=cc.para_text,
            rl_window=rl_window, cert_window=cert_window
        )

        # ---- Anchored timeframe numeric override ----
        # Only consider timeframe sentences that reference the same event space as the RL (accident/death/etc.)
        has_rl_range = bool(_ranges_from_placeholders(rl.bracket_placeholders))
        if has_rl_range:
            # Prefer the matched paragraph; fallback to local window if not found
            cert_ctx_primary = cc.para_text or ""
            cert_time_sent, cert_days = _find_cert_timeframe_sentence_anchored(cert_ctx_primary, rl.clause_text)
            if cert_days is None:
                cert_ctx_fallback = " ".join(filter(None, [cert_window]))
                cert_time_sent, cert_days = _find_cert_timeframe_sentence_anchored(cert_ctx_fallback, rl.clause_text)

            if cert_days is not None:
                inside = _cert_nums_inside_any_rl_range([(cert_days, "days")], _ranges_from_placeholders(rl.bracket_placeholders))
                if not inside:
                    # Prefer a concise RL timeframe sentence for "should_say"
                    rl_time_sent = None
                    for s in SENT_SPLIT_RE.split(" ".join(filter(None, [rl.para_text, rl_window, rl.clause_text]))):
                        if re.search(r'\bwithin\b.*\[(\d{1,6})\s*[-–]\s*(\d{1,6})\]\s*days', s, re.I):
                            rl_time_sent = s.strip(); break
                    verdict["compliant"] = False
                    verdict["category"] = "wrong_numeric"
                    verdict["severity"] = "material"
                    verdict["why"] = f"CERT uses {cert_days} days; RL allows a range specified by the state."
                    verdict["what_it_says"] = cert_time_sent or cc.clause_text
                    verdict["should_say"] = rl_time_sent or rl.clause_text

        # Omission sanity check
        if verdict.get("category") == "omission":
            should = (verdict.get("should_say") or "").strip()
            cert_ctx = " ".join([cc.para_text or "", cert_window or ""])
            rl_ctx = " ".join([rl.para_text or "", rl_window or ""])
            exact_present = bool(should and should.lower() in cert_ctx.lower())
            fuzzy_present = bool(should and fuzz.partial_ratio(should, cert_ctx) >= 92)
            in_rl_ctx = bool(should and fuzz.partial_ratio(should, rl_ctx) >= 92)
            if (exact_present or fuzzy_present) and in_rl_ctx:
                verdict["compliant"] = True
                verdict["severity"] = "editorial"
                verdict["why"] = "Sentence appears in the CERT context; earlier split created a false omission."
                verdict["category"] = None

            # Whole-doc sanity (front-matter phrases elsewhere)
            if verdict.get("compliant") is not True and should:
                whole_exact = should.lower() in (cert_full_text.lower() if cert_full_text else "")
                whole_fuzzy = fuzz.partial_ratio(should, cert_full_text) >= 92 if cert_full_text else False
                if whole_exact or whole_fuzzy:
                    verdict["compliant"] = True
                    verdict["severity"] = "editorial"
                    verdict["why"] = "Phrase appears elsewhere in the certificate; positioning differs."
                    verdict["category"] = None

        # Aux-word downgrade
        if verdict.get("compliant") is False and _aux_only_diff(rl.clause_text, cc.clause_text):
            verdict["severity"] = "editorial"
            verdict["category"] = verdict.get("category") or "altered_wording"
            if not numeric_issue:
                verdict["compliant"] = True

        status = "COMPLIANT" if verdict.get("compliant") is True and not numeric_issue else "DEVIATION"
        if numeric_issue and verdict.get("compliant") is True:
            verdict["compliant"] = False
            verdict["severity"] = verdict.get("severity") or "material"
            verdict["category"] = verdict.get("category") or "wrong_numeric"
            verdict["why"] = (verdict.get("why") or "").strip() + " Numeric values differ."

        rows.append({
            "section": rl.section,
            "rl_page": rl.rl_page or "",
            "page": cc.page,
            "similarity": pr.similarity,
            "status": status,
            "category": verdict.get("category"),
            "severity": verdict.get("severity"),
            "why": verdict.get("why"),
            "what_it_says": verdict.get("what_it_says"),
            "should_say": verdict.get("should_say"),
            "suggested_fix": verdict.get("suggested_fix"),
        })

    out_csv.parent.mkdir(parents=True, exist_ok=True)
    headers = ["section","rl_page","page","similarity","status","category","severity","why","what_it_says","should_say","suggested_fix"]
    with out_csv.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=headers)
        writer.writeheader()
        for r in rows:
            writer.writerow({k: r.get(k, "") for k in headers})

    print(f"• Rows written: {len(rows)}")
    return out_csv

# -----------------------
# Helpers for auto one-click run
# -----------------------
def pick_files(base: Path):
    # RL: prefer RL/CUT-named PDF over DOCX/DOC/RTF
    rl = None
    for pat in ["*RL*.pdf", "*CUT*.pdf", "*RL*.docx", "*CUT*.docx", "*.docx", "*.doc", "*.rtf", "*.pdf"]:
        hits = list(base.glob(pat))
        if hits:
            rl = hits[0]
            break

    # CERT: any PDF that looks like a certificate/certificate schedule
    cert = None
    for pat in ["*CERT*.pdf", "*CERTIFICATE*.pdf", "*.pdf"]:
        hits = list(base.glob(pat))
        if hits:
            cert = hits[0]
            break
    return rl, cert

def open_file(path: Path):
    try:
        if sys.platform.startswith("darwin"):
            subprocess.run(["open", str(path)], check=False)
        elif os.name == "nt":
            os.startfile(str(path))  # type: ignore[attr-defined]
        else:
            subprocess.run(["xdg-open", str(path)], check=False)
    except Exception as e:
        print(f"(Could not auto-open file) {e}")

def press_any_key_to_exit():
    try:
        input("\nDone. Press Enter to close...")
    except Exception:
        pass

# -----------------------
# Entry point
# -----------------------
if __name__ == "__main__":
    print("=== APL Certificate Language Compliance Checker ===")
    if not openai.api_key:
        print("ERROR: Missing API key. Put OPEN_AI_API=... (or OPENAI_API_KEY=...) in a .env file next to this script.")
        press_any_key_to_exit()
        sys.exit(1)

    base = Path(__file__).parent
    rl_file, cert_file = pick_files(base)
    if not rl_file or not cert_file:
        print("ERROR: Could not find both files in this folder.")
        print("Expecting a DOCX/PDF RL (preferred language) and a PDF (certificate).")
        press_any_key_to_exit()
        sys.exit(1)

    kind_preview = sniff_pdf_kind(cert_file)
    if kind_preview == "criteria":
        print(f"ERROR: {cert_file.name} appears to be a variability/criteria guide, not a customer-facing certificate.")
        press_any_key_to_exit()
        sys.exit(1)

    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = base / "out" / f"violations_{timestamp}.csv"
    try:
        final_path = run_check(rl_file, cert_file, out_path)
        print(f"\nWrote: {final_path}")
        open_file(final_path)
    except Exception as e:
        print(f"\nFAILED: {e}")
    press_any_key_to_exit()
