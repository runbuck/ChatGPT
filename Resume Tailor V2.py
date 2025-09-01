#!/usr/bin/env python3
# Resume Tailor V5.2 – Regex scan from piped JD rows + Single AI summary + JobLock editor w/ ad-hoc refinement (Console-safe)
"""
JD FILE FORMAT (one skill per line):
    <alias1, alias2, alias3> | <R|N> | <weight optional but used by JobLock>

Examples:
    C#, C sharp | R | 5
    .NET Core 8, .NET 8, dotnet 8 | R | 3
    Kubernetes, K8s | N | 2

Flow:
  1) Choose folder with *__JD.* and *__CV.* files.
  2) Pick a JD and one or more CVs.

JDO:
  3) 'jdo' runs:
       a) Parse the JD piped rows → [(canonical, variants[], category R/N)].
       b) Regex-scan CV text for each variant; a skill is present if any variant matches.
       c) Build CSVs: required_skills_present, nice_to_have_skills_present, missing_skills
       d) Call AI ONCE to write the 4–6 sentence summary (lists are locked).
  4) Any non-command input (after a JDO run) acts as ad-hoc refinement for JDO.

JobLock:
  5) 'jb' / 'joblock' runs JobLock editor:
       a) Uses current JD weights.
       b) Prompts you to paste ONE JobLock block (Header, Description, Bullets, Skills CSV) in any format.
       c) AI parses into 4 chunks; if a chunk is missing it is generated and unknowns are marked << TBD >>.
       d) AI restructures:
            - Header lines: Role (top), Company | Location (middle), Dates (bottom)
            - Description: 2–4 sentences emphasizing highest-weight JD skills actually evidenced
            - Bullets: keep ~6–9, remove unrelated, reorder by JD weights, strengthen (no invention)
            - Skills CSV: concise list evidenced in THIS JobLock
         Also outputs a change log for bullets (removed, rewritten).
       e) Writes MD + JSON to outputs/.
  6) Any non-command input (after a JB run) acts as ad-hoc refinement for the **last JobLock** result.
     Or run 'jbr' to refine JobLock explicitly.

Dependencies:
  - openai>=1.0.0  (pip install openai)
  - python-docx (optional, for .docx)
  - pdfminer.six (optional, for .pdf)
  - rich (optional, for nicer panels/tables)

Environment:
  - OPENAI_API_KEY  (required)
  - MODEL_NAME      (default: gpt-4o-mini)
  - RT_FORCE_PLAIN=1 (optional; forces plain prints if Rich/IDLE is weird)
"""

import os
import re
import glob
import json
import time
import sys
from datetime import datetime
from typing import List, Tuple, Optional, Dict

# ---------- Force plain output toggle ----------
FORCE_PLAIN = os.getenv("RT_FORCE_PLAIN", "0") == "1"

# ---------- Optional rich pretty printing ----------
try:
    if FORCE_PLAIN:
        raise RuntimeError("Forcing plain mode")
    from rich.console import Console
    from rich.panel import Panel
    from rich.table import Table
    from rich import box
    RICH = True
    console = Console()
except Exception:
    RICH = False
    console = None

def rpanel(text, title=None):
    if RICH:
        console.print(Panel(text, title=title, box=box.ROUNDED))
    else:
        if title:
            print(f"\n=== {title} ===")
        print(text)

def rbanner(title: str):
    if RICH:
        console.print(Panel(title, style="bold", box=box.ROUNDED))
    else:
        print(f"\n=== {title} ===")

# ---------- Optional loaders for docx/pdf ----------
try:
    import docx  # python-docx
except Exception:
    docx = None

try:
    from pdfminer.high_level import extract_text as pdf_extract_text
except Exception:
    pdf_extract_text = None

# ---------- OpenAI client (adjust model as needed) ----------
from openai import OpenAI
MODEL_NAME = os.getenv("MODEL_NAME", "gpt-4o-mini")  # your deployed model

OUTPUT_DIR = "outputs"
os.makedirs(OUTPUT_DIR, exist_ok=True)

STATE = {
    "folder": None,
    "jd_path": None,
    "cv_paths": [],
    "jd_text": "",       # raw contents (piped rows)
    "cv_blocks": "",     # for model
    "cv_plain": "",      # for regex scan
    "last_payload": None,         # for JDO
    "last_joblock_payload": None, # for JB
    "last_mode": None             # 'jdo' or 'jb'
}

FILE_SUFFIX_JD = "__JD"
FILE_SUFFIX_CV = "__CV"

# ---------- Console-safe input helpers ----------
def safe_input(msg: str) -> str:
    try:
        return input(msg).strip().strip('"').strip("'")
    except EOFError:
        return ""

def normalize_folder(p: str) -> str:
    p = os.path.expanduser(p)
    return os.path.abspath(p)

def ts_name(prefix: str, ext: str) -> str:
    return os.path.join(OUTPUT_DIR, f"{prefix}_{datetime.now().strftime('%Y%m%d-%H%M%S')}.{ext}")

# ---------- File discovery & reading ----------
def find_files_with_suffix(folder: str, suffix_upper: str) -> List[str]:
    patterns = ["*.txt", "*.md", "*.docx", "*.pdf"]
    matches = []
    for p in patterns:
        for path in glob.glob(os.path.join(folder, p)):
            base = os.path.basename(path)
            name, _ = os.path.splitext(base)
            if name.endswith(suffix_upper):
                matches.append(os.path.abspath(path))
    return sorted(matches)

def read_text_any(path: str) -> str:
    ext = os.path.splitext(path)[1].lower()
    if ext in (".txt", ".md"):
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            return f.read()
    if ext == ".docx":
        if not docx:
            raise RuntimeError("python-docx not installed. Run: pip install python-docx")
        d = docx.Document(path)
        return "\n".join(p.text for p in d.paragraphs)
    if ext == ".pdf":
        if not pdf_extract_text:
            raise RuntimeError("pdfminer.six not installed. Run: pip install pdfminer.six")
        return pdf_extract_text(path)
    with open(path, "r", encoding="utf-8", errors="ignore") as f:
        return f.read()

def build_resumes_block(resume_paths: List[str]) -> Tuple[str, str]:
    """
    Returns (cv_blocks_for_model, cv_plain_for_scanning).
    """
    blocks, plains = [], []
    for path in resume_paths:
        base = os.path.basename(path)
        name, _ = os.path.splitext(base)
        text = read_text_any(path)
        blocks.append(f"<<<BEGIN_{name}\n{text}\nEND_{name}>>>")
        plains.append(text)
    return "\n\n".join(blocks), "\n\n".join(plains)

# ---------- JD piped parser (no weight, used by JDO scan) ----------
class JDEntry(Tuple[str, List[str], str]):
    canonical: str
    variants: List[str]
    category: str  # 'R' or 'N'

def parse_jd_piped_rows(jd_raw: str) -> List[Tuple[str, List[str], str]]:
    rows = []
    for ln in jd_raw.splitlines():
        if not ln.strip() or ln.strip().startswith("#"):
            continue
        parts = [p.strip().strip('"').strip("'") for p in ln.split("|")]
        if len(parts) < 2:
            continue
        aliases_str, cat = parts[0], parts[1]
        cat = (cat or "").strip().upper()
        if cat not in ("R", "N"):
            continue
        aliases = [a.strip() for a in aliases_str.split(",") if a.strip()]
        if not aliases:
            continue
        canonical = aliases[0]
        aliases = expand_auto_variants(aliases)
        rows.append((canonical, aliases, cat))
    return rows

# ---------- JD parser WITH weight (used by JobLock) ----------
def parse_jd_piped_rows_with_weight(jd_raw: str) -> List[Tuple[str, List[str], str, int]]:
    rows = []
    for ln in jd_raw.splitlines():
        if not ln.strip() or ln.strip().startswith("#"):
            continue
        parts = [p.strip().strip('"').strip("'") for p in ln.split("|")]
        if len(parts) < 2:
            continue
        aliases_str, cat = parts[0], (parts[1] or "").upper()
        if cat not in ("R", "N"):
            continue
        weight = 1
        if len(parts) >= 3:
            try:
                weight = int(parts[2]) if parts[2] else 1
            except ValueError:
                weight = 1
        aliases = [a.strip() for a in aliases_str.split(",") if a.strip()]
        if not aliases:
            continue
        canonical = aliases[0]
        aliases = expand_auto_variants(aliases)
        rows.append((canonical, aliases, cat, weight))
    return rows

def jd_weight_map(jd_raw: str) -> Dict[str, int]:
    w = {}
    for canonical, variants, cat, weight in parse_jd_piped_rows_with_weight(jd_raw):
        w[canonical.lower()] = int(weight) if isinstance(weight, int) else 1
    return w

# ---------- Variant expansion & regex ----------
def expand_auto_variants(aliases: List[str]) -> List[str]:
    out = []
    seen = set()
    def add(x):
        k = x.lower().strip()
        if k not in seen:
            seen.add(k); out.append(x)

    for a in aliases:
        add(a)
        low = a.lower().strip()

        m_sharp = re.match(r"^([cf])\s*#\s*$", low)
        if m_sharp:
            base = m_sharp.group(1).upper()
            add(f"{base}#"); add(f"{base} sharp"); add(f"{base}sharp"); add(f"{base}-sharp")

        if re.match(r"^([cf])\s*sharp\s*$", low):
            base = low[0].upper()
            add(f"{base}#"); add(f"{base} sharp"); add(f"{base}sharp"); add(f"{base}-sharp")

        if low == "c++" or re.match(r"^c\s*\+\+\s*$", low):
            add("C++"); add("C plus plus"); add("C-plus-plus"); add("C plus-plus")
        if low in ("c plus plus", "c-plus-plus", "c plus-plus"):
            add("C++")

        if ".net" in low or low == "net":
            add(".NET"); add(".Net"); add("dotnet"); add("dot net")

        if "node.js" in low or "nodejs" in low or re.match(r"^node\s+js$", low):
            add("Node.js"); add("Node js"); add("Nodejs")

    return out

def build_variant_patterns(variant: str) -> list[re.Pattern]:
    v = (variant or "").strip()
    if not v:
        return []
    patterns: list[re.Pattern] = []
    def sharpify(s: str) -> str: return s.replace("#", r"(?:#|sharp)")
    def plusify(s: str) -> str:  return s.replace("++", r"(?:\+\+|plus[\s\-]?plus)")
    def dotnetify(s: str) -> str: return re.sub(r"(?i)\.?net", lambda m: r"(?:\.?NET|dot[\s\-]?net)", s)
    pieces = re.findall(r"[A-Za-z0-9]+|[^A-Za-z0-9]", v)
    tokenized = []
    for p in pieces:
        if re.match(r"^[A-Za-z0-9]+$", p):
            tokenized.append(r"(?:%s)" % re.escape(p))
        else:
            tokenized.append(r"[\s\-_\/\.]*" if p in [" ", "-", "_", "/", "."] else re.escape(p))
    body = dotnetify(plusify(sharpify("".join(tokenized))))
    wrapped = rf"(?<!\w){body}(?!\w)"
    try:
        patterns.append(re.compile(wrapped, flags=re.IGNORECASE))
    except re.error:
        patterns.append(re.compile(rf"(?<!\w){re.escape(v)}(?!\w)", flags=re.IGNORECASE))
    tokens = v.split()
    if tokens:
        joiner = r"[\s\-_\/\.]*"
        simple = joiner.join(re.escape(t) for t in tokens)
        try:
            patterns.append(re.compile(rf"(?<!\w){simple}(?!\w)", flags=re.IGNORECASE))
        except re.error:
            pass
    return patterns

def any_variant_matches(variants: List[str], hay: str) -> bool:
    for var in variants:
        for rx in build_variant_patterns(var):
            if rx.search(hay):
                return True
    return False

# ---------- OpenAI wrapper (single summary/refine) ----------
def call_openai_json(system_prompt: str, user_prompt: str, temperature: float = 0.2) -> dict:
    client = OpenAI()
    resp = client.chat.completions.create(
        model=MODEL_NAME,
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        temperature=temperature,
    )
    raw = resp.choices[0].message.content if resp.choices else ""
    try:
        return json.loads(raw)
    except json.JSONDecodeError as e:
        bad = ts_name("model_output_invalid_json", "txt")
        with open(bad, "w", encoding="utf-8") as f:
            f.write(raw or "")
        rpanel(f"Model returned invalid JSON.\nSaved raw output to: {bad}\nError: {e}", title="Error")
        return {}

# ---------- Schema repair for JDO ----------
def _sanitize_payload(payload: dict) -> dict:
    original = payload or {}
    out = dict(original)
    out.setdefault("summary_top_of_resume", "")
    out.setdefault("skills_section", {})
    out.setdefault("missing_skills", "")
    ss = out["skills_section"] or {}
    for k in ("required_skills_present", "nice_to_have_skills_present", "adjacent_skills_present"):
        v = ss.get(k, "")
        if isinstance(v, list):
            v = ", ".join(map(str, v))
        ss[k] = (v or "")
    out["skills_section"] = ss
    if isinstance(out["missing_skills"], list):
        out["missing_skills"] = ", ".join(map(str, out["missing_skills"]))
    notes = out.get("notes")
    if not isinstance(notes, dict):
        notes = {}
    notes.setdefault("years_by_required_skill", {})
    notes.setdefault("notable_examples", {})
    out["notes"] = notes
    return out

# ---------- Summary prompts (lists are LOCKED) ----------
SYSTEM_PROMPT_JDO = """
You are a meticulous technical resume analyst and rewriter. Use only evidence present in the provided resume blocks (`__CV` files).
Do not invent employers, dates, titles, scopes, tools, or outcomes without resume evidence.

GOAL:
- Write a crisp, professional 4–6 sentence summary for the TOP of the candidate’s resume tailored to the JD.
- Emphasize REQUIRED skills that are actually present; briefly cite the best 2–3 with clear evidence (team/scale/tool/outcome) when available.
- Optionally mention NICE-TO-HAVE alignment if present.
- Avoid first-person. Prefer outcome/impact phrasing when evidence exists. No fluff.

STRICT LISTING RULES:
- The caller provides CSV lists for required_skills_present, nice_to_have_skills_present, and missing_skills (adjacent_skills_present may be empty).
  These already reflect all JD skills (including supplied variants).
- Mirror these lists EXACTLY in the JSON you return. Do not reclassify, add, or remove items.

HARD RULES:
- Evidence only; if years per skill cannot be confidently inferred, omit the years.
- Keep the main summary to 4–6 sentences.
""".strip()

USER_PROMPT_TEMPLATE_JDO = """
TASK: Create a JD-tailored summary using the inputs below. Use the provided CSV lists EXACTLY as given.

STRUCTURED_JD_SKILLS (from the JD file):
{jd_structured_block}

RESUMES_INPUT:
{resumes_block}

PRECOMPUTED_SKILL_LISTS (mirror exactly in output):
required_skills_present: {required_present_csv}
nice_to_have_skills_present: {nice_present_csv}
adjacent_skills_present: {adjacent_csv}
missing_skills: {missing_csv}

OUTPUT_JSON_SCHEMA (return exactly one JSON object):
{{
  "summary_top_of_resume": "string (4–6 sentences; emphasize REQUIRED skills present; cite best 2–3 evidence-backed examples)",
  "skills_section": {{
    "required_skills_present": "CSV (mirror exactly)",
    "nice_to_have_skills_present": "CSV (mirror exactly)",
    "adjacent_skills_present": "CSV (mirror exactly; may be empty)"
  }},
  "missing_skills": "CSV (mirror exactly)",
  "notes": {{
    "years_by_required_skill": {{"<skill>": "e.g., ~3 yrs or '' if unclear", "...": ""}},
    "notable_examples": {{"<skill>": "short evidence-based note for the 2–3 highlighted required skills", "...": ""}}
  }}
}}
Return ONLY the JSON (no backticks, no extra commentary).
""".strip()

SYSTEM_PROMPT_REFINE = """
You are revising a previously generated JD-tailored resume summary.

OBJECTIVE
- Keep the SAME JSON schema as before (including the lists).
- Apply the user's refinement instructions while staying strictly evidence-based from the provided resumes.
- Maintain 4–6 sentences in the summary.

STRICT LISTING RULES (REFINE)
- The caller provides CSV lists for required_skills_present, nice_to_have_skills_present, adjacent_skills_present, and missing_skills.
  Mirror them EXACTLY; do not reclassify.

OTHER REQUIREMENTS
- Evidence only (no invention).
- Omit years per skill when unclear.
- Keep tone crisp, professional; cite best 2–3 required skills with strongest evidence.
""".strip()

USER_PROMPT_TEMPLATE_REFINE = """
REFINE the previous result using the user's instructions. Keep the lists EXACT.

STRUCTURED_JD_SKILLS (from the JD file):
{jd_structured_block}

RESUMES_INPUT:
{resumes_block}

PRECOMPUTED_SKILL_LISTS (mirror exactly in output):
required_skills_present: {required_present_csv}
nice_to_have_skills_present: {nice_present_csv}
adjacent_skills_present: {adjacent_csv}
missing_skills: {missing_csv}

PREVIOUS_RESULT_JSON:
{previous_json}

USER_REFINEMENT_INSTRUCTIONS:
{instructions}

Return ONLY one JSON object in the same schema.
""".strip()

# ---------- JobLock prompts ----------
SYSTEM_PROMPT_JOBLOCK = """
You are a precise resume editor. You will parse and refine a SINGLE job block (“JobLock”)
using a raw pasted block plus a weighted JD skill list.

Parsing:
- Parse the raw block into 4 chunks if possible:
  HEADER, DESCRIPTION, BULLETS (one per item), SKILLS CSV.
- If a chunk is missing, generate it conservatively and mark unknowns with << TBD >>.
- Never invent employers, dates, titles, locations, tools, or metrics; if absent, use << TBD >>.

Goals:
1) HEADER (structure only):
   - First line: Role/Title only.
   - Middle line: Company | Location (use the pipe; if location unknown, omit it).
   - Last line: Start Date – End Date (verbatim if present; normalize spacing).
2) DESCRIPTION (2–4 sentences):
   - Emphasize the highest-weight JD skills (provided) actually evidenced in the JobLock.
   - Lead with those skills and notable, specific outcomes. Prefer impact/scale/metrics when present.
   - De-emphasize or omit content unrelated to the JD skills.
3) BULLETS (~6–9):
   - Remove bullets unrelated to the JD skills.
   - Reorder bullets by the JD skill weights they demonstrate (highest first).
   - Mix styles (action-result, brief STAR, metric-led). Keep active voice.
   - Strengthen weak bullets only with evidence from the raw block; otherwise keep general (no fabrication).
4) SKILLS CSV:
   - Concise, comma-separated list of skills evidenced in THIS JobLock.

Change Log:
- Track bullets removed and bullets rewritten (from→to). Header/description/skills do NOT need granular logs.

Hard Rules:
- Evidence-only editing; no invention. If uncertain: << TBD >>.
- Keep JSON schema exactly as specified.
""".strip()

USER_PROMPT_TEMPLATE_JOBLOCK = """
You will PARSE and TRANSFORM a single JobLock using the schema below.

JD_SKILLS_WITH_WEIGHTS (higher = more important):
{jd_weighted_block}

RAW_JOBLOCK_INPUT (as pasted by user; may contain header, description, bullets, skills in any order/format):
{jl_raw}

OUTPUT_JSON_SCHEMA:
{{
  "header": {{
    "first_line_role": "string",
    "middle_line_company_location": "string (Company | Location or just Company if no location)",
    "last_line_dates": "string (Start – End)"
  }},
  "description": "string (2–4 sentences)",
  "bullets": ["string", "..."],  // ~6–9 items, ordered by JD weights, active voice, varied style
  "skills_csv": "CSV of skills evidenced in this JobLock",
  "change_log": {{
    "removed_bullets": ["string", "..."],
    "rewritten_bullets": [{{"from": "string", "to": "string"}}, ...]
  }}
}}

Instructions:
- First, parse the raw text into the 4 chunks (fill missing with << TBD >> if unknown).
- Then, apply the transformation rules above using JD weights to prioritize.
- Return ONLY the JSON (no commentary, no backticks).
""".strip()

SYSTEM_PROMPT_JOBLOCK_REFINE = """
You are revising a previously generated JobLock JSON.

Objectives:
- Keep the SAME JSON schema (header/description/bullets/skills_csv/change_log).
- Apply the user's refinement instructions while adhering to the original RAW evidence limits:
  * Do not invent facts; if something is missing, use << TBD >>.
- Maintain 2–4 sentences for description, ~6–9 bullets ordered by JD weights.

Change Log:
- Update the change log for bullets (removed/rewritten) relative to the PREVIOUS version provided.
- Header/description/skills_csv do not need granular change logs.

Hard Rules:
- Evidence-only; no invention beyond << TBD >> placeholders when necessary.
- Preserve the structured header format.
""".strip()

USER_PROMPT_TEMPLATE_JOBLOCK_REFINE = """
REFINE the previous JobLock result according to the user's instructions.

JD_SKILLS_WITH_WEIGHTS:
{jd_weighted_block}

PREVIOUS_JOBLOCK_JSON:
{previous_json}

USER_REFINEMENT_INSTRUCTIONS:
{instructions}

Return ONLY one JSON object in the SAME schema.
""".strip()

# ---------- Outputs (JDO) ----------
def write_outputs(payload: dict, label_prefix: str, overrides: Dict[str, str]):
    payload.setdefault("skills_section", {})
    payload["skills_section"]["required_skills_present"] = overrides.get("required_present_csv", "")
    payload["skills_section"]["nice_to_have_skills_present"] = overrides.get("nice_present_csv", "")
    payload["skills_section"]["adjacent_skills_present"] = overrides.get("adjacent_csv", "")
    payload["missing_skills"] = overrides.get("missing_csv", payload.get("missing_skills", ""))

    summary_text = (payload.get("summary_top_of_resume") or "").strip()
    ss = payload.get("skills_section", {}) or {}
    req_csv = (ss.get("required_skills_present") or "").strip()
    nice_csv = (ss.get("nice_to_have_skills_present") or "").strip()
    adj_csv  = (ss.get("adjacent_skills_present") or "").strip()
    missing_csv = (payload.get("missing_skills") or "").strip()

    rpanel(summary_text if summary_text else "[empty]", title="Revised Job Description Overall")
    if any([req_csv, nice_csv, adj_csv]):
        skills_cli = (
            "required_skills_present:\n" + (req_csv or "[none]") + "\n\n" +
            "nice_to_have_skills_present:\n" + (nice_csv or "[none]") + "\n\n" +
            "adjacent_skills_present:\n" + (adj_csv or "[none]")
        )
        rpanel(skills_cli, title="Skills Section (CSV)")
    rpanel(missing_csv or "[none]", title="Missing Skills (from JD but not in CV)")

    sum_out = ts_name(f"{label_prefix}_edited_summary", "md")
    skills_out = ts_name(f"{label_prefix}_skills_section", "md")
    payload_out = ts_name(f"{label_prefix}_payload", "json")

    with open(sum_out, "w", encoding="utf-8") as f:
        f.write(summary_text + "\n")
    with open(skills_out, "w", encoding="utf-8") as f:
        f.write("# Skills Section (CSV)\n\n")
        f.write("**required_skills_present**\n\n")
        f.write(req_csv + "\n\n")
        f.write("**nice_to_have_skills_present**\n\n")
        f.write(nice_csv + "\n\n")
        f.write("**adjacent_skills_present**\n\n")
        f.write(adj_csv + "\n\n")
        f.write("**missing_skills**\n\n")
        f.write((missing_csv or "") + "\n")
    with open(payload_out, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2)

    rpanel(
        f"Outputs written:\n- {sum_out}\n- {skills_out}\n- {payload_out}",
        title="Files"
    )

# ---------- Outputs (JobLock) ----------
def write_joblock_outputs(payload: dict, label_prefix: str = "joblock"):
    payload = payload or {}

    hdr = payload.get("header", {}) or {}
    head_text = "\n".join(filter(None, [
        hdr.get("first_line_role", "").strip(),
        hdr.get("middle_line_company_location", "").strip(),
        hdr.get("last_line_dates", "").strip()
    ])).strip() or "[empty]"
    rpanel(head_text, title="Header (Revised)")
    rpanel(payload.get("description", "").strip() or "[empty]", title="Description (Revised)")

    bullets = payload.get("bullets", []) or []
    btxt = "\n".join(f"• {b}" for b in bullets) if bullets else "[none]"
    rpanel(btxt, title="Bullets (Revised)")
    rpanel(payload.get("skills_csv", "").strip() or "[empty]", title="Skills CSV (Revised)")

    cl = payload.get("change_log", {}) or {}
    removed = cl.get("removed_bullets", []) or []
    rewritten = cl.get("rewritten_bullets", []) or []
    log_txt = []
    if removed:
        log_txt.append("Removed bullets:\n" + "\n".join(f"- {x}" for x in removed))
    if rewritten:
        log_txt.append("Rewritten bullets:")
        for item in rewritten:
            old = (item.get("from") or "").strip()
            new = (item.get("to") or "").strip()
            log_txt.append(f"- FROM: {old}\n  TO:   {new}")
    rpanel("\n\n".join(log_txt) if log_txt else "[no changes recorded]", title="Change Log (Bullets)")

    jl_md = ts_name(f"{label_prefix}_revised_joblock", "md")
    jl_json = ts_name(f"{label_prefix}_payload", "json")
    with open(jl_md, "w", encoding="utf-8") as f:
        f.write("## Header\n\n")
        f.write(head_text + "\n\n")
        f.write("## Description\n\n")
        f.write((payload.get("description") or "").strip() + "\n\n")
        f.write("## Bullets\n\n")
        if bullets:
            for b in bullets:
                f.write(f"- {b}\n")
        else:
            f.write("[none]\n")
        f.write("\n## Skills\n\n")
        f.write((payload.get("skills_csv") or "").strip() + "\n\n")
        f.write("## Change Log (Bullets)\n\n")
        if removed:
            f.write("### Removed\n")
            for x in removed:
                f.write(f"- {x}\n")
            f.write("\n")
        if rewritten:
            f.write("### Rewritten\n")
            for item in rewritten:
                f.write(f"- FROM: {item.get('from','')}\n  TO:   {item.get('to','')}\n")
    with open(jl_json, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2)

    rpanel(f"Outputs written:\n- {jl_md}\n- {jl_json}", title="Files")

# ---------- Actions: JDO ----------
def compute_lists_from_regex(jd_rows: List[Tuple[str, List[str], str]], cv_plain: str):
    req_present, req_missing = [], []
    nice_present, nice_missing = [], []
    for canonical, variants, cat in jd_rows:
        present = any_variant_matches(variants, cv_plain)
        if cat == "R":
            (req_present if present else req_missing).append(canonical)
        else:
            (nice_present if present else nice_missing).append(canonical)
    scanned_count = len({c.lower() for c, _, _ in jd_rows})
    found_count = len({s.lower() for s in (req_present + nice_present)})
    rpanel(f"Scanned JD skills: {scanned_count}\nFound in CV: {found_count}", title="Skills Scan Summary")
    missing_all = req_missing + [s for s in nice_missing if s.lower() not in {m.lower() for m in req_missing}]
    return req_present, nice_present, missing_all

def jd_structured_block(jd_rows: List[Tuple[str, List[str], str]]) -> str:
    lines = []
    for canonical, variants, cat in jd_rows:
        lines.append(f"{canonical} | {cat} | variants: {', '.join(variants)}")
    return "\n".join(lines)

def run_jdo():
    STATE["last_mode"] = "jdo"
    rbanner("JDO – JD Regex Scan (from piped rows)")
    jd_text = STATE["jd_text"]
    resumes_block = STATE["cv_blocks"]
    cv_plain = STATE["cv_plain"]

    rows = parse_jd_piped_rows(jd_text)
    if not rows:
        rpanel("No parsable JD rows found. Ensure format: aliases | R|N | weight", title="Error")
        return

    req_present, nice_present, missing_all = compute_lists_from_regex(rows, cv_plain)

    required_present_csv = ", ".join(req_present)
    nice_present_csv = ", ".join(nice_present)
    adjacent_csv = ""  # not computed in regex mode
    missing_csv = ", ".join(missing_all)

    jd_block = jd_structured_block(rows)
    user_prompt = USER_PROMPT_TEMPLATE_JDO.format(
        jd_text="(derived from structured list)",
        jd_structured_block=jd_block,
        resumes_block=resumes_block,
        required_present_csv=required_present_csv or "(none)",
        nice_present_csv=nice_present_csv or "(none)",
        adjacent_csv=adjacent_csv or "(none)",
        missing_csv=missing_csv or "(none)"
    )

    prompt_path = ts_name("prompt_snapshot", "txt")
    with open(prompt_path, "w", encoding="utf-8") as f:
        f.write("----- SYSTEM PROMPT -----\n")
        f.write(SYSTEM_PROMPT_JDO)
        f.write("\n\n----- USER PROMPT -----\n")
        f.write(user_prompt)
    rpanel(f"Saved prompt snapshot:\n{prompt_path}", title="Snapshot")

    rpanel("Contacting API for summary…", title="ChatGPT")
    t0 = time.time()
    payload = call_openai_json(SYSTEM_PROMPT_JDO, user_prompt, temperature=0.2)
    rpanel(f"API call complete in {time.time()-t0:.1f}s", title="Done")

    if not payload:
        return

    missing_before = [k for k in ("summary_top_of_resume", "skills_section", "missing_skills", "notes") if k not in payload]
    if missing_before:
        rpanel("Model omitted keys: " + ", ".join(missing_before) + " — filling defaults.", title="Schema Repair")
    payload = _sanitize_payload(payload)

    STATE["last_payload"] = payload
    overrides = {
        "required_present_csv": required_present_csv,
        "nice_present_csv": nice_present_csv,
        "adjacent_csv": adjacent_csv,
        "missing_csv": missing_csv
    }
    write_outputs(payload, label_prefix="jdo", overrides=overrides)

# ---------- Actions: REFINE (JDO) ----------
def run_refine(instructions: str):
    if not STATE.get("last_payload"):
        rpanel("No previous JDO result to refine. Run 'jdo' first.", title="Notice")
        return
    STATE["last_mode"] = "jdo"
    rbanner("Refine – Ad-hoc instructions (JDO)")

    jd_text = STATE["jd_text"]
    resumes_block = STATE["cv_blocks"]
    cv_plain = STATE["cv_plain"]

    rows = parse_jd_piped_rows(jd_text)
    if not rows:
        rpanel("No parsable JD rows found. Ensure format: aliases | R|N | weight", title="Error")
        return

    req_present, nice_present, missing_all = compute_lists_from_regex(rows, cv_plain)
    required_present_csv = ", ".join(req_present)
    nice_present_csv = ", ".join(nice_present)
    adjacent_csv = ""  # not computed in regex mode
    missing_csv = ", ".join(missing_all)

    previous_json = json.dumps(STATE["last_payload"], indent=2)
    jd_block = jd_structured_block(rows)

    user_prompt = USER_PROMPT_TEMPLATE_REFINE.format(
        jd_structured_block=jd_block,
        resumes_block=resumes_block,
        required_present_csv=required_present_csv or "(none)",
        nice_present_csv=nice_present_csv or "(none)",
        adjacent_csv=adjacent_csv or "(none)",
        missing_csv=missing_csv or "(none)",
        previous_json=previous_json,
        instructions=instructions
    )

    prompt_path = ts_name("refine_prompt_snapshot", "txt")
    with open(prompt_path, "w", encoding="utf-8") as f:
        f.write("----- SYSTEM PROMPT (REFINE) -----\n")
        f.write(SYSTEM_PROMPT_REFINE)
        f.write("\n\n----- USER PROMPT (REFINE) -----\n")
        f.write(user_prompt)
    rpanel(f"Saved refine prompt snapshot:\n{prompt_path}", title="Snapshot")

    rpanel("Contacting API for refinement…", title="ChatGPT")
    t0 = time.time()
    payload = call_openai_json(SYSTEM_PROMPT_REFINE, user_prompt, temperature=0.2)
    rpanel(f"API call complete in {time.time()-t0:.1f}s", title="Done")

    if not payload:
        return

    missing_before = [k for k in ("summary_top_of_resume", "skills_section", "missing_skills", "notes") if k not in payload]
    if missing_before:
        rpanel("Model omitted keys: " + ", ".join(missing_before) + " — filling defaults.", title="Schema Repair")
    payload = _sanitize_payload(payload)

    STATE["last_payload"] = payload
    overrides = {
        "required_present_csv": required_present_csv,
        "nice_present_csv": nice_present_csv,
        "adjacent_csv": adjacent_csv,
        "missing_csv": missing_csv
    }
    write_outputs(payload, label_prefix="refine", overrides=overrides)

# ---------- Input helpers ----------
def safe_multiline_input(prompt_title: str) -> str:
    rpanel(f"Paste {prompt_title} below. Type a single 'END' on its own line to finish.", title="Paste Mode")
    lines = []
    while True:
        try:
            ln = input()
        except EOFError:
            break
        if ln.strip() == "END":
            break
        lines.append(ln)
    return "\n".join(lines).strip()

# ---------- Actions: JOBLOCK (initial parse + transform) ----------
def run_joblock():
    STATE["last_mode"] = "jb"
    rbanner("JobLock – Single Job Block Refinement")

    if not STATE.get("jd_text"):
        rpanel("No JD loaded. Use 'reload' to select a JD file first.", title="Notice")
        return

    rows_w = parse_jd_piped_rows_with_weight(STATE["jd_text"])
    if not rows_w:
        rpanel("Could not parse any JD rows. Ensure 'aliases | R|N | weight'.", title="Error")
        return

    jd_weighted_block = "\n".join(
        f"{canonical} | {cat} | weight: {weight} | variants: {', '.join(variants)}"
        for (canonical, variants, cat, weight) in rows_w
    )

    jl_raw = safe_multiline_input("the FULL JOBLOCK (header, description, bullets, skills) in any format. End with 'END'.")

    user_prompt = USER_PROMPT_TEMPLATE_JOBLOCK.format(
        jd_weighted_block=jd_weighted_block,
        jl_raw=jl_raw or ""
    )

    prompt_path = ts_name("joblock_prompt_snapshot", "txt")
    with open(prompt_path, "w", encoding="utf-8") as f:
        f.write("----- SYSTEM PROMPT (JOBLOCK) -----\n")
        f.write(SYSTEM_PROMPT_JOBLOCK)
        f.write("\n\n----- USER PROMPT (JOBLOCK) -----\n")
        f.write(user_prompt)
    rpanel(f"Saved prompt snapshot:\n{prompt_path}", title="Snapshot")

    rpanel("Contacting API for JobLock refinement…", title="ChatGPT")
    t0 = time.time()
    payload = call_openai_json(SYSTEM_PROMPT_JOBLOCK, user_prompt, temperature=0.2)
    rpanel(f"API call complete in {time.time()-t0:.1f}s", title="Done")

    if not payload:
        return

    payload.setdefault("header", {"first_line_role": "<< TBD >>", "middle_line_company_location": "<< TBD >>", "last_line_dates": "<< TBD >>"})
    payload.setdefault("description", "<< TBD >>")
    payload.setdefault("bullets", [])
    payload.setdefault("skills_csv", "")
    payload.setdefault("change_log", {"removed_bullets": [], "rewritten_bullets": []})

    STATE["last_joblock_payload"] = payload
    write_joblock_outputs(payload, label_prefix="joblock")

# ---------- Actions: JOBLOCK REFINE (ad-hoc) ----------
def run_joblock_refine(instructions: str):
    if not STATE.get("last_joblock_payload"):
        rpanel("No previous JobLock result to refine. Run 'jb' first.", title="Notice")
        return
    STATE["last_mode"] = "jb"
    rbanner("Refine – Ad-hoc instructions (JobLock)")

    rows_w = parse_jd_piped_rows_with_weight(STATE["jd_text"])
    if not rows_w:
        rpanel("Could not parse any JD rows. Ensure 'aliases | R|N | weight'.", title="Error")
        return

    jd_weighted_block = "\n".join(
        f"{canonical} | {cat} | weight: {weight} | variants: {', '.join(variants)}"
        for (canonical, variants, cat, weight) in rows_w
    )

    previous_json = json.dumps(STATE["last_joblock_payload"], indent=2)

    user_prompt = USER_PROMPT_TEMPLATE_JOBLOCK_REFINE.format(
        jd_weighted_block=jd_weighted_block,
        previous_json=previous_json,
        instructions=instructions
    )

    prompt_path = ts_name("joblock_refine_prompt_snapshot", "txt")
    with open(prompt_path, "w", encoding="utf-8") as f:
        f.write("----- SYSTEM PROMPT (JOBLOCK REFINE) -----\n")
        f.write(SYSTEM_PROMPT_JOBLOCK_REFINE)
        f.write("\n\n----- USER PROMPT (JOBLOCK REFINE) -----\n")
        f.write(user_prompt)
    rpanel(f"Saved refine prompt snapshot:\n{prompt_path}", title="Snapshot")

    rpanel("Contacting API for JobLock refinement…", title="ChatGPT")
    t0 = time.time()
    payload = call_openai_json(SYSTEM_PROMPT_JOBLOCK_REFINE, user_prompt, temperature=0.2)
    rpanel(f"API call complete in {time.time()-t0:.1f}s", title="Done")

    if not payload:
        return

    payload.setdefault("header", {"first_line_role": "<< TBD >>", "middle_line_company_location": "<< TBD >>", "last_line_dates": "<< TBD >>"})
    payload.setdefault("description", "<< TBD >>")
    payload.setdefault("bullets", [])
    payload.setdefault("skills_csv", "")
    payload.setdefault("change_log", {"removed_bullets": [], "rewritten_bullets": []})

    STATE["last_joblock_payload"] = payload
    write_joblock_outputs(payload, label_prefix="joblock_refine")

# ---------- UI: pickers & menu (plain input) ----------
def pick_file_from_list(title: str, folder: str, items: List[str], allow_multi: bool = False) -> Optional[List[str]]:
    if not items:
        rpanel(f"No {title} found in:\n{folder}", title="Notice")
        return None

    if RICH:
        from rich import box
        from rich.table import Table
        table = Table(title=f"{title} in {folder}", box=box.ROUNDED, show_lines=False)
        table.add_column("#", style="bold", justify="right", no_wrap=True)
        table.add_column("File")
        for i, path in enumerate(items, 1):
            table.add_row(str(i), os.path.basename(path))
        console.print(table)
    else:
        print(f"\n{title} in {folder}")
        for i, path in enumerate(items, 1):
            print(f"  {i}. {os.path.basename(path)}")

    tip = "e.g., 1,3,4" if allow_multi else "single number"
    while True:
        ans = safe_input(f"Select {title} [{tip}] (or 'c' to cancel): ").lower()
        if ans in ("c", "q", "quit", "exit"):
            return None
        if allow_multi and ans and all(x.strip().isdigit() for x in ans.split(",")):
            idxs = [int(x.strip()) for x in ans.split(",")]
            ok = [items[i - 1] for i in idxs if 1 <= i <= len(items)]
            if ok:
                return ok
        elif ans.isdigit():
            i = int(ans)
            if 1 <= i <= len(items):
                return [items[i - 1]]
        rpanel("Invalid choice.", title="Error")

def choose_folder_and_files():
    while True:
        folder = safe_input("Folder containing __JD / __CV files: ")
        folder = normalize_folder(folder)
        if os.path.isdir(folder):
            STATE["folder"] = folder
            break
        rpanel("Folder not found. Try again.", title="Error")

    jd_files = find_files_with_suffix(STATE["folder"], "__JD")
    cv_files = find_files_with_suffix(STATE["folder"], "__CV")

    pick_jd = pick_file_from_list("Job Descriptions (*__JD.*)", STATE["folder"], jd_files, allow_multi=False)
    if not pick_jd:
        return
    STATE["jd_path"] = pick_jd[0]
    STATE["jd_text"] = read_text_any(STATE["jd_path"])

    pick_cvs = pick_file_from_list("Resumes (*__CV.*)", STATE["folder"], cv_files, allow_multi=True)
    if not pick_cvs:
        return
    STATE["cv_paths"] = pick_cvs
    cv_blocks, cv_plain = build_resumes_block(STATE["cv_paths"])
    STATE["cv_blocks"] = cv_blocks
    STATE["cv_plain"] = cv_plain

    show_loaded()

def show_loaded():
    if RICH:
        from rich import box
        from rich.table import Table
        table = Table(title="Loaded Files", box=box.ROUNDED, show_lines=False)
        table.add_column("Type", style="bold")
        table.add_column("Path")
        table.add_row("Folder", STATE["folder"] or "[not set]")
        table.add_row("JD", STATE["jd_path"] or "[not set]")
        for i, p in enumerate(STATE["cv_paths"], 1):
            table.add_row(f"CV #{i}", p)
        console.print(table)
    else:
        print("\nLoaded Files")
        print(f"  Folder: {STATE['folder']}")
        print(f"  JD:     {STATE['jd_path']}")
        for i, p in enumerate(STATE["cv_paths"], 1):
            print(f"  CV #{i}: {p}")

# ---------- Menu ----------
def main_menu():
    rbanner("Main Menu")
    rpanel(
        "Commands:\n"
        "  jdo     → JD Overall summary (regex scan + single AI summary)\n"
        "  jb      → JobLock (paste ONE job block → parse + refine + change log)\n"
        "  jbr     → Refine the LAST JobLock using free-text instructions\n"
        "  joblock → same as 'jb'\n"
        "  reload  → Choose folder & files again\n"
        "  show    → Show current selections\n"
        "  q       → Quit\n\n"
        "Ad-hoc refinement:\n"
        "  Type any instruction (not a command) to refine the LAST result.\n"
        "  - If your last run was 'jdo', it refines JDO.\n"
        "  - If your last run was 'jb', it refines the JobLock.\n",
        title="How to use"
    )

    while True:
        cmd = safe_input("action or refinement (jdo/jb/jbr/joblock/reload/show/q OR instructions): ")
        low = cmd.lower()
        if not cmd:
            continue
        if low in ("q", "quit", "exit"):
            rpanel("Goodbye.", title="Exit")
            return
        if low == "reload":
            choose_folder_and_files(); continue
        if low == "show":
            show_loaded(); continue
        if low == "jdo":
            if not (STATE.get("jd_path") and STATE.get("cv_paths")):
                rpanel("Load a JD and at least one CV first (use 'reload').", title="Notice")
            else:
                run_jdo()
            continue
        if low in ("jb", "joblock"):
            if not STATE.get("jd_path"):
                rpanel("Load a JD first (use 'reload').", title="Notice")
            else:
                run_joblock()
            continue
        if low == "jbr":
            run_joblock_refine(safe_input("Enter JobLock refinement instructions: "))
            continue

        # Free-text ad-hoc refinement routing
        if STATE.get("last_mode") == "jb":
            run_joblock_refine(cmd)
        else:
            run_refine(cmd)

# ---------- Entry ----------
def main():
    rbanner("Resume/JD – Regex Scan from Piped JD Rows + Single AI Summary + JobLock (+ ad-hoc refine)")
    rpanel(
        "JD file must be one skill per line: <aliases,comma> | <R|N> | <weight>\n"
        "Step 1: Load files → select one *__JD.* and one or more *__CV.* files.\n"
        "Step 2: Run 'jdo' to regex-scan skills and generate the intro summary.\n"
        "Step 3: Type free-form instructions to refine the JDO prose.\n"
        "Step 4: Run 'jb' to paste a single JobLock; the AI parses & refines it using JD weights.\n"
        "Step 5: After 'jb', type free-form instructions (or use 'jbr') to refine the JobLock.",
        title="Overview"
    )
    print("Enter path to your folder with __JD / __CV files (or press Ctrl+C to quit):", flush=True)
    if not sys.stdin:
        rpanel("No stdin available (interactive input). Run from a terminal.", title="Error")
        return
    choose_folder_and_files()
    main_menu()

if __name__ == "__main__":
    print("[Resume Tailor] Launching…", flush=True)
    if FORCE_PLAIN:
        print("[Resume Tailor] RT_FORCE_PLAIN=1 → using plain prints", flush=True)
    try:
        main()
    except KeyboardInterrupt:
        rpanel("Goodbye.", title="Exit")
