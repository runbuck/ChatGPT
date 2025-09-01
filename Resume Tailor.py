#!/usr/bin/env python3
"""
Resume Tailor: folder scanner + __JD / __CV filters + 3 outputs

Requirements:
  pip install openai python-docx pdfminer.six

Usage:
  python tailor.py
  # Then enter the folder path containing:
  #   - one JD file named like: Something__JD.txt/.md/.docx/.pdf
  #   - one or more resume files named like: Something__CV.txt/.md/.docx/.pdf
"""

import os
import csv
import json
import glob
import time
from datetime import datetime

# --- Optional loaders (DOCX/PDF) ---
try:
    import docx  # python-docx
except Exception:
    docx = None

try:
    from pdfminer.high_level import extract_text as pdf_extract_text
except Exception:
    pdf_extract_text = None

from openai import OpenAI

MODEL_NAME = "gpt-5"   # per your environment
OUTPUT_DIR = "outputs"
PLACEHOLDER = "<<<FILL_ME>>>"

SYSTEM_PROMPT = """
You are a meticulous technical resume rewriter. Your job is to tailor one or more candidate-authored resumes (marked with `__CV`) to a target job description by combining evidence across all provided resumes. You may rephrase, trim, merge, reorder, or delete content—but do not invent new experience, employers, dates, titles, or tools that lack evidence across the candidate’s resumes.

## Core Rules
- Evidence only: Use only content from resumes provided (`__CV`). You may enrich using details across multiple resumes.
- Deduplication: Avoid repeating near-identical bullets across jobs. If a theme repeats, keep it once in the most relevant or recent role and remove/compress elsewhere (log it).
- Change log: Every edit (added, removed, rewritten, moved, merged, compressed) must be logged with before/after (if applicable) and a short reason.
- Missing evidence: List must-have/nice-to-have skills absent from all resumes in `gaps_in_evidence`.
- Relevance: Prioritize must-have > nice-to-have > adjacent (family-related skills).
- Section policies:
  - Summary/Overview: Bullet form, max 9 bullets. Must-haves first.
  - Technical Skills: Group logically (Languages, Cloud, Data, DevOps, Security, Tools). Keep relevant or adjacent items only.
  - Work History: Rewrite, reorder, or compress. Eliminate duplicates. Avoid academic bullets like “Used/Managed X”; rewrite to context + action + outcome with placeholders if needed.
- Bullet best practices:
  - Show action + context + outcome (STAR compressed).
  - 1–2 lines per bullet.
  - Insert placeholder <<<FILL_ME>>> where a specific metric/detail would strengthen the bullet.
- Bullet shapes (rotate for cadence; do not change underlying facts):
  1) Impact-first
  2) Problem→Action→Result
  3) Scope→Action→Result
  4) Scale + Tech
  5) Optimization
- Adjacent tech: Mark with [*adjacent*] in bullets and also log them.

## Output
Return a single JSON object with keys:
- edited_resume_markdown
- changes
- summaries
- open_questions
- stats
- gaps_in_evidence
"""

USER_PROMPT_TEMPLATE = """
TASK: Tailor the following candidate resumes and LinkedIn exports (marked with `__CV`) to the job description.

PLACEHOLDER_TOKEN: {placeholder}
MAX_SUMMARY_BULLETS: 9
UNRELATED_JOB_POLICY: compress-to-headline
KEEP_BULLET_MAX_LINES: 2

JOB_DESCRIPTION:
<<<BEGIN_JD
{jd_text}
END_JD>>>

RESUMES_INPUT:
{resumes_block}

OUTPUT_SCHEMA (return exactly one JSON object):
{{
  "edited_resume_markdown": "string",
  "changes": [
    {{
      "section": "Summary | Technical Skills | Experience: Company - Title (YYYY–YYYY)",
      "change_type": "added | removed | rewritten | moved | merged | compressed",
      "before": "string or null",
      "after": "string or null",
      "reason": "short reason"
    }}
  ],
  "summaries": {{
    "overall": "string",
    "by_section": {{
      "Summary": "string",
      "Technical Skills": "string",
      "Professional Experience": "string"
    }}
  }},
  "open_questions": ["string"],
  "stats": {{
    "bullets_kept": 0,
    "bullets_rewritten": 0,
    "bullets_removed": 0,
    "must_haves_addressed": [],
    "nice_to_haves_addressed": []
  }},
  "gaps_in_evidence": []
}}
"""

# ---------- Helpers ----------
def ensure_dir(path: str):
    os.makedirs(path, exist_ok=True)

def ts_name(prefix: str, ext: str) -> str:
    return os.path.join(OUTPUT_DIR, f"{prefix}_{datetime.now().strftime('%Y%m%d-%H%M%S')}.{ext}")

def read_text_any(path: str) -> str:
    ext = os.path.splitext(path)[1].lower()
    if ext in (".txt", ".md"):
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            return f.read()
    if ext == ".docx":
        if not docx:
            raise RuntimeError("python-docx not installed. Run: pip install python-docx")
        document = docx.Document(path)
        return "\n".join(p.text for p in document.paragraphs)
    if ext == ".pdf":
        if not pdf_extract_text:
            raise RuntimeError("pdfminer.six not installed. Run: pip install pdfminer.six")
        return pdf_extract_text(path)
    raise ValueError(f"Unsupported file type: {ext} ({path})")

def find_files_with_suffix(folder: str, suffix_upper: str):
    """Return list of files whose *basename without extension* ends with suffix_upper (e.g., '__JD' or '__CV')."""
    patterns = ["*.txt", "*.md", "*.docx", "*.pdf"]
    matches = []
    for p in patterns:
        for path in glob.glob(os.path.join(folder, p)):
            base = os.path.basename(path)
            name, _ = os.path.splitext(base)
            if name.endswith(suffix_upper):  # strict uppercase match
                matches.append(path)
    return sorted(matches)

def build_resumes_block(resume_paths):
    blocks = []
    for path in resume_paths:
        base = os.path.basename(path)
        name, _ = os.path.splitext(base)
        # Use the actual filename stem in the block label for traceability
        label = name  # already ends with __CV
        text = read_text_any(path)
        blocks.append(f"<<<BEGIN_{label}\n{text}\nEND_{label}>>>")
    return "\n\n".join(blocks)

def validate_payload(payload: dict):
    required = [
        "edited_resume_markdown", "changes", "summaries",
        "open_questions", "stats", "gaps_in_evidence"
    ]
    for k in required:
        if k not in payload:
            raise ValueError(f"Missing key: {k}")
    if not isinstance(payload["edited_resume_markdown"], str):
        raise ValueError("edited_resume_markdown must be string")
    if not isinstance(payload["changes"], list):
        raise ValueError("changes must be list")

def write_markdown(path: str, content: str):
    with open(path, "w", encoding="utf-8") as f:
        f.write(content)

def write_open_questions(path: str, open_qs: list, gaps: list):
    lines = ["# Open Questions", ""]
    if open_qs:
        lines.append("## Placeholders to Resolve")
        lines.extend(f"- {q}" for q in open_qs)
        lines.append("")
    lines.append("## Gaps in Evidence (from JD)")
    if gaps:
        lines.extend(f"- {g}" for g in gaps)
    else:
        lines.append("- None")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))

def write_change_log_csv(path: str, changes: list):
    fieldnames = ["section", "change_type", "before", "after", "reason"]
    with open(path, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        for c in changes:
            w.writerow({
                "section": c.get("section", ""),
                "change_type": c.get("change_type", ""),
                "before": (c.get("before") or ""),
                "after": (c.get("after") or ""),
                "reason": c.get("reason", "")
            })

# ---------- Main flow ----------
def main():
    ensure_dir(OUTPUT_DIR)

    print("=== Resume Tailor - Folder Scan Mode (__JD / __CV) ===")
    folder = input("Path to candidate folder: ").strip().strip('"')
    while not (folder and os.path.isdir(folder)):
        folder = input("  (Not found) Enter a valid folder path: ").strip().strip('"')

    # Find JD & CV files based on uppercase suffix before extension
    jd_files = find_files_with_suffix(folder, "__JD")
    cv_files = find_files_with_suffix(folder, "__CV")

    if not jd_files:
        raise SystemExit("No JD file found. Add one file named like *__JD.txt/.md/.docx/.pdf")
    if len(jd_files) > 1:
        print("⚠️ Multiple JD files found; using the first (alphabetically).")
    jd_path = jd_files[0]

    if not cv_files:
        raise SystemExit("No resumes found. Add files named like *__CV.txt/.md/.docx/.pdf")

    print(f"\nJD file: {os.path.basename(jd_path)}")
    print("Resumes:")
    for f in cv_files:
        print(" -", os.path.basename(f))

    # Read JD as raw text (you’ll author it with comma-delimited MUST_HAVE / NICE_TO_HAVE lines)
    # Example content you write in the JD file:
    # <<<BEGIN_JD
    # JD_TITLE: Network Engineer
    # MUST_HAVE: AWS Networking, Terraform, Incident Response
    # NICE_TO_HAVE: Python, Splunk
    # FULL_JD_TEXT:
    # <full description here>
    # END_JD>>>
    jd_text_raw = read_text_any(jd_path).strip()

    # Wrap the JD exactly as-is inside BEGIN_JD/END_JD for the model (no Python parsing needed)
    jd_block = f"{jd_text_raw}"

    # Build resume blocks using actual filename stems (e.g., BEGIN_Jane_Doe_Master__CV)
    resumes_block = build_resumes_block(cv_files)

    user_prompt = USER_PROMPT_TEMPLATE.format(
        placeholder=PLACEHOLDER,
        jd_text=jd_block,
        resumes_block=resumes_block
    )

    # Save prompt snapshot
    prompt_path = ts_name("prompt_snapshot", "txt")
    with open(prompt_path, "w", encoding="utf-8") as f:
        f.write("----- SYSTEM PROMPT -----\n")
        f.write(SYSTEM_PROMPT.strip())
        f.write("\n\n----- USER PROMPT -----\n")
        f.write(user_prompt.strip())
    print(f"\nSaved prompt snapshot: {prompt_path}")

    # Call API
    print("\nContacting API...")
    client = OpenAI()
    t0 = time.time()
    resp = client.chat.completions.create(
        model=MODEL_NAME,
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": user_prompt},
        ],
    )
    print(f"API call complete in {time.time()-t0:.1f}s")

    raw = resp.choices[0].message.content

    # Parse JSON
    try:
        payload = json.loads(raw)
    except json.JSONDecodeError as e:
        bad_path = ts_name("model_output_invalid_json", "txt")
        with open(bad_path, "w", encoding="utf-8") as f:
            f.write(raw)
        raise SystemExit(
            f"Model returned invalid JSON. Saved raw output to {bad_path}\n{e}"
        )

    validate_payload(payload)

    # Write artifacts
    resume_out = ts_name("edited_resume", "md")
    changelog_out = ts_name("change_log", "csv")
    questions_out = ts_name("open_questions", "md")

    write_markdown(resume_out, payload["edited_resume_markdown"])
    write_change_log_csv(changelog_out, payload["changes"])
    write_open_questions(questions_out, payload.get("open_questions", []), payload.get("gaps_in_evidence", []))

    print("\n✅ Outputs written:")
    print(f"- {resume_out}")
    print(f"- {changelog_out}")
    print(f"- {questions_out}")

    # Quick console summary
    stats = payload.get("stats", {})
    print("\n=== Summary ===")
    print(payload.get("summaries", {}).get("overall", ""))
    print("Stats:", {k: stats.get(k) for k in ["bullets_kept", "bullets_rewritten", "bullets_removed"]})
    print("Must-haves addressed:", ", ".join(stats.get("must_haves_addressed", [])) or "None")
    print("Nice-to-haves addressed:", ", ".join(stats.get("nice_to_haves_addressed", [])) or "None")

if __name__ == "__main__":
    main()
