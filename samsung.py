"""
samsung.py — Samsung / QUESS consolidated timesheet extractor.

Reads the full Excel sheet as text and sends it to the LLM in one call.
The LLM produces a JSON array of employee records — no per-employee Python parsing.

Public API:
    extract_from_bytes(file_bytes, filename, client_name) -> list[dict]
    extract_from_path(file_path, client_name)             -> list[dict]
"""

import json
import logging
import os
import re
import sys
import tempfile
from pathlib import Path

import boto3
import openpyxl
from botocore.config import Config

from constants import CONFIDENCE_INSTRUCTION
from prompt_loader import get_prompt
from schema import OUTPUT_SCHEMA

logger = logging.getLogger(__name__)

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "ap-south-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL", "arn:aws:bedrock:ap-south-1:019398996451:application-inference-profile/03i5rpyxhzwt")

# ── Excel → per-employee text chunks ─────────────────────────────────────────

def _xlsx_to_employee_chunks(xlsx_path: str) -> list[str]:
    """
    Parse vendor-report layout (employees as columns, dates as rows).
    Returns one text block per employee.
    """
    wb   = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws   = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    if not rows:
        return []

    labels = [str(r[0]).strip() if r[0] is not None else "" for r in rows]

    def find_row(name):
        n = name.lower()
        for i, l in enumerate(labels):
            if l.lower() == n:
                return i
        return None

    emp_row    = find_row("empcode")
    name_row   = find_row("name")
    agency_row = find_row("agency name")

    date_re   = re.compile(r"^\d{1,2}-[A-Za-z]{3}-\d{4}$")
    date_rows = [i for i, l in enumerate(labels) if date_re.match(l)]

    summary_labels = [
        "Total Present", "Total Comp Off", "Total Leave", "Total WFH",
        "Total Days", "LOP", "Approval Status", "HR Remarks",
    ]
    summary_rows = {lbl: find_row(lbl) for lbl in summary_labels}
    summary_rows = {k: v for k, v in summary_rows.items() if v is not None}

    n_cols = len(rows[0]) if rows else 0
    chunks = []
    for col in range(1, n_cols):
        emp_code = rows[emp_row][col] if emp_row is not None and col < len(rows[emp_row]) else None
        if not emp_code:
            continue

        name   = rows[name_row][col]   if name_row   is not None and col < len(rows[name_row])   else ""
        agency = rows[agency_row][col] if agency_row is not None and col < len(rows[agency_row]) else ""

        lines = [
            f"EmpCode: {emp_code}",
            f"Name: {name}",
            f"Agency: {agency}",
            "",
            "Daily attendance (Date → Status):",
        ]
        for r in date_rows:
            val = rows[r][col] if col < len(rows[r]) else ""
            lines.append(f"{labels[r]}\t{val if val is not None else ''}")

        lines.append("")
        lines.append("Summary:")
        for lbl, r in summary_rows.items():
            val = rows[r][col] if col < len(rows[r]) else ""
            lines.append(f"{lbl}: {val if val is not None else ''}")

        chunks.append("\n".join(lines))

    return chunks


# ── Bedrock call — one employee ───────────────────────────────────────────────

_bedrock_client = boto3.client(
    "bedrock-runtime",
    region_name=BEDROCK_REGION,
    config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
)


def _call_bedrock_one(emp_text: str) -> dict:
    """Send one employee's data to Bedrock and return a single parsed dict."""
    prompt = get_prompt("samsung", schema=json.dumps(OUTPUT_SCHEMA, indent=2),
                        timesheet_data=emp_text)
    prompt += CONFIDENCE_INSTRUCTION

    import time
    last_err = None
    for attempt in range(1, 4):
        try:
            response = _bedrock_client.converse(
                modelId=BEDROCK_MODEL,
                messages=[{"role": "user", "content": [{"text": prompt}]}],
                inferenceConfig={"maxTokens": 8192},
            )
            raw = response["output"]["message"]["content"][0]["text"]
            break
        except Exception as e:
            last_err = e
            wait = attempt * 10
            logger.warning("Bedrock attempt %d failed: %s — retrying in %ds", attempt, e, wait)
            time.sleep(wait)
    else:
        raise RuntimeError(f"Bedrock failed after 3 attempts: {last_err}") from last_err

    if "```json" in raw:
        raw = raw.split("```json")[1].split("```")[0].strip()
    elif "```" in raw:
        raw = raw.split("```")[1].split("```")[0].strip()
    m = re.search(r"(\[.*\]|\{.*\})", raw, re.DOTALL)
    if m:
        raw = m.group(1)

    from json_repair import repair_json
    try:
        parsed = json.loads(raw)
    except json.JSONDecodeError:
        logger.warning("Raw JSON malformed — attempting repair")
        parsed = json.loads(repair_json(raw))

    return parsed if isinstance(parsed, list) else parsed


# ── Save output ───────────────────────────────────────────────────────────────

def _save_to_claude_outputs(records: list, filename: str) -> str:
    from datetime import datetime
    out_dir = Path("claude_outputs")
    out_dir.mkdir(exist_ok=True)
    ts       = datetime.now().strftime("%Y%m%d_%H%M%S")
    stem     = Path(filename).stem.replace(" ", "_")
    out_path = out_dir / f"samsung_{stem}_{ts}.json"
    out_path.write_text(json.dumps(records, indent=2))
    logger.info("Saved %d record(s) → %s", len(records), out_path)
    return str(out_path)


# ── Core processing ───────────────────────────────────────────────────────────

def _process_xlsx(xlsx_path: str) -> list[dict]:
    from concurrent.futures import ThreadPoolExecutor, as_completed

    chunks = _xlsx_to_employee_chunks(xlsx_path)
    logger.info("Found %d employee(s) — processing in parallel", len(chunks))

    results = [None] * len(chunks)

    def process_one(idx_chunk):
        idx, chunk = idx_chunk
        try:
            rec = _call_bedrock_one(chunk)
            if isinstance(rec, list):
                rec = rec[0]
            return idx, rec
        except Exception as e:
            logger.error("Failed for chunk %d: %s", idx, e)
            return idx, None

    with ThreadPoolExecutor(max_workers=min(len(chunks), 10)) as executor:
        futures = {executor.submit(process_one, (i, c)): i for i, c in enumerate(chunks)}
        for future in as_completed(futures):
            idx, rec = future.result()
            if rec is not None:
                results[idx] = rec

    return [r for r in results if r is not None]


# ── Public entry points ───────────────────────────────────────────────────────

def extract_from_path(file_path: str, client_name: str = "") -> list[dict]:
    ext = os.path.splitext(file_path)[1].lower()
    if ext not in (".xlsx", ".xls"):
        raise ValueError(f"Samsung extractor only supports .xlsx/.xls, got '{ext}'")
    results = _process_xlsx(file_path)
    _save_to_claude_outputs(results, os.path.basename(file_path))
    return results


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str = "") -> list[dict]:
    ext = os.path.splitext(filename)[1].lower()
    if ext not in (".xlsx", ".xls"):
        raise ValueError(f"Samsung extractor only supports .xlsx/.xls, got '{ext}'")

    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name

    try:
        results = _process_xlsx(tmp_path)
        _save_to_claude_outputs(results, filename)
        return results
    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass


def extract_from_multi_bytes(files: list, client_name: str = "") -> list:
    """Process each attachment separately and return combined results."""
    all_results = []
    for file_bytes, filename in files:
        result = extract_from_bytes(file_bytes, filename, client_name)
        if isinstance(result, list):
            all_results.extend(result)
        else:
            all_results.append(result)
    return all_results


# ── CLI ───────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx_path")
    ap.add_argument("--emp-code", default=None, help="Filter output to this EmpCode")
    args = ap.parse_args()

    logging.basicConfig(level=logging.INFO, stream=sys.stderr)
    results = extract_from_path(args.xlsx_path)

    if args.emp_code:
        results = [r for r in results if r.get("client_employee_code") == args.emp_code
                   or r.get("employee_code") == args.emp_code]

    print(json.dumps(results, indent=2))
