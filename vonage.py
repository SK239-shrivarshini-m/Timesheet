"""
vonage.py — Vonage/BlueYonder annual Excel timesheet extractor.

Flow:
  1. Python reads the Excel to find the previous calendar month sheet,
     serialises its raw rows into a plain-text table, and reads employee
     metadata from the Summary sheet.
  2. That text is sent to Bedrock Claude with the vonage prompt from prompts.yaml,
     which returns the standard daily_payload / ATTRIBUTE_N attendance JSON.

Entry points
------------
extract_from_bytes(file_bytes, filename, client_name)   ← called by email_processor
extract_from_path(file_path, client_name)               ← CLI / direct use
extract_from_multi_bytes(files, client_name)            ← multiple attachments
"""

import json
import logging
import os
import tempfile
from datetime import date, datetime
from pathlib import Path

import boto3
import openpyxl
from botocore.config import Config

from constants import CONFIDENCE_INSTRUCTION
from prompt_loader import get_prompt
from schema import OUTPUT_SCHEMA

logger = logging.getLogger(__name__)

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "us-east-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL",  "us.anthropic.claude-sonnet-4-6")

# ── Month helpers ─────────────────────────────────────────────────────────────

MONTH_ABBR = {
    1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr",
    5: "May", 6: "Jun", 7: "Jul", 8: "Aug",
    9: "Sep", 10: "Oct", 11: "Nov", 12: "Dec",
}


def _prev_month(ref: date):
    if ref.month == 1:
        return ref.year - 1, 12
    return ref.year, ref.month - 1


def _sheet_name(year: int, month: int) -> str:
    return f"{MONTH_ABBR[month]}{str(year)[-2:]}"


# ── Step 1: extract raw sheet text ───────────────────────────────────────────

def _email_to_name(value: str) -> str:
    """Convert an email like 'nagarajan.thirugnanam@vonage.com' to 'Nagarajan Thirugnanam'."""
    if "@" in value:
        local = value.split("@")[0]
        parts = local.replace(".", " ").replace("_", " ").replace("-", " ").split()
        return " ".join(p.capitalize() for p in parts)
    return value

def _resolve_sheet_name(available: list, year: int, month: int) -> str:
    """Ask the LLM to pick the correct sheet name for the target month."""
    month_label = f"{MONTH_ABBR[month]} {year}"
    prompt = (
        f"Given the following sheet names from an Excel workbook:\n"
        f"{json.dumps(available)}\n\n"
        f"Which sheet name corresponds to the month: {month_label}?\n"
        f"Reply with ONLY the exact sheet name string, nothing else."
    )

    bedrock = boto3.client(
        "bedrock-runtime",
        region_name=BEDROCK_REGION,
        config=Config(read_timeout=60, connect_timeout=10, retries={"max_attempts": 2}),
    )
    response = bedrock.converse(
        modelId=BEDROCK_MODEL,
        messages=[{"role": "user", "content": [{"text": prompt}]}],
        inferenceConfig={"maxTokens": 50},
    )
    chosen = response["output"]["message"]["content"][0]["text"].strip().strip('"').strip("'")
    logger.info("[VONAGE] LLM chose sheet: '%s' for %s", chosen, month_label)

    if chosen not in available:
        raise ValueError(
            f"LLM returned sheet '{chosen}' which is not in available sheets: {available}"
        )
    return chosen


def _read_sheet_as_text(file_path: str, original_filename: str = "") -> tuple:
    ref  = date.today()
    year, month = _prev_month(ref)

    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    available = wb.sheetnames
    logger.info("Available sheets: %s", available)

    target_sheet = _resolve_sheet_name(available, year, month)

    employee_name = ""
    approver_name = ""
    doj           = ""
    if "Summary" in available:
        for row in wb["Summary"].iter_rows(values_only=True):
            if not row or row[0] is None:
                continue
            label = str(row[0]).strip().lower()
            val   = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ""
            if "contractor name" in label and val:
                employee_name = val
            elif "vonage manager" in label and val:
                approver_name = _email_to_name(val)
            elif "start date" in label and val and val != "MM/DD/YYYY":
                doj = val

    if not employee_name:
        name_source = original_filename or os.path.basename(file_path)
        parts = os.path.splitext(name_source)[0].split("_", 2)
        employee_name = parts[2].strip() if len(parts) >= 3 else os.path.splitext(name_source)[0]

    lines = []
    for row in wb[target_sheet].iter_rows(values_only=True):
        if any(v is not None for v in row):
            lines.append(" | ".join(str(v) if v is not None else "" for v in row))
    wb.close()

    return "\n".join(lines), employee_name, approver_name, doj, year, month


# ── Step 2: call Bedrock ──────────────────────────────────────────────────────

def _call_bedrock(sheet_text: str, employee_name: str, approver_name: str,
                  doj: str, year: int, month: int) -> dict:
    month_label = f"{MONTH_ABBR[month]}{str(year)[-2:]}"
    prompt = get_prompt("vonage", schema=json.dumps(OUTPUT_SCHEMA, indent=2))

    user_message = (
        f"Employee Name: {employee_name}\n"
        f"Approver / Manager: {approver_name}\n"
        f"Date of Joining: {doj}\n"
        f"Sheet: {month_label} ({year}-{month:02d})\n\n"
        f"Raw timesheet data:\n{sheet_text}\n\n"
        f"{prompt}"
        f"\n\n{CONFIDENCE_INSTRUCTION}"
    )

    bedrock = boto3.client(
        "bedrock-runtime",
        region_name=BEDROCK_REGION,
        config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
    )
    response = bedrock.converse(
        modelId=BEDROCK_MODEL,
        messages=[{"role": "user", "content": [{"text": user_message}]}],
        inferenceConfig={"maxTokens": 8192},
    )
    raw = response["output"]["message"]["content"][0]["text"]
    logger.info("[VONAGE] Bedrock raw response (first 300 chars): %s", raw[:300])

    if "```json" in raw:
        raw = raw.split("```json")[1].split("```")[0].strip()
    elif "```" in raw:
        raw = raw.split("```")[1].split("```")[0].strip()

    return json.loads(raw)


# ── Save debug output ─────────────────────────────────────────────────────────

def _save_output(result: dict, filename: str) -> None:
    try:
        out_dir  = Path(os.path.dirname(os.path.abspath(__file__))) / "claude_outputs"
        out_dir.mkdir(exist_ok=True)
        ts       = datetime.now().strftime("%Y%m%d_%H%M%S")
        stem     = Path(filename).stem.replace(" ", "_")
        out_path = out_dir / f"vonage_{stem}_{ts}.json"
        out_path.write_text(json.dumps(result, indent=2), encoding="utf-8")
        logger.info("[VONAGE] Saved → %s", out_path)
    except Exception as e:
        logger.warning("[VONAGE] Could not save output: %s", e)


# ── Core pipeline ─────────────────────────────────────────────────────────────

def _process(file_path: str, original_filename: str) -> dict:
    sheet_text, employee_name, approver_name, doj, year, month = _read_sheet_as_text(
        file_path, original_filename
    )
    output = _call_bedrock(sheet_text, employee_name, approver_name, doj, year, month)
    output["employee_code"] = ""
    output["DOJ"]           = ""
    return output


# ── Public entry points ───────────────────────────────────────────────────────

def extract_from_path(file_path: str, client_name: str = "vonage") -> dict:
    output = _process(file_path, os.path.basename(file_path))
    _save_output(output, os.path.basename(file_path))
    return output


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str = "vonage") -> dict:
    ext = os.path.splitext(filename)[1].lower()
    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name
    try:
        output = _process(tmp_path, filename)
        _save_output(output, filename)
        return output
    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass


def extract_from_multi_bytes(files: list, client_name: str = "vonage") -> list:
    results = []
    for file_bytes, filename in files:
        result = extract_from_bytes(file_bytes, filename, client_name)
        if isinstance(result, list):
            results.extend(result)
        else:
            results.append(result)
    return results


# ── CLI ───────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import sys
    logging.basicConfig(level=logging.INFO, format="%(levelname)s | %(message)s")
    if len(sys.argv) < 2:
        print("Usage: python vonage.py <path_to_xlsx>")
        sys.exit(1)
    print(json.dumps(extract_from_path(sys.argv[1]), indent=2, ensure_ascii=False))
