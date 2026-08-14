"""sagility.py — Sagility timesheet extractor.

Reads Excel sheets directly with openpyxl and sends the cell data as text
to Bedrock — no Excel COM, no PDF conversion, no image rendering.
Handles files with 1–N employee sheets.
"""

import json
import logging
import os
import re
import tempfile

import boto3
import openpyxl

from botocore.config import Config
from constants import CONFIDENCE_INSTRUCTION
from prompt_loader import get_prompt
from schema import OUTPUT_SCHEMA

logger = logging.getLogger(__name__)

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "ap-south-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL", "arn:aws:bedrock:ap-south-1:019398996451:application-inference-profile/03i5rpyxhzwt")


# ── Excel → text ──────────────────────────────────────────────────────────────

def _xlsx_to_text(xlsx_path: str) -> str:
    """
    Read every sheet in the workbook and render it as tab-separated text.
    Each sheet is preceded by '--- SHEET: <name> ---'.
    Empty cells are represented as empty strings between tabs.
    """
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    parts = []
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        lines = [f"--- SHEET: {sheet_name} ---"]
        for row in ws.iter_rows(values_only=True):
            if all(c is None for c in row):
                continue
            cells = [str(c) if c is not None else "" for c in row]
            lines.append("\t".join(cells))
        parts.append("\n".join(lines))
    wb.close()
    return "\n\n".join(parts)


# ── Validation ────────────────────────────────────────────────────────────────

def _validate_hours_in_excel(xlsx_path: str) -> tuple:
    """Return (valid, reason). Checks for any 'Hours' row value > 9."""
    try:
        wb = openpyxl.load_workbook(xlsx_path, data_only=True)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            for row in ws.iter_rows(values_only=True):
                if row and str(row[0] or "").strip().lower() == "hours":
                    for cell in row[1:]:
                        if isinstance(cell, (int, float)) and cell > 9:
                            wb.close()
                            return False, (
                                f"Invalid hours in sheet '{sheet_name}': "
                                f"{cell} exceeds maximum allowed (9)"
                            )
        wb.close()
        return True, None
    except Exception as e:
        logger.warning("Could not validate hours: %s", e)
        return True, None


# ── Employee name extraction ───────────────────────────────────────────────────

def _extract_employee_names(xlsx_path: str) -> dict:
    """Return {sheet_name: full_name} using the 'Signature of the Candidate' row."""
    name_map = {}
    try:
        wb = openpyxl.load_workbook(xlsx_path, data_only=True)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            found = None
            for row in ws.iter_rows(values_only=True):
                if row and str(row[0] or "").strip() == "Signature of the Candidate":
                    for cell in row[1:]:
                        if cell and str(cell).strip():
                            found = str(cell).strip()
                            break
                    break
            name_map[sheet_name] = found or sheet_name
        wb.close()
    except Exception as e:
        logger.warning("Could not extract employee names: %s", e)
    return name_map


def _build_name_hint(name_map: dict) -> str:
    if not name_map:
        return ""
    lines = "\n".join(f"  - {name}" for name in name_map.values() if name)
    return (
        "=== AUTHORITATIVE EMPLOYEE NAMES ===\n"
        "The following are the exact, full employee names taken directly from the source file.\n"
        "Use these names verbatim for 'employee_name' — do NOT infer names from elsewhere:\n"
        f"{lines}\n"
        "Match each sheet/block to its name by context (dates, leave pattern, etc.)."
    )


# ── Bedrock call (text only) ──────────────────────────────────────────────────

def _call_bedrock(excel_text: str, name_hint: str):
    prompt = get_prompt(
        "sagility",
        schema=json.dumps(OUTPUT_SCHEMA, indent=2),
        name_hint=name_hint,
    )
    full_prompt = (
        prompt
        + "\n\n=== EXCEL DATA ===\n"
        + excel_text
        + CONFIDENCE_INSTRUCTION
    )

    bedrock = boto3.client(
        "bedrock-runtime",
        region_name=BEDROCK_REGION,
        config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
    )
    logger.info("Sending Excel text (%d chars) to Bedrock (%s)", len(full_prompt), BEDROCK_MODEL)
    response = bedrock.converse(
        modelId=BEDROCK_MODEL,
        messages=[{"role": "user", "content": [{"text": full_prompt}]}],
        inferenceConfig={"maxTokens": 16384},
    )
    raw = response["output"]["message"]["content"][0]["text"]

    if "```json" in raw:
        raw = raw.split("```json")[1].split("```")[0].strip()
    elif "```" in raw:
        raw = raw.split("```")[1].split("```")[0].strip()
    m = re.search(r"(\[.*\]|\{.*\})", raw, re.DOTALL)
    if m:
        raw = m.group(1)

    raw = re.sub(r",\s*([\}\]])", r"\1", raw)
    raw = re.sub(r'"\s+}', '"}', raw)

    try:
        return json.loads(raw)
    except json.JSONDecodeError as e:
        logger.error("JSON parse failed: %s\nRaw output (first 500 chars): %s", e, raw[:500])
        raise RuntimeError(f"Model returned invalid JSON: {e}") from e


# ── Save output ───────────────────────────────────────────────────────────────

def _save_to_claude_outputs(result, filename: str) -> str:
    from datetime import datetime
    from pathlib import Path
    out_dir = Path("claude_outputs")
    out_dir.mkdir(exist_ok=True)
    ts       = datetime.now().strftime("%Y%m%d_%H%M%S")
    stem     = Path(filename).stem.replace(" ", "_")
    out_path = out_dir / f"sagility_{stem}_{ts}.json"
    out_path.write_text(json.dumps(result, indent=2))
    logger.info("Saved → %s", out_path)
    return str(out_path)


# ── Public entry points ───────────────────────────────────────────────────────

def extract_from_path(file_path: str, client_name: str):
    ext = os.path.splitext(file_path)[1].lower()
    if ext not in (".xlsx", ".xls"):
        raise ValueError(f"Unsupported file type '{ext}' — only Excel files are supported")

    valid, reason = _validate_hours_in_excel(file_path)
    if not valid:
        return {
            "status": "invalid",
            "invalid_reason": f"Timesheet contains invalid working hours — {reason}. Please correct and resubmit.",
            "employee_name": "",
            "month_entries": [],
            "summary": None,
        }

    name_map   = _extract_employee_names(file_path)
    name_hint  = _build_name_hint(name_map)
    excel_text = _xlsx_to_text(file_path)
    result     = _call_bedrock(excel_text, name_hint)
    _save_to_claude_outputs(result, os.path.basename(file_path))
    return result


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str):
    ext = os.path.splitext(filename)[1].lower()
    if ext not in (".xlsx", ".xls"):
        raise ValueError(f"Unsupported file type '{ext}' — only Excel files are supported")

    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name

    try:
        valid, reason = _validate_hours_in_excel(tmp_path)
        if not valid:
            return {
                "status": "invalid",
                "invalid_reason": f"Timesheet contains invalid working hours — {reason}. Please correct and resubmit.",
                "employee_name": "",
                "month_entries": [],
                "summary": None,
            }

        name_map   = _extract_employee_names(tmp_path)
        name_hint  = _build_name_hint(name_map)
        excel_text = _xlsx_to_text(tmp_path)
        result     = _call_bedrock(excel_text, name_hint)
        _save_to_claude_outputs(result, filename)
        return result
    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass


def extract_from_multi_bytes(files: list, client_name: str = "sagility") -> list:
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
    import sys

    ap = argparse.ArgumentParser(description="Extract Sagility timesheet from Excel")
    ap.add_argument("xlsx_path", help="Path to the Excel file")
    ap.add_argument("--client",  default="sagility", help="Client name")
    ap.add_argument("--outfile", default=None, help="Save JSON output to this file")
    args = ap.parse_args()

    logging.basicConfig(level=logging.INFO, stream=sys.stderr)
    result = extract_from_path(args.xlsx_path, args.client)

    output_json = json.dumps(result, indent=2)
    if args.outfile:
        with open(args.outfile, "w") as f:
            f.write(output_json)
        print(f"Saved to {args.outfile}", file=sys.stderr)
    else:
        print(output_json)
