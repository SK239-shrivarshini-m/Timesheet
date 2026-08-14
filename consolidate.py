"""
consolidate.py — Quesscorp consolidated multi-employee attendance Excel extractor.

Flow:
  1. Load workbook, find header row, serialise each employee row as
     "ColumnHeader: Value | ..." text.
  2. Send rows in batches to Bedrock Claude (parallel) using the
     'consolidate' prompt from prompts.yaml + OUTPUT_SCHEMA.
  3. Return a list of daily_payload / ATTRIBUTE_N records.

Entry points
------------
extract_from_bytes(file_bytes, filename, client_name)   <- called by email_processor
extract_from_path(file_path, client_name)               <- CLI / direct use
extract_from_multi_bytes(files, client_name)            <- multiple attachments
"""

import json
import logging
import os
import random
import tempfile
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime

import boto3
import openpyxl
from botocore.config import Config

from constants import CONFIDENCE_INSTRUCTION
from prompt_loader import get_prompt
from schema import OUTPUT_SCHEMA

logger = logging.getLogger(__name__)

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "us-east-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL",  "us.anthropic.claude-sonnet-4-6")
MAX_RETRIES    = 3
BATCH_SIZE     = 3

_bedrock_client = boto3.client(
    "bedrock-runtime",
    region_name=BEDROCK_REGION,
    config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
)


# ── Step 1: Excel → structured text ──────────────────────────────────────────

def _excel_to_structured_text(file_path: str) -> str:
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.active

    header_row_idx = None
    header = None
    for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True), start=1):
        if len([v for v in row if v is not None and str(v).strip()]) >= 3:
            header_row_idx = row_idx
            header = row
            break

    if header is None:
        wb.close()
        raise ValueError("No header row found in the sheet")

    col_headers = []
    for v in header:
        if isinstance(v, datetime):
            col_headers.append(f"{v.month}/{v.day}/{str(v.year)[2:]}")
        elif v is not None:
            col_headers.append(str(v).strip())
        else:
            col_headers.append("")

    rows = []
    for row in ws.iter_rows(min_row=header_row_idx + 1, max_row=ws.max_row, values_only=True):
        if not any(v is not None and str(v).strip() for v in row):
            continue
        pairs = []
        for col_name, val in zip(col_headers, row):
            if not col_name or val is None:
                continue
            val_str = str(val).strip().splitlines()[0].strip()
            if val_str:
                pairs.append(f"{col_name}: {val_str}")
        if pairs:
            rows.append(" | ".join(pairs))

    wb.close()
    structured_text = "\n".join(rows)
    logger.info("Structured text: %d chars, %d row(s)", len(structured_text), len(rows))
    return structured_text


# ── Step 2: call Bedrock ──────────────────────────────────────────────────────

def _call_bedrock(batch_text: str) -> list:
    prompt = get_prompt("consolidate", schema=json.dumps(OUTPUT_SCHEMA, indent=2))
    full_prompt = (
        f"{prompt}\n\n"
        f"=== ATTENDANCE DATA ===\n{batch_text}\n\n"
        f"{CONFIDENCE_INSTRUCTION}"
    )

    last_exc = None
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            response = _bedrock_client.converse(
                modelId=BEDROCK_MODEL,
                messages=[{"role": "user", "content": [{"text": full_prompt}]}],
                inferenceConfig={"maxTokens": 32000},
            )
            raw = response["output"]["message"]["content"][0]["text"].strip()
            stop_reason = response.get("stopReason", "")
            logger.info("[BEDROCK] attempt=%d stop_reason=%s chars=%d", attempt, stop_reason, len(raw))

            if not raw:
                raise ValueError("Bedrock returned empty text")

            if "```json" in raw:
                raw = raw.split("```json")[1].split("```")[0].strip()
            elif "```" in raw:
                raw = raw.split("```")[1].split("```")[0].strip()

            start = next((i for i, c in enumerate(raw) if c in ("[", "{")), -1)
            if start == -1:
                raise ValueError(f"No JSON found. First 300 chars: {raw[:300]!r}")
            raw = raw[start:]
            last_bracket = max(raw.rfind("]"), raw.rfind("}"))
            if last_bracket != -1:
                raw = raw[:last_bracket + 1]

            records = json.loads(raw)
            if not isinstance(records, list):
                records = [records]
            logger.info("[BEDROCK] Parsed %d record(s)", len(records))
            return records

        except (ValueError, json.JSONDecodeError) as exc:
            last_exc = exc
            if attempt < MAX_RETRIES:
                wait = (2 ** attempt) + random.uniform(0, 1)
                logger.warning("[BEDROCK] attempt %d failed (%s) — retrying in %.1fs", attempt, exc, wait)
                time.sleep(wait)

    raise last_exc


# ── Public entry points ───────────────────────────────────────────────────────

def extract_from_path(file_path: str, client_name: str = "") -> list:
    structured_text = _excel_to_structured_text(file_path)
    if not structured_text.strip():
        raise ValueError("No data extracted from Excel file")

    all_rows = [r for r in structured_text.splitlines() if r.strip()]
    batches  = [all_rows[i:i + BATCH_SIZE] for i in range(0, len(all_rows), BATCH_SIZE)]
    logger.info("Splitting %d employees into %d batch(es) of ≤%d", len(all_rows), len(batches), BATCH_SIZE)

    def _process_batch(batch_rows: list, batch_idx: int) -> list:
        result = _call_bedrock("\n".join(batch_rows))
        logger.info("Batch %d done — %d record(s)", batch_idx, len(result))
        return result

    ordered = [None] * len(batches)
    with ThreadPoolExecutor(max_workers=len(batches)) as pool:
        futures = {pool.submit(_process_batch, batch, i): i for i, batch in enumerate(batches)}
        for future in as_completed(futures):
            ordered[futures[future]] = future.result()

    records = []
    for batch_result in ordered:
        records.extend(batch_result)

    for rec in records:
        rec.setdefault("employee_code", "")
        rec.setdefault("DOJ", "")

    logger.info("extract_from_path done — %d record(s)", len(records))
    return records


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str = "") -> list:
    ext = os.path.splitext(filename)[1].lower()
    if ext not in (".xlsx", ".xls"):
        raise ValueError(f"Unsupported file type '{ext}' — expected .xlsx or .xls")

    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name

    try:
        records = extract_from_path(tmp_path, client_name)

        try:
            out_dir  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "claude_outputs")
            os.makedirs(out_dir, exist_ok=True)
            ts       = datetime.now().strftime("%Y%m%d_%H%M%S")
            out_path = os.path.join(out_dir, f"consolidated_{ts}.json")
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(records, f, indent=2, ensure_ascii=False)
            logger.info("Output saved → %s", out_path)
        except Exception as e:
            logger.warning("Could not save output: %s", e)

        return records
    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass


def extract_from_multi_bytes(files: list, client_name: str = "") -> list:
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
    import sys
    logging.basicConfig(level=logging.INFO)
    file_path = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
        os.path.dirname(__file__), "Attendance - QuessCorp - May '26.xlsx"
    )
    results = extract_from_path(file_path)
    output_path = os.path.splitext(file_path)[0] + "_output.json"
    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(results, f, indent=2, ensure_ascii=False)
    logger.info("Saved %d records → %s", len(results), output_path)
    print(json.dumps(results, indent=2, ensure_ascii=False))
