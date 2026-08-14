"""
Havells.py — Havells attendance extractor (.xls Monthly_DetailedReport format).

Approach:
  1. Parse the .xls in Python (xlrd) — no openpyxl conversion needed for reading.
  2. Extract employee blocks structurally: each block is exactly 13 rows starting
     at a row whose col-1 value is "Employee Code:-".
  3. From each block take only the 4 rows that matter:
       rel-0  Employee Code / Name header
       rel-1  Days row  (dates like "25-May")
       rel-2  Weekday row (like "25-Mon")
       rel-12 Status row (P / WO / Leave / P/A / A / OD / Left)
  4. Build a compact per-employee text string and call Bedrock in parallel
     (one call per employee) — fast and isolated.
"""

import io
import json
import logging
import os
import random
import re
import tempfile
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime

import boto3
import xlrd
from botocore.config import Config

from constants import CONFIDENCE_INSTRUCTION
from prompt_loader import get_prompt
from schema import OUTPUT_SCHEMA

logger = logging.getLogger(__name__)

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "ap-south-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL", "arn:aws:bedrock:ap-south-1:019398996451:application-inference-profile/03i5rpyxhzwt")
MAX_RETRIES    = 3
SHEET_NAME     = "Monthly_DetailedReport"

_bedrock_client = boto3.client(
    "bedrock-runtime",
    region_name=BEDROCK_REGION,
    config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
)


# ── Step 1: Parse .xls into employee blocks ───────────────────────────────────

def _parse_xls_bytes(file_bytes: bytes) -> tuple[str, list[dict]]:
    """
    Returns (period_str, employees) where each employee dict has:
      emp_id, emp_name, dates (list of "DD-Mon"), weekdays, statuses (parallel lists)
    """
    xls_wb = xlrd.open_workbook(file_contents=file_bytes)
    ws     = xls_wb.sheet_by_name(SHEET_NAME)

    period = ""
    for r in range(min(10, ws.nrows)):
        for c in range(ws.ncols):
            val = str(ws.cell_value(r, c)).strip()
            if re.search(r"\d{2}-\w+-\d{4}\s+To\s+\d{2}-\w+-\d{4}", val):
                period = val
                break
        if period:
            break

    employees = []

    for r in range(ws.nrows):
        if ws.cell_value(r, 1) != "Employee Code:-":
            continue

        emp_id   = str(ws.cell_value(r, 10)).strip()
        emp_name = str(ws.cell_value(r, 24)).strip()

        days_row  = ws.row_values(r + 1)
        date_cols = [(c, str(v).strip()) for c, v in enumerate(days_row) if str(v).strip() and str(v).strip() != "Days"]

        wd_row     = ws.row_values(r + 2)
        status_row = ws.row_values(r + 12)

        dates    = []
        weekdays = []
        statuses = []
        for col_idx, date_str in date_cols:
            wd = str(wd_row[col_idx]).strip()
            st = str(status_row[col_idx]).strip()
            dates.append(date_str)
            weekdays.append(wd)
            statuses.append(st)

        employees.append({
            "emp_id":   emp_id,
            "emp_name": emp_name,
            "dates":    dates,
            "weekdays": weekdays,
            "statuses": statuses,
        })
        logger.debug("Parsed employee: %s (%s) — %d dates", emp_name, emp_id, len(dates))

    logger.info("Parsed %d employee(s) from sheet, period=%r", len(employees), period)
    return period, employees


# ── Step 2: Build per-employee prompt text ────────────────────────────────────

def _build_employee_text(period: str, emp: dict) -> str:
    lines = [
        f"Report period : {period}",
        f"Employee ID   : {emp['emp_id']}",
        f"Employee Name : {emp['emp_name']}",
        "",
        "Date       | Weekday | Status",
        "-----------+---------+-------",
    ]
    for d, w, s in zip(emp["dates"], emp["weekdays"], emp["statuses"]):
        lines.append(f"{d:<10} | {w:<7} | {s or '(blank)'}")
    return "\n".join(lines)


# ── Step 3: Bedrock call — one employee at a time ─────────────────────────────

def _call_bedrock_single(emp_text: str) -> dict:
    system_prompt = get_prompt("havells", schema=json.dumps(OUTPUT_SCHEMA, indent=2))

    last_exc = None
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            response = _bedrock_client.converse(
                modelId=BEDROCK_MODEL,
                system=[{"text": system_prompt + "\n\n" + CONFIDENCE_INSTRUCTION}],
                messages=[{"role": "user", "content": [{"text": emp_text}]}],
                inferenceConfig={"maxTokens": 8000, "temperature": 0.2},
            )
            raw         = response["output"]["message"]["content"][0]["text"].strip()
            stop_reason = response.get("stopReason", "")
            logger.debug("Bedrock attempt=%d stop=%s chars=%d", attempt, stop_reason, len(raw))

            if stop_reason == "max_tokens":
                raise ValueError("Response truncated (max_tokens hit)")

            if "```json" in raw:
                raw = raw.split("```json")[1].split("```")[0].strip()
            elif "```" in raw:
                raw = raw.split("```")[1].split("```")[0].strip()

            start = next((i for i, c in enumerate(raw) if c in ("[", "{")), -1)
            if start == -1:
                raise ValueError(f"No JSON in response: {raw[:200]!r}")
            raw = raw[start:]

            record = json.loads(raw)
            if isinstance(record, list):
                record = record[0]
            return record

        except (ValueError, json.JSONDecodeError) as exc:
            last_exc = exc
            if attempt < MAX_RETRIES:
                wait = (2 ** attempt) + random.uniform(0, 1)
                logger.warning("Bedrock attempt %d failed (%s) — retry in %.1fs", attempt, exc, wait)
                time.sleep(wait)

    raise last_exc


# ── Public entry points ───────────────────────────────────────────────────────

def extract_from_bytes(file_bytes: bytes, filename: str,
                       client_name: str = "Havells",
                       attendance_month: str = "",
                       attendance_year: str = "",
                       month_name: str = "") -> list:

    ext = os.path.splitext(filename)[1].lower()
    if ext not in (".xls", ".xlsx"):
        raise ValueError(f"Unsupported file type '{ext}' — expected .xls or .xlsx")

    if ext == ".xlsx":
        import pandas as pd
        buf = io.BytesIO(file_bytes)
        df  = pd.read_excel(buf, sheet_name=SHEET_NAME, header=None)
        tmp = io.BytesIO()
        import xlwt
        _df_to_xls(df, tmp)
        file_bytes = tmp.getvalue()

    period, employees = _parse_xls_bytes(file_bytes)
    if not employees:
        raise ValueError("No employee blocks found in the file")

    logger.info("Processing %d employee(s) in parallel", len(employees))

    def _process(emp: dict, idx: int) -> dict:
        emp_text = _build_employee_text(period, emp)
        record   = _call_bedrock_single(emp_text)
        record.setdefault("save", "No")
        logger.info("Employee %d/%d done: %s", idx + 1, len(employees), emp["emp_name"])
        return record

    records = [None] * len(employees)
    with ThreadPoolExecutor(max_workers=min(len(employees), 8)) as pool:
        futures = {pool.submit(_process, emp, i): i for i, emp in enumerate(employees)}
        for future in as_completed(futures):
            idx = futures[future]
            records[idx] = future.result()

    try:
        out_dir  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "claude_outputs")
        os.makedirs(out_dir, exist_ok=True)
        ts       = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_path = os.path.join(out_dir, f"havells_{ts}.json")
        with open(out_path, "w", encoding="utf-8") as fh:
            json.dump(records, fh, indent=2, ensure_ascii=False)
        logger.info("Output saved → %s", out_path)
    except Exception as e:
        logger.warning("Could not save output: %s", e)

    return records


def extract_from_path(file_path: str) -> list:
    with open(file_path, "rb") as f:
        file_bytes = f.read()
    return extract_from_bytes(file_bytes, os.path.basename(file_path))


def extract_from_multi_bytes(files: list, client_name: str = "Havells") -> list:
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
    import sys
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")

    input_file = sys.argv[1] if len(sys.argv) > 1 else "havells.xls"
    t0      = time.time()
    records = extract_from_path(input_file)
    elapsed = time.time() - t0

    out_path = os.path.splitext(input_file)[0] + "_output.json"
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(records, f, indent=2, ensure_ascii=False)

    print(f"Done - {len(records)} record(s) in {elapsed:.1f}s -> {out_path}")
