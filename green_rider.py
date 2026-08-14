"""
green_rider.py — GreenRider consolidated timesheet extractor.

Excel structure:
  - "Total Resources" sheet  : employee master (Code, Name, DOJ, Status)
  - "LOP & OT-[Month][YY]"  : one row per employee with:
        LOP dates (text like "23rd, 24th & 25th June")
        OT dates  (text like "6, 7, 13, 20 & 27 June")
        Pay days count, LWD (if resigned this month)

Entry points
------------
extract_from_bytes(file_bytes, filename, client_name)   <- called by email_processor
extract_from_path(file_path, client_name)               <- CLI / direct use
extract_from_multi_bytes(files, client_name)            <- multiple attachments
"""

import json
import logging
import os
import re
import tempfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime
from pathlib import Path

import boto3
import openpyxl
from botocore.config import Config

from constants import CONFIDENCE_INSTRUCTION
from holidays_date import get_employee_holidays
from employee_stramper import stamp_employee_fields
from prompt_loader import get_prompt
from schema import OUTPUT_SCHEMA

logger = logging.getLogger(__name__)

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "us-east-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL",  "us.anthropic.claude-sonnet-4-6")

# ── Month helpers ──────────────────────────────────────────────────────────────

MONTH_NAMES = {
    1: "January",  2: "February", 3: "March",    4: "April",
    5: "May",      6: "June",     7: "July",      8: "August",
    9: "September",10: "October", 11: "November", 12: "December",
}


def _prev_month(ref: date):
    if ref.month == 1:
        return ref.year - 1, 12
    return ref.year, ref.month - 1


# ── Excel reading ──────────────────────────────────────────────────────────────

def _find_target_sheet(wb, year: int, month: int) -> str:
    """Ask the LLM to pick the correct sheet name for the target month."""
    available = wb.sheetnames
    month_label = f"{MONTH_NAMES[month]} {year}"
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
    logger.info("[GREENRIDER] LLM chose sheet: '%s' for %s", chosen, month_label)

    if chosen not in available:
        raise ValueError(
            f"LLM returned sheet '{chosen}' which is not in available sheets: {available}"
        )
    return chosen


def _fmt_cell(v) -> str:
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    s = str(v).strip()
    return s if s.lower() not in ("none", "nan") else ""


def _read_monthly_employees(ws) -> list:
    rows = list(ws.iter_rows(values_only=True))

    header_idx = None
    for i, row in enumerate(rows[:6]):
        if any("employee code" in str(v or "").strip().lower() for v in row):
            header_idx = i
            break
    if header_idx is None:
        return []

    header = [str(v or "").strip() for v in rows[header_idx]]

    col = {}
    for i, h in enumerate(header):
        h_l = h.lower()
        if "employee code"  in h_l: col.setdefault("code",      i)
        if "employee name"  in h_l: col.setdefault("name",      i)
        if "doj"            in h_l: col.setdefault("doj",       i)
        if "lop days"       in h_l: col.setdefault("lop_days",  i)
        if "lop dates"      in h_l: col.setdefault("lop_dates", i)
        if "lwd"            in h_l: col.setdefault("lwd",       i)
        if "ot dates" in h_l or "ot date" in h_l:
            col.setdefault("ot_dates", i)
        if "pay days" in h_l:
            col.setdefault("pay_days", i)
        if re.search(r"\b(january|february|march|april|may|june|july|august|september|october|november|december)\s+days\b", h_l):
            col.setdefault("pay_days", i)

    def get(row, key):
        idx = col.get(key)
        if idx is None or idx >= len(row):
            return None
        return row[idx]

    employees = []
    for row in rows[header_idx + 1:]:
        if all(v is None for v in row):
            continue
        code = _fmt_cell(get(row, "code"))
        if not code or not re.match(r"GRTP\d+", code):
            continue
        employees.append({
            "emp_code":  code,
            "emp_name":  _fmt_cell(get(row, "name")),
            "doj":       _fmt_cell(get(row, "doj")),
            "lop_days":  _fmt_cell(get(row, "lop_days")),
            "lop_dates": _fmt_cell(get(row, "lop_dates")),
            "pay_days":  _fmt_cell(get(row, "pay_days")),
            "lwd":       _fmt_cell(get(row, "lwd")),
            "ot_dates":  _fmt_cell(get(row, "ot_dates")),
        })
    return employees


def _build_emp_text(emp: dict, year: int, month: int, holidays: list) -> str:
    holiday_text = ", ".join(holidays) if holidays else "None"
    month_name   = MONTH_NAMES[month]
    lines = [
        f"Employee Code : {emp['emp_code']}",
        f"Employee Name : {emp['emp_name']}",
        f"DOJ           : {emp['doj'] or 'unknown'}",
        f"Month         : {month_name} {year}",
        f"Pay Days      : {emp['pay_days'] or 'unknown'}",
        f"LOP Days      : {emp['lop_days'] or '0'}",
        f"LOP Dates     : {emp['lop_dates'] or 'None'}",
        f"OT Dates      : {emp['ot_dates'] or 'None'}",
        f"LWD           : {emp['lwd'] or 'None'}",
        "",
        f"Holiday Dates for {month_name} {year}: {holiday_text}",
    ]
    return "\n".join(lines)


# ── Bedrock call ───────────────────────────────────────────────────────────────

_bedrock = boto3.client(
    "bedrock-runtime",
    region_name=BEDROCK_REGION,
    config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
)


def _call_bedrock_one(emp_text: str) -> dict:
    prompt = get_prompt("green_rider", schema=json.dumps(OUTPUT_SCHEMA, indent=2))
    full_prompt = f"{prompt}\n\n=== EMPLOYEE DATA ===\n{emp_text}\n\n{CONFIDENCE_INSTRUCTION}"

    print("\n" + "=" * 60)
    print("[GREENRIDER] Data sent to LLM:")
    print("=" * 60)
    print(emp_text)
    print("=" * 60 + "\n")

    last_err = None
    for attempt in range(1, 4):
        try:
            resp = _bedrock.converse(
                modelId=BEDROCK_MODEL,
                messages=[{"role": "user", "content": [{"text": full_prompt}]}],
                inferenceConfig={"maxTokens": 8192},
            )
            raw = resp["output"]["message"]["content"][0]["text"]
            break
        except Exception as e:
            import time
            last_err = e
            logger.warning("Bedrock attempt %d failed: %s — retry in %ds", attempt, e, attempt * 10)
            time.sleep(attempt * 10)
    else:
        raise RuntimeError(f"Bedrock failed after 3 attempts: {last_err}") from last_err

    if "```json" in raw:
        raw = raw.split("```json")[1].split("```")[0].strip()
    elif "```" in raw:
        raw = raw.split("```")[1].split("```")[0].strip()

    m = re.search(r"\{.*\}", raw, re.DOTALL)
    if m:
        raw = m.group(0)

    raw = re.sub(r",\s*([\}\]])", r"\1", raw)
    raw = re.sub(r'"\s+}', '"}', raw)

    try:
        return json.loads(raw)
    except json.JSONDecodeError as e:
        logger.error("JSON parse failed: %s\nRaw (first 500): %s", e, raw[:500])
        raise RuntimeError(f"Model returned invalid JSON: {e}") from e


# ── Save output ────────────────────────────────────────────────────────────────

def _save_output(records: list, filename: str) -> None:
    try:
        out_dir  = Path(os.path.dirname(os.path.abspath(__file__))) / "claude_outputs"
        out_dir.mkdir(exist_ok=True)
        ts       = datetime.now().strftime("%Y%m%d_%H%M%S")
        stem     = Path(filename).stem.replace(" ", "_")
        out_path = out_dir / f"greenrider_{stem}_{ts}.json"
        out_path.write_text(json.dumps(records, indent=2), encoding="utf-8")
        logger.info("[GREENRIDER] Saved %d record(s) → %s", len(records), out_path)
    except Exception as e:
        logger.warning("[GREENRIDER] Could not save output: %s", e)


# ── Core processing ────────────────────────────────────────────────────────────

def _process_xlsx(xlsx_path: str, client_name: str = "greenrider") -> list:
    wb   = openpyxl.load_workbook(xlsx_path, data_only=True)
    year, month = _prev_month(date.today())

    sheet_name = _find_target_sheet(wb, year, month)
    logger.info("[GREENRIDER] Using sheet: %s", sheet_name)

    employees = _read_monthly_employees(wb[sheet_name])
    wb.close()

    logger.info("[GREENRIDER] Found %d employee(s) — processing in parallel", len(employees))

    emp_names    = [e["emp_name"] for e in employees if e.get("emp_name")]
    holiday_info = get_employee_holidays(emp_names, client_name, year, month)

    results = [None] * len(employees)

    def process_one(idx_emp):
        idx, emp = idx_emp
        try:
            holidays = holiday_info.get(emp["emp_name"], {}).get("holidays", [])
            emp_text = _build_emp_text(emp, year, month, holidays)
            rec      = _call_bedrock_one(emp_text)
            rec["employee_code"] = ""
            rec["DOJ"]           = ""
            rec = stamp_employee_fields(rec, client_name=client_name)
            return idx, rec
        except Exception as e:
            logger.error("[GREENRIDER] Failed for %s: %s", emp.get("emp_code"), e)
            return idx, None

    with ThreadPoolExecutor(max_workers=min(len(employees), 10)) as executor:
        futures = {executor.submit(process_one, (i, e)): i for i, e in enumerate(employees)}
        for future in as_completed(futures):
            idx, rec = future.result()
            if rec is not None:
                results[idx] = rec

    return [r for r in results if r is not None]


# ── Public entry points ────────────────────────────────────────────────────────

def extract_from_path(file_path: str, client_name: str = "greenrider") -> list:
    ext = os.path.splitext(file_path)[1].lower()
    if ext not in (".xlsx", ".xls"):
        raise ValueError(f"GreenRider extractor supports .xlsx/.xls only, got '{ext}'")
    results = _process_xlsx(file_path, client_name)
    _save_output(results, os.path.basename(file_path))
    return results


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str = "greenrider") -> list:
    ext = os.path.splitext(filename)[1].lower()
    if ext not in (".xlsx", ".xls"):
        raise ValueError(f"GreenRider extractor supports .xlsx/.xls only, got '{ext}'")

    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name
    try:
        results = _process_xlsx(tmp_path, client_name)
        _save_output(results, filename)
        return results
    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass


def extract_from_multi_bytes(files: list, client_name: str = "greenrider") -> list:
    all_results = []
    for file_bytes, filename in files:
        result = extract_from_bytes(file_bytes, filename, client_name)
        if isinstance(result, list):
            all_results.extend(result)
        else:
            all_results.append(result)
    return all_results


# ── CLI ────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import sys
    import argparse
    logging.basicConfig(level=logging.INFO, format="%(levelname)s | %(message)s")

    ap = argparse.ArgumentParser(description="GreenRider timesheet extractor")
    ap.add_argument("xlsx_path")
    ap.add_argument("--emp-code", default=None, help="Filter output to one employee")
    args = ap.parse_args()

    records = extract_from_path(args.xlsx_path)
    if args.emp_code:
        records = [r for r in records if r.get("client_employee_code") == args.emp_code]
    print(json.dumps(records, indent=2, ensure_ascii=False))
