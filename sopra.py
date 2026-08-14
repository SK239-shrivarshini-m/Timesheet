"""
sopra.py — Sopra Steria timesheet extractor.

Input: email body (plain text or HTML) stored as a string.
The email contains a table with columns:
    Name of Employee | Emp.Code | Total Leaves Taken

Pipeline:
  1. LLM call (sopra_extract prompt) → employee list + month info.
  2. For each employee call holidays_date.get_employee_holidays().
  3. LLM call per employee (sopra_attendance prompt + OUTPUT_SCHEMA)
     → daily_payload / ATTRIBUTE_N attendance JSON.
  4. Save to claude_outputs/.

Entry points
------------
extract_from_email_body(email_body, filename, client_name)  -> list[dict]
extract_from_bytes(file_bytes, filename, client_name)       -> list[dict]
extract_from_multi_bytes(files, client_name)                -> list[dict]
"""

import json
import logging
import os
import re
from datetime import datetime
from pathlib import Path

import boto3
from botocore.config import Config

from constants import CONFIDENCE_INSTRUCTION
from holidays_date import get_employee_holidays
from prompt_loader import get_prompt
from schema import OUTPUT_SCHEMA

logger = logging.getLogger(__name__)

BEDROCK_REGION = os.environ.get("BEDROCK_REGION")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL")

_bedrock = boto3.client(
    "bedrock-runtime",
    region_name=BEDROCK_REGION,
    config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
)


# ── JSON helpers ──────────────────────────────────────────────────────────────

def _parse_json(raw: str) -> dict:
    if "```json" in raw:
        raw = raw.split("```json")[1].split("```")[0].strip()
    elif "```" in raw:
        raw = raw.split("```")[1].split("```")[0].strip()
    m = re.search(r"\{.*\}", raw, re.DOTALL)
    if m:
        raw = m.group(0)
    return json.loads(raw)


# ── Step 1: extract employee list from email body ─────────────────────────────

def _extract_employees_from_email(email_body: str) -> dict:
    system_prompt = get_prompt("sopra_extract")
    resp = _bedrock.converse(
        modelId=BEDROCK_MODEL,
        system=[{"text": system_prompt}],
        messages=[{"role": "user", "content": [{"text": email_body}]}],
        inferenceConfig={"maxTokens": 1024, "temperature": 0},
    )
    raw = resp["output"]["message"]["content"][0]["text"].strip()
    logger.info("[SOPRA] Step 1 raw: %s", raw[:300])
    return _parse_json(raw)


# ── Step 2: per-employee attendance extraction ────────────────────────────────

def _build_employee_message(
    emp: dict,
    attendance_month: str,
    attendance_month_name: str,
    attendance_year: str,
    holidays: list,
    email_body: str,
) -> str:
    holiday_text = "\n".join(f"  - {d}" for d in holidays) if holidays else "  None"
    lines = [
        f"Employee Name    : {emp['employee_name']}",
        f"Emp Code         : {emp['emp_code']}",
        f"Attendance Month : {attendance_month_name} {attendance_year}",
        f"Leave Info       : {emp['leave_info']}",
        "",
        "HOLIDAY CALENDAR (all holidays for this employee's state):",
        holiday_text,
        "",
        "Original email body for reference:",
        email_body,
    ]
    msg = "\n".join(lines)
    print(f"\n[SOPRA] Data sent to LLM for: {emp['employee_name']}")
    print("=" * 60)
    print(msg)
    print("=" * 60 + "\n")
    return msg


def _call_bedrock_attendance(user_message: str) -> dict:
    system_prompt = (
        get_prompt("sopra_attendance", schema=json.dumps(OUTPUT_SCHEMA, indent=2))
        + "\n\n" + CONFIDENCE_INSTRUCTION
    )
    resp = _bedrock.converse(
        modelId=BEDROCK_MODEL,
        system=[{"text": system_prompt}],
        messages=[{"role": "user", "content": [{"text": user_message}]}],
        inferenceConfig={"maxTokens": 8192, "temperature": 0},
    )
    raw = "".join(b.get("text", "") for b in resp["output"]["message"]["content"])
    return _parse_json(raw)


# ── Save output ───────────────────────────────────────────────────────────────

def _save_output(records: list, filename: str) -> None:
    try:
        out_dir  = Path(os.path.dirname(os.path.abspath(__file__))) / "claude_outputs"
        out_dir.mkdir(exist_ok=True)
        ts       = datetime.now().strftime("%Y%m%d_%H%M%S")
        stem     = Path(filename).stem.replace(" ", "_")
        out_path = out_dir / f"sopra_{stem}_{ts}.json"
        out_path.write_text(json.dumps(records, indent=2), encoding="utf-8")
        print(f"[SOPRA] Saved → {out_path}")
    except Exception as e:
        print(f"[SOPRA] Could not save output: {e}")


# ── Core pipeline ─────────────────────────────────────────────────────────────

def _run_pipeline(email_body: str, filename: str, client_name: str) -> list:
    print("[SOPRA] Step 1: Extracting employees from email body...")
    meta = _extract_employees_from_email(email_body)

    attendance_month      = meta.get("attendance_month", "")
    attendance_month_name = meta.get("attendance_month_name", "")
    attendance_year       = meta.get("attendance_year", "")
    employees             = meta.get("employees", [])

    print(f"[SOPRA] Month: {attendance_month_name} {attendance_year} | "
          f"Employees: {[e['employee_name'] for e in employees]}")

    if not employees:
        raise ValueError("No employees found in email body.")

    emp_names    = [e["employee_name"] for e in employees]
    holiday_data = {}
    try:
        holiday_data = get_employee_holidays(emp_names, client_name)
        print(f"[SOPRA] Holiday data fetched for {len(holiday_data)} employee(s)")
    except Exception as e:
        print(f"[SOPRA] Holiday lookup failed: {e} — continuing without holidays")

    results = []
    for emp in employees:
        name     = emp["employee_name"]
        holidays = holiday_data.get(name, {}).get("holidays") or []
        print(f"[SOPRA] Processing: {name} | holidays: {len(holidays)}")

        try:
            user_msg = _build_employee_message(
                emp, attendance_month, attendance_month_name,
                attendance_year, holidays, email_body,
            )
            record = _call_bedrock_attendance(user_msg)
            record["employee_code"] = ""
            record["DOJ"]           = ""
            results.append(record)
            print(f"[SOPRA] Done: {name}")
        except Exception as e:
            logger.error("[SOPRA] Failed for %s: %s", name, e)
            results.append({
                "employee_name":        name,
                "client_employee_code": emp.get("emp_code", ""),
                "error":                str(e),
            })

    return results


# ── Public entry points ───────────────────────────────────────────────────────

def extract_from_email_body(
    email_body: str,
    filename: str = "sopra_email",
    client_name: str = "sopra",
) -> list:
    results = _run_pipeline(email_body, filename, client_name)
    _save_output(results, filename)
    return results


def extract_from_bytes(
    file_bytes: bytes,
    filename: str,
    client_name: str = "sopra",
) -> list:
    email_body = file_bytes.decode("utf-8", errors="replace")
    results    = _run_pipeline(email_body, filename, client_name)
    _save_output(results, filename)
    return results


def extract_from_multi_bytes(files: list, client_name: str = "sopra") -> list:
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
    logging.basicConfig(level=logging.INFO, format="%(levelname)s | %(message)s")

    if len(sys.argv) < 2:
        print("Usage: python sopra.py <email_body.txt>")
        sys.exit(1)

    with open(sys.argv[1], encoding="utf-8") as f:
        body = f.read()

    output = extract_from_email_body(body, filename=sys.argv[1])
    print(json.dumps(output, indent=2, ensure_ascii=False))
