"""
infovision.py â€” Infovision / Crowley Activity Report timesheet extractor.

Filename convention:
  "Activity Report For-<Name>(<Code>)_<Month>_<Year>.xlsx"
  e.g. "Activity Report For-Sachin M S(C00682)_April_2026.xlsx"
  â†’ employee_name = "Sachin M S", client_employee_code = "C00682", month=April, year=2026

Excel structure (sheet "Activity Report"):
  Date | Category | CostCenter | Project | Service | Description | WorkMode | Time
  - Only WORKED days are listed. Missing weekdays = PL.
  - Saturdays and Sundays = WO.
  - Holidays come from holidays_date.py.

Legend (client â†’ Qzone):
  08:00 on weekday  â†’ "8"     (full working day)
  04:00 on weekday  â†’ "PL+4"  (half day)
  Weekday missing   â†’ "PL"
  Holiday date      â†’ "H"
  Sat / Sun         â†’ "WO"
  Comp off (in Description) â†’ "CO"

Public API:
    extract_from_bytes(file_bytes, filename, client_name) -> dict
    extract_from_path(file_path, client_name)             -> dict
"""

import calendar
import json
import logging
import os
import re
import tempfile
from datetime import datetime
from pathlib import Path

import boto3
import openpyxl
from botocore.config import Config

from constants import CONFIDENCE_INSTRUCTION
from holidays_date import get_employee_holidays
from schema import OUTPUT_SCHEMA
from prompt_loader import get_prompt

logger = logging.getLogger(__name__)

AWS_REGION = "us-east-1"
MODEL_ID   = "us.anthropic.claude-sonnet-4-6"



# â”€â”€ Prompt â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€



def _build_system_prompt() -> str:
    return get_prompt("infovision", schema=json.dumps(OUTPUT_SCHEMA, indent=2))


# â”€â”€ Filename parser (LLM-based) â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def _llm_extract_name(filename: str) -> str:
    """Use LLM to extract only the employee name from any filename format."""
    stem = Path(filename).stem
    prompt = (
        f"Extract ONLY the employee's full name from this timesheet filename.\n"
        f'Filename: "{stem}"\n\n'
        f"Reply with ONLY the name â€” no explanation, no punctuation, no extra words.\n"
        f"Example: if filename is 'Activity Report For-Sachin M S(C00682)_April_2026', reply: Sachin M S"
    )
    try:
        client = boto3.client(
            "bedrock-runtime",
            region_name=AWS_REGION,
            config=Config(read_timeout=60, connect_timeout=10, retries={"max_attempts": 1}),
        )
        resp = client.converse(
            modelId=MODEL_ID,
            messages=[{"role": "user", "content": [{"text": prompt}]}],
            inferenceConfig={"maxTokens": 32, "temperature": 0},
        )
        name = resp["output"]["message"]["content"][0]["text"].strip()
        print(f"[INFOVISION] Employee name from LLM: '{name}'")
        return name
    except Exception as e:
        print(f"[INFOVISION] LLM name extraction failed ({e}) â€” falling back to regex")
        return ""


def parse_filename(filename: str) -> tuple[str, str]:
    """Extract employee_name (via LLM) and client_employee_code from filename."""
    stem = Path(filename).stem

    employee_name = _llm_extract_name(filename)
    if not employee_name:
        m = re.search(r"For-([^(]+)\(", stem, re.IGNORECASE)
        employee_name = m.group(1).strip() if m else ""

    m = re.search(r"\(([^)]+)\)", stem)
    client_employee_code = m.group(1).strip() if m else ""

    return employee_name, client_employee_code


# â”€â”€ Excel reader â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def read_sheet_rows(filepath: str) -> list[dict]:
    """Return worked-day rows from the Activity Report sheet."""
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb["Activity Report"] if "Activity Report" in wb.sheetnames else wb.active

    headers = {}
    for cell in ws[1]:
        if cell.value:
            headers[str(cell.value).strip().lower()] = cell.column

    col_date = headers.get("date")
    col_desc = headers.get("description")
    col_time = headers.get("time")
    col_wm   = headers.get("workmode")

    rows = []
    for row in ws.iter_rows(min_row=2, values_only=False):
        raw_date = row[col_date - 1].value if col_date else None
        if not raw_date or str(raw_date).strip() == "":
            continue

        row_text = " ".join(str(c.value) for c in row if c.value is not None)
        if "total time" in row_text.lower():
            continue

        if isinstance(raw_date, str):
            try:
                date_obj = datetime.strptime(raw_date.strip(), "%d/%m/%Y").date()
            except ValueError:
                continue
        elif hasattr(raw_date, "date"):
            date_obj = raw_date.date()
        else:
            continue

        rows.append({
            "date":        date_obj.strftime("%Y-%m-%d"),
            "work_mode":   str(row[col_wm   - 1].value or "") if col_wm   else "",
            "description": str(row[col_desc - 1].value or "") if col_desc else "",
            "time":        str(row[col_time - 1].value or "") if col_time else "",
        })

    wb.close()
    if not rows:
        raise ValueError("No dated rows found in the Activity Report sheet.")
    return rows


# â”€â”€ Build message â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def build_user_message(
    employee_name: str,
    client_employee_code: str,
    rows: list[dict],
    holidays: list[str],
) -> str:
    holiday_text = ", ".join(holidays) if holidays else "None"

    lines = [
        f"Employee Name        : {employee_name}",
        f"Client Employee Code : {client_employee_code}",
        f"Holiday Dates        : {holiday_text}",
        "",
        "Worked days from Activity Report:",
        "Date       | WorkMode           | Time  | Description",
    ]
    for r in rows:
        lines.append(f"{r['date']} | {r['work_mode']} | {r['time']} | {r['description']}")

    msg = "\n".join(lines)

    print("\n" + "=" * 60)
    print("[INFOVISION] Data sent to LLM:")
    print("=" * 60)
    print(msg)
    print("=" * 60 + "\n")

    return msg


# â”€â”€ Bedrock call â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def call_claude_bedrock(user_message: str) -> str:
    client = boto3.client(
        "bedrock-runtime",
        region_name=AWS_REGION,
        config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
    )
    response = client.converse(
        modelId=MODEL_ID,
        system=[{"text": _build_system_prompt() + "\n\n" + CONFIDENCE_INSTRUCTION}],
        messages=[{"role": "user", "content": [{"text": user_message}]}],
        inferenceConfig={"maxTokens": 8192, "temperature": 0},
    )
    return "".join(b.get("text", "") for b in response["output"]["message"]["content"])


def extract_json(text: str) -> dict:
    cleaned = re.sub(r"^```(?:json)?\s*|\s*```$", "", text.strip(), flags=re.MULTILINE)
    start = cleaned.find("{")
    if start == -1:
        raise ValueError("No JSON object found in model response")
    decoder = json.JSONDecoder()
    obj, _  = decoder.raw_decode(cleaned, start)
    return obj

# â”€â”€ Save output â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def _save_to_claude_outputs(result: dict, filename: str) -> str:
    out_dir  = Path("claude_outputs")
    out_dir.mkdir(exist_ok=True)
    ts       = datetime.now().strftime("%Y%m%d_%H%M%S")
    stem     = Path(filename).stem.replace(" ", "_")
    out_path = out_dir / f"infovision_{stem}_{ts}.json"
    out_path.write_text(json.dumps(result, indent=2), encoding="utf-8")
    print(f"[INFOVISION] Saved â†’ {out_path}")
    return str(out_path)


# â”€â”€ Core â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def parse_timesheet_with_llm(filepath: str, original_filename: str = "") -> dict:
    fname = original_filename or os.path.basename(filepath)
    employee_name, client_employee_code = parse_filename(fname)

    print(f"[INFOVISION] Employee: {employee_name} ({client_employee_code})")

    holidays: list[str] = []
    try:
        raw  = get_employee_holidays([employee_name], "infovision")
        info = raw.get(employee_name, {})
        holidays = info.get("holidays") or []
        print(f"[INFOVISION] Holidays: {holidays or 'None'}")
    except Exception as e:
        print(f"[INFOVISION] Holiday lookup failed: {e} â€” continuing without holidays")

    rows         = read_sheet_rows(filepath)
    user_message = build_user_message(employee_name, client_employee_code, rows, holidays)
    raw_response = call_claude_bedrock(user_message)

    result = extract_json(raw_response)
    return result


# â”€â”€ Public entry points â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def extract_from_path(file_path: str, client_name: str = "") -> dict:
    result = parse_timesheet_with_llm(file_path)
    _save_to_claude_outputs(result, os.path.basename(file_path))
    return result


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str = "infovision") -> dict:
    ext      = os.path.splitext(filename)[1].lower() or ".xlsx"
    tmp_path = os.path.join(tempfile.gettempdir(), f"{os.urandom(8).hex()}_{filename}")
    with open(tmp_path, "wb") as f:
        f.write(file_bytes)
    try:
        result = parse_timesheet_with_llm(tmp_path, filename)
        _save_to_claude_outputs(result, filename)
        return result
    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass


# â”€â”€ CLI â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

if __name__ == "__main__":
    import sys
    import argparse
    logging.basicConfig(level=logging.INFO, format="%(levelname)s | %(message)s")

    ap = argparse.ArgumentParser(description="Infovision Activity Report extractor")
    ap.add_argument("xlsx_path")
    args = ap.parse_args()

    result = extract_from_path(args.xlsx_path)
    print(json.dumps(result, indent=2, ensure_ascii=False))


def extract_from_multi_bytes(files: list, client_name: str = "infovision") -> list:
    """Process each attachment separately and return combined results."""
    all_results = []
    for file_bytes, filename in files:
        result = extract_from_bytes(file_bytes, filename, client_name)
        if isinstance(result, list):
            all_results.extend(result)
        else:
            all_results.append(result)
    return all_results
