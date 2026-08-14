"""
bosch_allowance.py — Robert Bosch two-stage processing.

Stage 1 (timesheet email):
    Extract attendance JSON from timesheet attachment → store in bosch_staging table.
    Do NOT push to Shell API yet.

Stage 2 (allowance email):
    Subject pattern: "BOSCH # ALLOWANCE # <MONTH> <YY>"
    Sender: ravi.santhanam@quesscorp.com
    Extract shift allowance per employee → merge into staged JSON →
    push final records to timesheet_records + shell_daily_log + Shell API.

DB table: bosch_staging
    - id SERIAL
    - client_name TEXT
    - employee_code TEXT
    - employee_name TEXT
    - process_json JSONB
    - month TEXT
    - status TEXT  ('staged' | 'pushed')
    - msg_id TEXT
    - created_at TIMESTAMP
    - updated_at TIMESTAMP
"""

import json
import logging
import os
import re
from datetime import datetime

import boto3
import psycopg2
import psycopg2.extras
from botocore.config import Config

from constants import CONFIDENCE_INSTRUCTION
from prompt_loader import get_prompt
from schema import OUTPUT_SCHEMA

logger = logging.getLogger(__name__)

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "us-east-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL", "us.anthropic.claude-sonnet-4-6")

DB_CONFIG = {
    "host":     os.environ.get("PG_HOST", "localhost"),
    "port":     int(os.environ.get("PG_PORT", "5432")),
    "dbname":   os.environ.get("PG_DB", "timesheet"),
    "user":     os.environ.get("PG_USER", "postgres"),
    "password": os.environ.get("PG_PASSWORD", ""),
    "options":  f"-c search_path={os.environ.get('PG_SCHEMA', 'dev')}",
}


def _conn():
    return psycopg2.connect(**DB_CONFIG)


# ── Table creation ────────────────────────────────────────────────────────────

def create_bosch_staging_table():
    """Create bosch_staging table if it doesn't exist."""
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute("""
                CREATE TABLE IF NOT EXISTS bosch_staging (
                    id                    SERIAL PRIMARY KEY,
                    client_name           TEXT        NOT NULL DEFAULT 'robert bosch',
                    employee_code         TEXT        NOT NULL DEFAULT '',
                    employee_name         TEXT        NOT NULL DEFAULT '',
                    client_employee_code  TEXT        NOT NULL DEFAULT '',
                    process_json          JSONB       NOT NULL,
                    month                 TEXT        NOT NULL DEFAULT '',
                    status                TEXT        NOT NULL DEFAULT 'staged',
                    msg_id                TEXT        DEFAULT NULL,
                    created_at            TIMESTAMP   NOT NULL DEFAULT NOW(),
                    updated_at            TIMESTAMP   NOT NULL DEFAULT NOW()
                )
            """)
            # Add client_employee_code column if table already exists without it
            cur.execute("""
                ALTER TABLE bosch_staging
                ADD COLUMN IF NOT EXISTS client_employee_code TEXT NOT NULL DEFAULT ''
            """)
        conn.commit()
    logger.info("[BOSCH] bosch_staging table ready.")


# ── Stage 1: Store extracted JSON without pushing ─────────────────────────────

def stage_bosch_records(records: list, client_name: str, msg_id: str = ""):
    """Insert extracted timesheet records into bosch_staging (status='staged')."""
    now = datetime.utcnow()
    with _conn() as conn:
        with conn.cursor() as cur:
            for rec in records:
                dp = rec.get("daily_payload", rec)
                employee_code = (dp.get("EmployeeCode") or rec.get("employee_code") or "").strip()
                employee_name = (dp.get("EmployeeName") or rec.get("employee_name") or "").strip()
                month = (dp.get("PayPeriod") or rec.get("attendance_month") or "").strip()
                # client_employee_code is the Bosch-specific EMP ID (e.g. 826749)
                client_employee_code = (dp.get("ClientEmployeeCode") or dp.get("EmpId") or dp.get("EMP ID") or employee_code).strip()

                cur.execute("""
                    INSERT INTO bosch_staging
                        (client_name, employee_code, employee_name, client_employee_code, process_json, month, status, msg_id, created_at, updated_at)
                    VALUES (%s, %s, %s, %s, %s, %s, 'staged', %s, %s, %s)
                """, (
                    client_name,
                    employee_code,
                    employee_name,
                    client_employee_code,
                    json.dumps(rec),
                    month,
                    msg_id or None,
                    now, now,
                ))
        conn.commit()
    logger.info("[BOSCH] Staged %d record(s) in bosch_staging for msg_id=%s", len(records), msg_id[:30] if msg_id else "")


# ── Stage 2: Allowance email processing ──────────────────────────────────────

ALLOWANCE_SUBJECT_PATTERN = re.compile(
    r"BOSCH\s*#\s*ALLOWANCE\s*#\s*(\w+)\s*(\d{2,4})",
    re.IGNORECASE,
)
ALLOWANCE_SENDER = "ravi.santhanam@quesscorp.com"


def is_bosch_allowance_email(subject: str, sender: str) -> bool:
    """Check if this email is the Bosch shift allowance trigger.
    Matches if EITHER:
      - Subject matches pattern 'BOSCH # ALLOWANCE # <MONTH> <YY>'
      - Sender is ravi.santhanam@quesscorp.com and subject mentions 'allowance'
    """
    if ALLOWANCE_SUBJECT_PATTERN.search(subject):
        return True
    if (sender.lower().strip() == ALLOWANCE_SENDER
            and "allowance" in subject.lower()
            and "bosch" in subject.lower()):
        return True
    return False


def _extract_month_from_subject(subject: str, available_months: list = None) -> list:
    """Extract month from subject and return all matching month values from the table."""
    if available_months:
        prompt = (
            f"Given this email subject: \"{subject}\"\n\n"
            f"And these month values stored in the database: {json.dumps(available_months)}\n\n"
            "Which database month values refer to the same month mentioned in the subject?\n"
            "Return ONLY a JSON array of ALL matching values from the list. No explanation."
        )
        client = boto3.client(
            "bedrock-runtime",
            region_name=BEDROCK_REGION,
            config=Config(read_timeout=60, connect_timeout=10, retries={"max_attempts": 2}),
        )
        response = client.converse(
            modelId=BEDROCK_MODEL,
            messages=[{"role": "user", "content": [{"text": prompt}]}],
            inferenceConfig={"maxTokens": 100},
        )
        raw = response["output"]["message"]["content"][0]["text"].strip()
        print(f"[BOSCH] LLM month response: {raw}")

        # Extract JSON array from response
        cleaned = re.sub(r"^```(json)?|```$", "", raw, flags=re.MULTILINE).strip()
        start = cleaned.find("[")
        end = cleaned.rfind("]")
        if start != -1 and end != -1:
            try:
                result = json.loads(cleaned[start:end + 1])
                if isinstance(result, list):
                    return result
            except json.JSONDecodeError:
                pass

        # If parsing failed, try to find any available_month value in the response
        matched = [m for m in available_months if m.lower() in raw.lower()]
        if matched:
            return matched

        # Last fallback: return all available months
        return available_months

    # Fallback: parse "BOSCH # ALLOWANCE # JUNE 26" → "Jun 2026"
    m = ALLOWANCE_SUBJECT_PATTERN.search(subject)
    if m:
        month_name = m.group(1).capitalize()[:3]  # "JUNE" -> "Jun"
        year_part = m.group(2)
        year = f"20{year_part}" if len(year_part) == 2 else year_part
        return [f"{month_name} {year}"]
    return []


def _extract_allowance_from_body(body_content: str) -> list:
    """
    Extract shift allowance data from the email body HTML/text.
    Returns list of dicts: [{"employee_code": "...", "employee_name": "...", "shift_allowance": "..."}]
    """
    return _call_bedrock_allowance(body_content)


def _call_bedrock_allowance(body_text: str) -> list:
    """Ask LLM to extract shift allowance per employee from the email body."""
    prompt = (
        "You are given an email body (HTML or text) containing shift allowance data for Robert Bosch employees.\n"
        "Extract the shift allowance amount for each employee.\n\n"
        "IMPORTANT: If an amount contains multiple values (e.g. 5000+100), return the TOTAL SUM (e.g. 5100).\n\n"
        "Return a JSON array of objects with these fields:\n"
        '- "employee_code": the employee code/ID\n'
        '- "employee_name": the employee name\n'
        '- "shift_allowance": the total shift allowance value as a string (sum all amounts)\n\n'
        "Return ONLY the JSON array, no explanation.\n\n"
        f"Email body:\n{body_text}"
    )

    client = boto3.client(
        "bedrock-runtime",
        region_name=BEDROCK_REGION,
        config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
    )
    response = client.converse(
        modelId=BEDROCK_MODEL,
        messages=[{"role": "user", "content": [{"text": prompt}]}],
        inferenceConfig={"maxTokens": 8192, "temperature": 0.2},
    )
    raw = response["output"]["message"]["content"][0]["text"]

    # Parse JSON array
    cleaned = re.sub(r"^```(json)?|```$", "", raw.strip(), flags=re.MULTILINE).strip()
    start = cleaned.find("[")
    end = cleaned.rfind("]")
    if start == -1 or end == -1:
        logger.error("[BOSCH] No JSON array found in allowance LLM response")
        return []
    return json.loads(cleaned[start:end + 1])


def _merge_allowance_into_staged(allowance_data: list, subject: str) -> list:
    """
    Match allowance data to staged records by client_employee_code (EMP ID) AND month.
    Add 'shift_allowance' field to the process_json. Return list of updated records.
    """
    # Build lookup from allowance: EMP ID → amount
    allowance_by_empid = {}
    for item in allowance_data:
        emp_id = str(item.get("employee_code") or item.get("emp_id") or "").strip()
        allowance_val = str(item.get("shift_allowance") or item.get("amount") or "")
        if emp_id:
            allowance_by_empid[emp_id] = allowance_val

    print(f"[BOSCH] Allowance lookup: {allowance_by_empid}")

    # Get available months from staged records
    with _conn() as conn:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            cur.execute("""
                SELECT DISTINCT month FROM bosch_staging WHERE status = 'staged'
            """)
            available_months = [r["month"] for r in cur.fetchall()]

    print(f"[BOSCH] Available staged months: {available_months}")

    # Ask LLM to match subject month to available months
    matched_months = _extract_month_from_subject(subject, available_months if available_months else None)
    print(f"[BOSCH] Matched months from LLM: {matched_months}")

    # Fetch staged records matching any of the months
    with _conn() as conn:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            if matched_months:
                placeholders = ",".join(["%s"] * len(matched_months))
                cur.execute(f"""
                    SELECT id, employee_code, employee_name, client_employee_code, process_json, month
                    FROM bosch_staging
                    WHERE status = 'staged' AND month IN ({placeholders})
                    ORDER BY id
                """, matched_months)
            else:
                # Fallback: get all staged records
                print("[BOSCH] No month match — fetching all staged records")
                cur.execute("""
                    SELECT id, employee_code, employee_name, client_employee_code, process_json, month
                    FROM bosch_staging
                    WHERE status = 'staged'
                    ORDER BY id
                """)
            rows = cur.fetchall()

    print(f"[BOSCH] Found {len(rows)} staged record(s) for months={matched_months}")

    updated_records = []
    updated_ids = []

    for row in rows:
        rec = row["process_json"] if isinstance(row["process_json"], dict) else json.loads(row["process_json"])
        client_emp_code = (row["client_employee_code"] or "").strip()

        # Only merge if this employee's client_employee_code is in the allowance list
        allowance_val = allowance_by_empid.get(client_emp_code, "")

        if not allowance_val:
            # Also try employee_code as fallback
            emp_code = (row["employee_code"] or "").strip()
            allowance_val = allowance_by_empid.get(emp_code, "")

        # Add shift_allowance to the record
        rec["shift_allowance"] = allowance_val
        if "daily_payload" in rec:
            rec["daily_payload"]["shift_allowance"] = allowance_val

        updated_records.append(rec)
        updated_ids.append(row["id"])

    # Update staged records with merged json and mark as pushed
    now = datetime.utcnow()
    with _conn() as conn:
        with conn.cursor() as cur:
            for row_id, rec in zip(updated_ids, updated_records):
                cur.execute("""
                    UPDATE bosch_staging
                    SET process_json = %s, status = 'pushed', updated_at = %s
                    WHERE id = %s
                """, (json.dumps(rec), now, row_id))
        conn.commit()

    logger.info("[BOSCH] Merged allowance into %d staged record(s)", len(updated_records))
    return updated_records


def process_allowance_email(subject: str, body_content: str, msg_id: str = ""):
    """
    Process the Bosch allowance email:
    1. Extract shift allowance from email body
    2. Merge into staged bosch records
    3. Push all to Shell API + store in timesheet_records & shell_daily_log
    """
    from email_db import insert_timesheet_record, insert_shell_daily_log
    from email_processor import _push_to_shell_api
    from employee_stramper import stamp_employee_fields

    print(f"[BOSCH] Processing allowance email, subject: {subject}")

    # Extract allowance data from email body
    allowance_data = _extract_allowance_from_body(body_content)

    if not allowance_data:
        print("[BOSCH] No allowance data extracted from body")
        return

    print(f"[BOSCH] Extracted allowance for {len(allowance_data)} employee(s): {allowance_data}")

    # Merge allowance into staged records
    merged_records = _merge_allowance_into_staged(allowance_data, subject)

    if not merged_records:
        print("[BOSCH] No staged records found to merge allowance into")
        return

    # Push each record to Shell API — records are already stamped from Stage 1
    client_name = "robert bosch"
    for rec in merged_records:
        rec["client_name"] = client_name
        _push_to_shell_api([rec], client_name, msg_id)

    # Store in timesheet_records
    final = {"records": merged_records} if len(merged_records) > 1 else merged_records[0]
    insert_timesheet_record(conversational_id="", msg_id=msg_id, process_json=final)

    logger.info("[BOSCH] Allowance processing complete — pushed %d record(s)", len(merged_records))
