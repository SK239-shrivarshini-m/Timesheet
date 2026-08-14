"""
essilor_allowance.py — Essilor two-stage processing (same pattern as Robert Bosch).

Stage 1 (timesheet email):
    Extract attendance JSON from timesheet PDF → store in essilor_staging table.
    Do NOT push to Shell API yet.

Stage 2 (allowance email):
    Subject pattern: "ESSILOR # ALLOWANCE # <MONTH> <YY>"
    Extract shift allowance per employee → merge into staged JSON →
    push final records to timesheet_records + shell_daily_log + Shell API.

DB table: essilor_staging
    - id SERIAL
    - client_name TEXT
    - employee_code TEXT
    - employee_name TEXT
    - client_employee_code TEXT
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

def create_essilor_staging_table():
    """Create essilor_staging table if it doesn't exist."""
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute("""
                CREATE TABLE IF NOT EXISTS essilor_staging (
                    id                    SERIAL PRIMARY KEY,
                    client_name           TEXT        NOT NULL DEFAULT 'essilor',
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
        conn.commit()
    logger.info("[ESSILOR] essilor_staging table ready.")


# ── Stage 1: Store extracted JSON without pushing ─────────────────────────────

def stage_essilor_records(records: list, client_name: str, msg_id: str = ""):
    """Insert extracted timesheet records into essilor_staging (status='staged')."""
    now = datetime.utcnow()
    with _conn() as conn:
        with conn.cursor() as cur:
            for rec in records:
                dp = rec.get("daily_payload", rec)
                employee_code = (dp.get("EmployeeCode") or rec.get("employee_code") or "").strip()
                employee_name = (dp.get("EmployeeName") or rec.get("employee_name") or "").strip()
                month = (dp.get("PayPeriod") or rec.get("attendance_month") or "").strip()
                client_employee_code = (dp.get("ClientEmployeeCode") or employee_code).strip()

                cur.execute("""
                    INSERT INTO essilor_staging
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
    logger.info("[ESSILOR] Staged %d record(s) in essilor_staging for msg_id=%s", len(records), msg_id[:30] if msg_id else "")


# ── Stage 2: Allowance email processing ──────────────────────────────────────

ALLOWANCE_SUBJECT_PATTERN = re.compile(
    r"ESSILOR\s*#\s*ALLOWANCE\s*#\s*(\w+)\s*(\d{2,4})",
    re.IGNORECASE,
)


def is_essilor_allowance_email(subject: str, sender: str) -> bool:
    """Check if this email is the Essilor shift allowance trigger.
    Matches if:
      - Subject matches pattern 'ESSILOR # ALLOWANCE # <MONTH> <YY>'
      - OR subject mentions both 'essilor' and 'allowance'
    """
    if ALLOWANCE_SUBJECT_PATTERN.search(subject):
        return True
    subj_lower = subject.lower()
    if "allowance" in subj_lower and "essilor" in subj_lower:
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
        print(f"[ESSILOR] LLM month response: {raw}")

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

        matched = [m for m in available_months if m.lower() in raw.lower()]
        if matched:
            return matched

        return available_months

    # Fallback: parse "ESSILOR # ALLOWANCE # JUNE 26" → "Jun 2026"
    m = ALLOWANCE_SUBJECT_PATTERN.search(subject)
    if m:
        month_name = m.group(1).capitalize()[:3]
        year_part = m.group(2)
        year = f"20{year_part}" if len(year_part) == 2 else year_part
        return [f"{month_name} {year}"]
    return []


def _call_bedrock_allowance(body_text: str) -> list:
    """Ask LLM to extract shift allowance per employee from the email body."""
    prompt = (
        "You are given an email body (HTML or text) containing shift allowance data for Essilor employees.\n"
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

    cleaned = re.sub(r"^```(json)?|```$", "", raw.strip(), flags=re.MULTILINE).strip()
    start = cleaned.find("[")
    end = cleaned.rfind("]")
    if start == -1 or end == -1:
        logger.error("[ESSILOR] No JSON array found in allowance LLM response")
        return []
    return json.loads(cleaned[start:end + 1])


def _merge_allowance_into_staged(allowance_data: list, subject: str) -> list:
    """
    Match allowance data to staged records by client_employee_code AND month.
    Add 'shift_allowance' field to the process_json. Return list of updated records.
    """
    allowance_by_empid = {}
    for item in allowance_data:
        emp_id = str(item.get("employee_code") or item.get("emp_id") or "").strip()
        allowance_val = str(item.get("shift_allowance") or item.get("amount") or "")
        if emp_id:
            allowance_by_empid[emp_id] = allowance_val

    print(f"[ESSILOR] Allowance lookup: {allowance_by_empid}")

    # Get available months from staged records
    with _conn() as conn:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            cur.execute("""
                SELECT DISTINCT month FROM essilor_staging WHERE status = 'staged'
            """)
            available_months = [r["month"] for r in cur.fetchall()]

    print(f"[ESSILOR] Available staged months: {available_months}")

    matched_months = _extract_month_from_subject(subject, available_months if available_months else None)
    print(f"[ESSILOR] Matched months from LLM: {matched_months}")

    # Fetch staged records matching any of the months
    with _conn() as conn:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            if matched_months:
                placeholders = ",".join(["%s"] * len(matched_months))
                cur.execute(f"""
                    SELECT id, employee_code, employee_name, client_employee_code, process_json, month
                    FROM essilor_staging
                    WHERE status = 'staged' AND month IN ({placeholders})
                    ORDER BY id
                """, matched_months)
            else:
                print("[ESSILOR] No month match — fetching all staged records")
                cur.execute("""
                    SELECT id, employee_code, employee_name, client_employee_code, process_json, month
                    FROM essilor_staging
                    WHERE status = 'staged'
                    ORDER BY id
                """)
            rows = cur.fetchall()

    print(f"[ESSILOR] Found {len(rows)} staged record(s) for months={matched_months}")

    updated_records = []
    updated_ids = []

    for row in rows:
        rec = row["process_json"] if isinstance(row["process_json"], dict) else json.loads(row["process_json"])
        client_emp_code = (row["client_employee_code"] or "").strip()

        allowance_val = allowance_by_empid.get(client_emp_code, "")

        if not allowance_val:
            emp_code = (row["employee_code"] or "").strip()
            allowance_val = allowance_by_empid.get(emp_code, "")

        # Add shift_allowance to the record
        rec["shift_allowance"] = allowance_val
        if "daily_payload" in rec:
            rec["daily_payload"]["shift_allowance"] = allowance_val

        updated_records.append(rec)
        updated_ids.append(row["id"])

    # Mark staged records as pushed
    now = datetime.utcnow()
    with _conn() as conn:
        with conn.cursor() as cur:
            for row_id, rec in zip(updated_ids, updated_records):
                cur.execute("""
                    UPDATE essilor_staging
                    SET process_json = %s, status = 'pushed', updated_at = %s
                    WHERE id = %s
                """, (json.dumps(rec), now, row_id))
        conn.commit()

    logger.info("[ESSILOR] Merged allowance into %d staged record(s)", len(updated_records))
    return updated_records


def process_allowance_email(subject: str, body_content: str, msg_id: str = ""):
    """
    Process the Essilor allowance email:
    1. Extract shift allowance from email body
    2. Merge into staged essilor records
    3. Push all to Shell API + store in timesheet_records
    """
    from email_db import insert_timesheet_record
    from email_processor import _push_to_shell_api

    print(f"[ESSILOR] Processing allowance email, subject: {subject}")

    allowance_data = _call_bedrock_allowance(body_content)

    if not allowance_data:
        print("[ESSILOR] No allowance data extracted from body")
        return

    print(f"[ESSILOR] Extracted allowance for {len(allowance_data)} employee(s): {allowance_data}")

    merged_records = _merge_allowance_into_staged(allowance_data, subject)

    if not merged_records:
        print("[ESSILOR] No staged records found to merge allowance into")
        return

    client_name = "essilor"
    for rec in merged_records:
        rec["client_name"] = client_name
        _push_to_shell_api([rec], client_name, msg_id)

    final = {"records": merged_records} if len(merged_records) > 1 else merged_records[0]
    insert_timesheet_record(conversational_id="", msg_id=msg_id, process_json=final)

    logger.info("[ESSILOR] Allowance processing complete — pushed %d record(s)", len(merged_records))
