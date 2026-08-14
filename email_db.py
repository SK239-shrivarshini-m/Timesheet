"""
email_db.py  All database operations for the emails table.
"""

import os
import json
import psycopg2
import psycopg2.extras
from datetime import datetime

DB_CONFIG = {
    "host":     os.environ.get("PG_HOST",     "localhost"),
    "port":     int(os.environ.get("PG_PORT", "5432")),
    "dbname":   os.environ.get("PG_DB",       "timesheet"),
    "user":     os.environ.get("PG_USER",     "postgres"),
    "password": os.environ.get("PG_PASSWORD", ""),
    "options":  f"-c search_path={os.environ.get('PG_SCHEMA', 'dev')}",
}


def _conn():
    return psycopg2.connect(**DB_CONFIG)


def is_seen(msg_id: str) -> bool:
    """Return True if this exact msg_id is already in the table."""
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT 1 FROM emails WHERE msg_id = %s LIMIT 1", (msg_id,))
            return cur.fetchone() is not None


def get_request_by_conv_id(conv_id: str) -> dict | None:
    """Return the most recent row for this conversation thread, or None."""
    with _conn() as conn:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            cur.execute(
                "SELECT * FROM emails WHERE conversational_id = %s ORDER BY id DESC LIMIT 1",
                (conv_id,),
            )
            row = cur.fetchone()
            return dict(row) if row else None


def insert_email(
    msg_id: str,
    conversational_id: str,
    sender: str,
    receiver: str,
    s3path: str,
    client_name: str = "",
) -> int:
    """Insert a new email record and return its id."""
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """
                INSERT INTO emails
                    (msg_id, conversational_id, sender, receiver, s3path, client_name, status)
                VALUES (%s, %s, %s, %s, %s, %s, 'processed')
                RETURNING id
                """,
                (msg_id, conversational_id, sender, receiver, s3path, client_name),
            )
            row = cur.fetchone()
            conn.commit()
            return row[0]


def update_s3path(msg_id: str, s3path: str):
    """Update the s3path for an email row after uploads complete."""
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                "UPDATE emails SET s3path = %s, updated_at = %s WHERE msg_id = %s",
                (s3path, datetime.utcnow(), msg_id),
            )
        conn.commit()


def update_status(msg_id: str, status: str):
    """Update status and updated_at for a message."""
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                "UPDATE emails SET status = %s, updated_at = %s WHERE msg_id = %s",
                (status, datetime.utcnow(), msg_id),
            )
            conn.commit()


def update_process_json(msg_id: str, process_json: dict):
    """Store the extraction result JSON."""
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """
                UPDATE emails
                SET process_json = %s, updated_at = %s
                WHERE msg_id = %s
                """,
                (json.dumps(process_json), datetime.utcnow(), msg_id),
            )
            conn.commit()


CONFIDENCE_THRESHOLD = 0.90
# Fields checked for confidence â€” mapped to their schema location
CONFIDENCE_FIELDS = [
    "employee_name", "client_employee_code", "Approver name",
    "attendance_month",
]


def check_and_insert_human_in_loop(
    conversational_id: str,
    msg_id: str,
    s3path: str,
    process_json: dict,
) -> bool:
    """
    Check confidence scores in process_json.
    If 4 or more fields score below CONFIDENCE_THRESHOLD, insert a row into human_in_loop.
    Returns True if any low-confidence rows were inserted, False otherwise.
    """
    records = (
        process_json.get("records", [process_json])
        if isinstance(process_json, dict)
        else process_json
    )

    flagged = False
    now = datetime.utcnow()
    with _conn() as conn:
        with conn.cursor() as cur:
            for rec in records:
                scores = rec.get("confidence_scores", {})
                low_fields = {
                    f: scores[f]
                    for f in CONFIDENCE_FIELDS
                    if isinstance(scores.get(f), (int, float)) and scores[f] < CONFIDENCE_THRESHOLD
                }
                if len(low_fields) >= 4:
                    cp   = rec.get("cumulative_payload", {})
                    dp   = rec.get("daily_payload", {})
                    name = cp.get("EMPLOYEENAME") or dp.get("EmployeeName") or rec.get("employee_name", "")
                    month = cp.get("PAY_PERIOD") or rec.get("attendance_month", "")
                    cur.execute(
                        """
                        INSERT INTO human_in_loop
                            (conversational_id, msg_id, employee_name, month,
                             s3path, reason, low_conf_fields, process_json, created_at, updated_at)
                        VALUES (%s, %s, %s, %s, %s, 'low_confidence', %s, %s, %s, %s)
                        """,
                        (
                            conversational_id, msg_id, name, month, s3path,
                            json.dumps(low_fields), json.dumps(rec), now, now,
                        ),
                    )
                    flagged = True
                    print(f"[DB] Human-in-loop: low confidence on {list(low_fields.keys())} for {msg_id[:30]}â€¦")
        conn.commit()
    return flagged


def insert_employee_not_found(
    conversational_id: str,
    msg_id: str,
    employee_name: str,
    month: str,
    s3path: str,
    process_json: dict,
    reason: str = "employee_not_found",
):
    """Insert a human_in_loop row. reason can be 'employee_not_found' or 'partial_month'."""
    now = datetime.utcnow()
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """
                INSERT INTO human_in_loop
                    (conversational_id, msg_id, employee_name, month,
                     s3path, reason, process_json, created_at, updated_at)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
                """,
                (
                    conversational_id, msg_id, employee_name, month,
                    s3path, reason, json.dumps(process_json), now, now,
                ),
            )
        conn.commit()
    print(f"[DB] Human-in-loop: employee_not_found '{employee_name}' for {msg_id[:30]}â€¦")


def insert_extraction_error(
    conversational_id: str,
    msg_id: str,
    s3path: str,
):
    """Insert a human_in_loop row for extraction errors."""
    now = datetime.utcnow()
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """
                INSERT INTO human_in_loop
                    (conversational_id, msg_id, s3path, reason, created_at, updated_at)
                VALUES (%s, %s, %s, 'extraction_error', %s, %s)
                """,
                (conversational_id, msg_id, s3path, now, now),
            )
        conn.commit()
    print(f"[DB] Human-in-loop: extraction_error for {msg_id[:30]}â€¦")




def get_client_by_email_domain(email: str) -> str | None:
    """
    Extract the domain from `email` and look it up in domain_records.
    Returns client_name if found, else None.

    e.g. "dhanushree@avaya.com" â†’ domain "avaya.com" â†’ "AVAYA INDIA PVT LTD"
    """
    if not email or "@" not in email:
        return None
    domain = email.split("@", 1)[1].lower().strip()
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                "SELECT client_name FROM domain_records WHERE LOWER(domain) = %s LIMIT 1",
                (domain,),
            )
            row = cur.fetchone()
    return row[0] if row else None


def get_emails_with_s3path(limit: int = 100) -> list[dict]:
    """Return recent emails with their s3path for display in the UI."""
    with _conn() as conn:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            cur.execute(
                """
                SELECT msg_id, client_name, s3path, status, created_at
                FROM emails
                WHERE s3path IS NOT NULL AND s3path <> ''
                ORDER BY created_at DESC
                LIMIT %s
                """,
                (limit,),
            )
            rows = cur.fetchall()
    return [dict(r) for r in rows]


def get_processed_emails(since: datetime | None = None, limit: int = 500) -> list[dict]:
    """
    Return emails that have a process_json (extracted but may not be approved yet).
    Used by Streamlit immediately after a poll to build the Excel download.
    """
    # DB stores naive UTC (datetime.utcnow()); strip tzinfo if caller passes aware datetime
    if since is not None and since.tzinfo is not None:
        since = since.replace(tzinfo=None)
    with _conn() as conn:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            if since:
                cur.execute(
                    """
                    SELECT client_name, status, process_json, updated_at
                    FROM emails
                    WHERE process_json IS NOT NULL
                      AND updated_at >= %s
                    ORDER BY updated_at DESC
                    LIMIT %s
                    """,
                    (since, limit),
                )
            else:
                cur.execute(
                    """
                    SELECT client_name, status, process_json, updated_at
                    FROM emails
                    WHERE process_json IS NOT NULL
                    ORDER BY updated_at DESC
                    LIMIT %s
                    """,
                    (limit,),
                )
            rows = cur.fetchall()
    return [dict(r) for r in rows]





# â”€â”€ Shell API log tables â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def create_shell_api_tables():
    """Create shell_daily_log if it doesn't exist. Call at startup."""
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute("""
                CREATE TABLE IF NOT EXISTS shell_daily_log (
                    id         SERIAL PRIMARY KEY,
                    msg_id     TEXT        REFERENCES emails(msg_id) ON DELETE SET NULL,
                    status     TEXT        NOT NULL,
                    json_value JSONB       NOT NULL,
                    message    TEXT        NOT NULL DEFAULT '',
                    created_at TIMESTAMP   NOT NULL DEFAULT NOW(),
                    updated_at TIMESTAMP   NOT NULL DEFAULT NOW()
                )
            """)
            # Add msg_id column if the table already existed without it
            cur.execute("""
                ALTER TABLE shell_daily_log
                ADD COLUMN IF NOT EXISTS msg_id TEXT REFERENCES emails(msg_id) ON DELETE SET NULL
            """)
        conn.commit()
    print("[DB] shell_daily_log table ready.")


def insert_shell_daily_log(payload: dict, api_status: str, message: str = "", msg_id: str = ""):
    """Store the full payload sent to TimeSheet/Daily along with API result status and message.
    Automatically splits employee data into timesheet_records after insert."""
    now = datetime.utcnow()
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """
                INSERT INTO shell_daily_log (msg_id, status, json_value, message, created_at, updated_at)
                VALUES (%s, %s, %s, %s, %s, %s)
                RETURNING id
                """,
                (msg_id or None, api_status, json.dumps(payload), message, now, now),
            )
            shell_log_id = cur.fetchone()[0]
        conn.commit()

    # Split each employee in data[] into timesheet_records
    insert_timesheet_record_from_shell_log(shell_log_id)


# ── Timesheet Records ──────────────────────────────────────────────────────────

def insert_timesheet_record(conversational_id: str, msg_id: str, process_json: dict):
    """
    Insert placeholder timesheet_records rows so the msg_id is tracked early.
    process_json is intentionally NOT stored here — it will be populated later
    by insert_timesheet_record_from_shell_log once the Shell API payload is known.
    """
    now = datetime.utcnow()
    records = process_json.get("records", [process_json]) if isinstance(process_json, dict) else [process_json]

    with _conn() as conn:
        with conn.cursor() as cur:
            for rec in records:
                dp = rec.get("daily_payload", rec)
                cp = rec.get("cumulative_payload", {})

                employee_id   = (dp.get("EmployeeCode") or cp.get("EMPLOYEECODE") or "").strip()
                employee_name = (dp.get("EmployeeName") or cp.get("EMPLOYEENAME") or rec.get("employee_name", "")).strip()
                month         = (cp.get("PAY_PERIOD") or dp.get("PayPeriod") or rec.get("attendance_month", "")).strip()

                cur.execute("""
                    INSERT INTO timesheet_records
                        (msg_id, employee_id, employee_name, month, process_json, status, created_at, updated_at)
                    VALUES (%s, %s, %s, %s, NULL, 'extracted', %s, %s)
                """, (
                    msg_id or None,
                    employee_id,
                    employee_name,
                    month,
                    now,
                    now,
                ))
        conn.commit()
    print(f"[DB] timesheet_records inserted for msg_id={msg_id[:30]}… ({len(records)} row(s))")

def create_timesheet_records_table():
    """Create timesheet_records table if it doesn't exist."""
    with _conn() as conn:
        with conn.cursor() as cur:
            cur.execute("""
                CREATE TABLE IF NOT EXISTS timesheet_records (
                    id            SERIAL PRIMARY KEY,
                    msg_id        TEXT        REFERENCES emails(msg_id) ON DELETE SET NULL,
                    employee_id   TEXT        NOT NULL DEFAULT '',
                    employee_name TEXT        NOT NULL DEFAULT '',
                    month         TEXT        NOT NULL DEFAULT '',
                    process_json  JSONB,
                    status        TEXT        NOT NULL DEFAULT '',
                    created_at    TIMESTAMP   NOT NULL DEFAULT NOW(),
                    updated_at    TIMESTAMP   NOT NULL DEFAULT NOW()
                )
            """)
        conn.commit()
    print("[DB] timesheet_records table ready.")


def sync_timesheet_records_from_shell_log():
    """
    Read every row in shell_daily_log, split the data[] array by employee,
    and upsert one row per employee into timesheet_records.
    Skips employees already present for the same (msg_id, employee_id, month).
    """
    now = datetime.utcnow()
    with _conn() as conn:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as read_cur:
            read_cur.execute("""
                SELECT id, msg_id, status, json_value
                FROM   shell_daily_log
                ORDER  BY id
            """)
            rows = read_cur.fetchall()

        with conn.cursor() as write_cur:
            for row in rows:
                msg_id  = row["msg_id"] or ""
                status  = row["status"] or ""
                jv      = row["json_value"]

                # json_value may already be a dict (psycopg2 JSONB) or a string
                if isinstance(jv, str):
                    try:
                        jv = json.loads(jv)
                    except Exception:
                        continue

                employees = jv.get("data", []) if isinstance(jv, dict) else []

                for emp in employees:
                    employee_id   = str(emp.get("EmployeeCode", "")).strip()
                    employee_name = str(emp.get("EmployeeName", "")).strip()
                    month         = str(emp.get("PayPeriod", "")).strip()

                    # Skip duplicate (msg_id + employee_id + month)
                    write_cur.execute("""
                        SELECT 1 FROM timesheet_records
                        WHERE msg_id = %s AND employee_id = %s AND month = %s
                        LIMIT 1
                    """, (msg_id or None, employee_id, month))
                    if write_cur.fetchone():
                        continue

                    write_cur.execute("""
                        INSERT INTO timesheet_records
                            (msg_id, employee_id, employee_name, month, process_json, status, created_at, updated_at)
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
                    """, (
                        msg_id or None,
                        employee_id,
                        employee_name,
                        month,
                        json.dumps(emp),
                        status,
                        now,
                        now,
                    ))

        conn.commit()
    print("[DB] timesheet_records synced from shell_daily_log.")


def insert_timesheet_record_from_shell_log(shell_log_id: int):
    """
    Called right after a new shell_daily_log row is inserted.
    Fetches that specific row, splits its data[] array, and updates existing
    timesheet_records rows with the Shell API payload (process_json + status).
    If no matching row exists, inserts a new one.
    """
    now = datetime.utcnow()
    with _conn() as conn:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            cur.execute("""
                SELECT msg_id, status, json_value
                FROM   shell_daily_log
                WHERE  id = %s
            """, (shell_log_id,))
            row = cur.fetchone()

        if not row:
            return

        msg_id  = row["msg_id"] or ""
        status  = row["status"] or ""
        jv      = row["json_value"]

        if isinstance(jv, str):
            try:
                jv = json.loads(jv)
            except Exception:
                return

        employees = jv.get("data", []) if isinstance(jv, dict) else []

        with conn.cursor() as write_cur:
            for emp in employees:
                employee_id   = str(emp.get("EmployeeCode", "")).strip()
                employee_name = str(emp.get("EmployeeName", "")).strip()
                month         = str(emp.get("PayPeriod", "")).strip()

                # Try to update existing row first
                write_cur.execute("""
                    UPDATE timesheet_records
                    SET process_json = %s, status = %s, updated_at = %s
                    WHERE msg_id = %s AND employee_id = %s AND month = %s
                """, (
                    json.dumps(emp),
                    status,
                    now,
                    msg_id or None,
                    employee_id,
                    month,
                ))

                # If no row was updated, insert new one
                if write_cur.rowcount == 0:
                    write_cur.execute("""
                        INSERT INTO timesheet_records
                            (msg_id, employee_id, employee_name, month, process_json, status, created_at, updated_at)
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
                    """, (
                        msg_id or None,
                        employee_id,
                        employee_name,
                        month,
                        json.dumps(emp),
                        status,
                        now,
                        now,
                    ))
        conn.commit()
    print(f"[DB] timesheet_records updated/inserted from shell_daily_log id={shell_log_id}.")
