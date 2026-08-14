import json
import logging
import os
import calendar
from datetime import datetime, timezone, timedelta
from calendar import monthrange
from collections import defaultdict

import requests
import psycopg2
import psycopg2.extras
from fastapi import FastAPI, HTTPException, Query
from dotenv import load_dotenv
from email_db import  insert_shell_daily_log

load_dotenv()
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# â”€â”€ Config â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

BASE_URL  = os.environ.get("SHELL_API_BASE_URL", "").rstrip("/")
URL_DAILY = f"{BASE_URL}/TimeSheet/Daily"

SHELL_USERNAME = os.environ.get("SHELL_API_USERNAME", "")
SHELL_PASSWORD = os.environ.get("SHELL_API_PASSWORD", "")
CREATED_BY     = os.environ.get("SHELL_API_CREATED_BY", "154")
COMPANY_CODE   = os.environ.get("SHELL_COMPANY_CODE", "")

DB_CONFIG = {
    "host":     os.environ.get("PG_HOST",     "localhost"),
    "port":     int(os.environ.get("PG_PORT", "5432")),
    "dbname":   os.environ.get("PG_DB",       "timesheet"),
    "user":     os.environ.get("PG_USER",     "postgres"),
    "password": os.environ.get("PG_PASSWORD", ""),
    "options":  f"-c search_path={os.environ.get('PG_SCHEMA', 'dev')}",
}

app = FastAPI(
    title="Timesheet Shell API",
    description="Pushes timesheet records to Shell QMS API",
    version="1.0.0",
)

# â”€â”€ Token cache â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

_token: str = ""
_token_expiry: datetime | None = None


def _get_token() -> str:
    global _token, _token_expiry
    now = datetime.utcnow()
    if _token and _token_expiry and now < _token_expiry:
        return _token

    resp = requests.post(
        f"{BASE_URL}/Auth/Login",
        json={"Username": SHELL_USERNAME, "Password": SHELL_PASSWORD},
        headers={"Content-Type": "application/json"},
        timeout=15,
    )
    resp.raise_for_status()
    body = resp.json()
    logger.info("[Auth/Login] Response: %s", body)

    if body.get("statusCode") != 200:
        raise RuntimeError(f"Login failed: {body.get('message')}")

    _token = body["data"]["token"]
    try:
        expiry_str = body["data"].get("expiry", "")
        _token_expiry = datetime.fromisoformat(
            expiry_str.replace("Z", "+00:00")
        ).replace(tzinfo=None)
    except Exception:
        _token_expiry = now + timedelta(minutes=50)

    logger.info("[Auth/Login] Token valid until %s", _token_expiry)
    return _token


def _auth_headers(token: str) -> dict:
    return {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {token}",
    }


# â”€â”€ Helpers â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def _parse_month(pay_period: str):
    if not pay_period:
        return None, None
    try:
        parts = pay_period.strip().split("-")
        if len(parts) != 2:
            return None, None
        try:
            dt = datetime.strptime(pay_period.strip(), "%b-%y")
            return dt.year, dt.month
        except ValueError:
            pass
        a, b = int(parts[0]), int(parts[1])
        if a > 12:
            return a, b
        elif b > 12:
            return b, a
        else:
            return (2000 + a if a < 100 else a), b
    except Exception:
        return None, None


def _fmt_pay_period(year: int, month: int) -> str:
    return datetime(year, month, 1).strftime("%b-%y")


def _count_lop(daily_payload: dict, year: int, month: int) -> float:
    lop = 0.0
    days_in_month = monthrange(year, month)[1]
    for day in range(1, days_in_month + 1):
        status = (daily_payload.get(f"ATTRIBUTE_{day}") or "").strip().upper()
        if status in ("A", "ABSENT", ""):
            if calendar.weekday(year, month, day) < 5:
                lop += 1
    return lop


# â”€â”€ DB fetch â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def _fetch_all_records() -> dict[str, list[dict]]:
    """Fetch all timesheet_records regardless of status, grouped by client."""
    grouped: dict[str, list[dict]] = defaultdict(list)
    with psycopg2.connect(**DB_CONFIG) as conn:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            cur.execute(
                """
                SELECT client_name, process_json
                FROM   timesheet_records
                ORDER  BY client_name, created_at
                """
            )
            for row in cur.fetchall():
                pj = row["process_json"]
                if isinstance(pj, str):
                    try:
                        pj = json.loads(pj)
                    except Exception:
                        continue
                if isinstance(pj, dict):
                    grouped[row["client_name"] or "unknown"].append(pj)
    return dict(grouped)


# â”€â”€ Internal push functions â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€



def _post_daily(records: list, token: str, msg_id: str = "") -> bool:
    data_rows = []
    for i, rec in enumerate(records, start=1):
        dp      = rec.get("daily_payload", {})
        summary = rec.get("summary", {})

        row = {
            "SlNo":               i,
            "EmployeeCode":       dp.get("EmployeeCode", ""),
            "ClientEmployeeCode": dp.get("ClientEmployeeCode", ""),
            "EmployeeName":       dp.get("EmployeeName", ""),
            "DOJ":                dp.get("DOJ", ""),
            "DOS":                dp.get("DOS", ""),
            "SAVE":               dp.get("SAVE", "No"),
            "APPROVER":           dp.get("APPROVER", ""),
            "H":                  str(summary.get("total_holidays", dp.get("H", "0"))),
            "PayPeriod":           dp.get("PayPeriod", ""),
        }
        for day in range(1, 32):
            key = f"ATTRIBUTE_{day}"
            row[key] = dp.get(key, "")

        # Include shift_allowance if present
        if dp.get("shift_allowance"):
            row["shift_allowance"] = dp["shift_allowance"]

        data_rows.append(row)

    payload = {"mode": "Add", "Created_By": CREATED_BY, "data": data_rows}

    # Append payload to input.json (accumulates all pushes)
    try:
        input_json_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "input.json")
        existing = []
        if os.path.exists(input_json_path) and os.path.getsize(input_json_path) > 0:
            with open(input_json_path, "r", encoding="utf-8") as f:
                existing = json.load(f)
            if not isinstance(existing, list):
                existing = [existing]
        existing.append(payload)
        with open(input_json_path, "w", encoding="utf-8") as f:
            json.dump(existing, f, indent=2, ensure_ascii=False)
        logger.info("[TimeSheet/Daily] Payload appended to input.json (%d total)", len(existing))
    except Exception as e:
        logger.warning("[TimeSheet/Daily] Could not save input.json: %s", e)

    logger.info("[TimeSheet/Daily] Pushing data: %s", json.dumps(payload, indent=2))
    resp = requests.post(URL_DAILY, json=payload, headers=_auth_headers(token), timeout=30)
    logger.info("[TimeSheet/Daily] HTTP Status: %s", resp.status_code)
    logger.info("[TimeSheet/Daily] Response: %s", resp.text)
    body = resp.json() if resp.content else {}

    success = resp.status_code == 200 and body.get("statusCode") == 200
    if success:
        logger.info("[SHELL API] Daily: 200 OK â€” %d record(s) pushed.", len(data_rows))
        insert_shell_daily_log(payload, "success", body.get("message", "") or resp.text[:500], msg_id)
    else:
        logger.error("[SHELL API] Daily failed: %s", body.get("message"))
        insert_shell_daily_log(payload, "failed", body.get("message", "") or resp.text[:500], msg_id)
    return success


# â”€â”€ FastAPI Endpoints â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

@app.get("/health", tags=["General"])
def health():
    return {"status": "ok", "time": datetime.now(timezone.utc).isoformat()}


@app.post("/Auth/Login", tags=["Shell API"])
def auth_login(payload: dict):
    """
    POST https://qms-api.quesscorp.com/api/Auth/Login
    Body: { "Username": "admin", "password": "admin123" }
    """
    resp = requests.post(
        f"{BASE_URL}/Auth/Login",
        json=payload,
        headers={"Content-Type": "application/json"},
        timeout=15,
    )
    resp.raise_for_status()
    body = resp.json()
    logger.info("[Auth/Login] Response: %s", body)
    return body



@app.post("/TimeSheet/Daily", tags=["Shell API"])
def timesheet_daily(payload: dict):
    """
    POST https://qms-api.quesscorp.com/api/TimeSheet/Daily
    Pass token inside body: { "token": "...", "mode": "Add", "Created_By": "...", "data": [...] }
    """
    bearer = payload.pop("token", "")
    if not bearer:
        raise HTTPException(status_code=400, detail="Bearer token is required. Pass it as 'token' in the body.")

    resp = requests.post(
        URL_DAILY,
        json=payload,
        headers=_auth_headers(bearer),
        timeout=30,
    )
    resp.raise_for_status()
    body = resp.json()
    logger.info("[TimeSheet/Daily] Response: %s", body)
    return body


