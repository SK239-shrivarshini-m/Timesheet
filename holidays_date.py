"""
holidays_date.py â€” Per-employee holiday lookup for GreenRider (and reusable by other clients).

Pipeline per employee:
  1. Look up employee_master â†’ client_code, employee_id, location (city).
  2. Convert location (city) â†’ Indian state via LLM.
  3. Query holiday_master with client_code + state + year/month â†’ list of holiday dates.

Public API
----------
get_employee_holidays(
    employee_names: list[str],
    client_name: str,
    year: int,
    month: int,
) -> dict[str, dict]

Returns a dict keyed by employee_name:
{
    "employee_code": "...",
    "employee_id":   "...",
    "client_code":   "...",
    "location":      "...",
    "state":         "...",
    "holidays":      ["YYYY-MM-DD", ...]
}
"""

import json
import os

import boto3
import psycopg2
import psycopg2.extras

# â”€â”€ DB config â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

DB_CONFIG = {
    "host":     os.environ.get("PG_HOST",     "localhost"),
    "port":     int(os.environ.get("PG_PORT", "5432")),
    "dbname":   os.environ.get("PG_DB",       "timesheet"),
    "user":     os.environ.get("PG_USER",     "postgres"),
    "password": os.environ.get("PG_PASSWORD", ""),
    "options":  f"-c search_path={os.environ.get('PG_SCHEMA', 'dev')}",
}

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "ap-south-1")

# â”€â”€ In-memory caches â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

_emp_cache:     dict[str, dict | None] = {}   # "client_code::emp_name" â†’ master row
_state_cache:   dict[str, str]         = {}   # city â†’ state
_holiday_cache: dict[tuple, list]      = {}   # (client_code, state, year, month) â†’ dates

_embeddings = None


# â”€â”€ DB helpers â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def _get_connection():
    return psycopg2.connect(**DB_CONFIG)


def _get_embeddings():
    global _embeddings
    if _embeddings is None:
        from langchain_aws import BedrockEmbeddings
        _embeddings = BedrockEmbeddings(
            client=boto3.client("bedrock-runtime", region_name=BEDROCK_REGION),
            model_id="amazon.titan-embed-text-v2:0",
            model_kwargs={"dimensions": 1024, "normalize": True},
        )
    return _embeddings


def _embed(text: str) -> list[float]:
    return _get_embeddings().embed_query(text.strip().lower())


def _resolve_client_code(conn, client_name: str) -> str | None:
    """ILIKE lookup of client_name â†’ client_code in employee_master."""
    with conn.cursor() as cur:
        cur.execute(
            "SELECT client_code FROM employee_master "
            "WHERE client_name ILIKE %s LIMIT 1",
            (f"%{client_name}%",),
        )
        row = cur.fetchone()
    if row:
        print(f"  [HOLIDAYS] Client '{client_name}' â†’ client_code={row[0]}")
        return str(row[0])
    print(f"  [HOLIDAYS] Client '{client_name}' not found in employee_master")
    return None


def _lookup_master(conn, employee_name: str, client_code: str | None) -> dict | None:
    """Vector search employee_master scoped to client_code. Returns matched row or None."""
    if not employee_name:
        return None
    key = f"{client_code}::{employee_name.strip().lower()}"
    if key in _emp_cache:
        return _emp_cache[key]

    vec     = _embed(employee_name)
    vec_str = "[" + ",".join(str(v) for v in vec) + "]"

    with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
        if client_code:
            cur.execute(
                """
                SELECT employee_code, quess_emp_id, client_code, location, site,
                       employee_name, doj, dos,
                       1 - (name_embedding <=> %s::vector) AS similarity
                FROM   employee_master
                WHERE  name_embedding IS NOT NULL
                  AND  client_code = %s
                ORDER  BY name_embedding <=> %s::vector
                LIMIT  1
                """,
                (vec_str, client_code, vec_str),
            )
        else:
            cur.execute(
                """
                SELECT employee_code, quess_emp_id, client_code, location, site,
                       employee_name, doj, dos,
                       1 - (name_embedding <=> %s::vector) AS similarity
                FROM   employee_master
                WHERE  name_embedding IS NOT NULL
                ORDER  BY name_embedding <=> %s::vector
                LIMIT  1
                """,
                (vec_str, vec_str),
            )
        row = cur.fetchone()

    result = dict(row) if row else None
    _emp_cache[key] = result
    if result:
        print(f"  [HOLIDAYS] '{employee_name}' â†’ emp_code={result['employee_code']} "
              f"loc={result.get('location','')} sim={result['similarity']:.3f}")
    else:
        print(f"  [HOLIDAYS] '{employee_name}' â†’ not found in employee_master")
    return result


# â”€â”€ City â†’ State via LLM â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def city_to_state(city: str) -> str:
    """Convert a city name to an Indian state name using Claude (cached)."""
    if not city:
        return ""
    key = city.strip().lower()
    if key in _state_cache:
        return _state_cache[key]

    prompt = (
        f"What is the Indian state for the city '{city}'?\n"
        "Reply with ONLY the state name in uppercase, exactly as used in Indian HR systems "
        "(e.g. KARNATAKA, MAHARASHTRA, TAMILNADU, TELANGANA, UTTAR PRADESH, HARYANA, DELHI, "
        "WEST BENGAL, RAJASTHAN, GUJARAT, ANDHRA PRADESH, MADHYA PRADESH, PUNJAB, CHANDIGARH, "
        "KERALA, ORISSA, JHARKHAND, BIHAR, ASSAM, HIMACHAL PRADESH, UTTARAKHAND, CHHATTISGARH). "
        "No explanation, no punctuation â€” just the state name."
    )
    try:
        bedrock = boto3.client("bedrock-runtime", region_name=BEDROCK_REGION)
        response = bedrock.invoke_model(
            modelId="global.anthropic.claude-sonnet-4-6",
            body=json.dumps({
                "anthropic_version": "bedrock-2023-05-31",
                "max_tokens": 20,
                "messages": [{"role": "user", "content": prompt}],
            }),
        )
        state = json.loads(response["body"].read())["content"][0]["text"].strip().upper()
        if len(state) > 40 or "\n" in state:
            raise ValueError(f"Unexpected response: {state!r}")
        print(f"  [HOLIDAYS] city '{city}' â†’ state '{state}'")
    except Exception as e:
        print(f"  [HOLIDAYS] city_to_state failed for '{city}': {e} â€” using raw value")
        state = city.strip().upper()

    _state_cache[key] = state
    return state


# â”€â”€ Holiday master query â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def fetch_holidays(conn, client_code: str, state: str) -> list[str]:
    """
    Query client_holiday_master for all holidays matching client_code + state.
    Returns sorted list of YYYY-MM-DD strings (no month filter).
    """
    if not client_code or not state:
        return []
    key = (client_code, state.upper())
    if key in _holiday_cache:
        return _holiday_cache[key]

    holidays: list[str] = []
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                SELECT holiday_date
                FROM   holiday_master
                WHERE  company_code = %s
                  AND  UPPER(state) = UPPER(%s)
                ORDER  BY holiday_date
                """,
                (client_code, state),
            )
            rows = cur.fetchall()
        holidays = [
            r[0] if isinstance(r[0], str) else r[0].strftime("%Y-%m-%d")
            for r in rows
        ]
        print(f"  [HOLIDAYS] client={client_code} state={state} â†’ {len(holidays)} holiday(s)")
    except Exception as e:
        print(f"  [HOLIDAYS] Query failed (client={client_code}, state={state}): {e}")

    _holiday_cache[key] = holidays
    return holidays


# â”€â”€ Public API â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def get_employee_holidays(
    employee_names: list[str],
    client_name: str,
    year: int = 0,
    month: int = 0,
) -> dict[str, dict]:
    """
    For each name in employee_names:
      1. Look up employee_master â†’ client_code, employee_id, location.
      2. Convert location city â†’ Indian state via LLM.
      3. Fetch holidays from holiday_master for that client_code + state + month.

    Returns dict keyed by employee_name:
      {
        "employee_code": str,
        "employee_id":   str,
        "client_code":   str,
        "location":      str,
        "state":         str,
        "holidays":      [YYYY-MM-DD, ...]
      }
    """
    result: dict[str, dict] = {}

    try:
        conn = _get_connection()
    except Exception as e:
        print(f"[HOLIDAYS] DB connection failed: {e} â€” returning empty enrichment")
        return result

    try:
        client_code = _resolve_client_code(conn, client_name)

        for emp_name in employee_names:
            emp_name = emp_name.strip()
            if not emp_name or emp_name in result:
                continue

            master          = _lookup_master(conn, emp_name, client_code)
            location        = (master.get("location") or master.get("site") or "") if master else ""
            state           = city_to_state(location) if location else ""
            eff_client_code = (master.get("client_code") or client_code or "") if master else (client_code or "")
            holidays        = fetch_holidays(conn, eff_client_code, state)

            result[emp_name] = {
                "employee_code": (master.get("employee_code") or "") if master else "",
                "employee_id":   (master.get("quess_emp_id")  or "") if master else "",
                "client_code":   eff_client_code,
                "location":      location,
                "state":         state,
                "holidays":      holidays,
            }

        return result
    finally:
        conn.close()
