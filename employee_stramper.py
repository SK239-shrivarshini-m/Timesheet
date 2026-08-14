"""
employee_stamper.py â€” Stamps employee master fields (employee_code, client_employee_code,
                      DOJ, DOS) onto timesheet records for all clients.

Usage:
    from employee_stamper import stamp_employee_fields

    records = stamp_employee_fields(records, client_name="Mastercard")
"""

import json
import boto3
import psycopg2
import psycopg2.extras
from botocore.config import Config

# â”€â”€ DB config â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
import os

DB_CONFIG = {
    "host":     os.environ.get("PG_HOST",     "localhost"),
    "port":     int(os.environ.get("PG_PORT", "5432")),
    "dbname":   os.environ.get("PG_DB",       "timesheet"),
    "user":     os.environ.get("PG_USER",     "postgres"),
    "password": os.environ.get("PG_PASSWORD", ""),
    "options":  f"-c search_path={os.environ.get('PG_SCHEMA', 'dev')}",
}

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "ap-south-1")

_embeddings = None
_city_state_cache: dict[str, str] = {}


def _get_connection():
    return psycopg2.connect(**DB_CONFIG)


# â”€â”€ Embeddings (lazy) â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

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


# â”€â”€ Embedding cache â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
_embed_cache: dict[str, list[float]] = {}


def _embed(text: str) -> list[float]:
    key = text.strip().lower()
    if key not in _embed_cache:
        _embed_cache[key] = _get_embeddings().embed_query(key)
    return _embed_cache[key]


# â”€â”€ City â†’ State â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def _city_to_state(location: str) -> str:
    if not location:
        return ""
    key = location.strip().lower()
    if key in _city_state_cache:
        return _city_state_cache[key]

    prompt = (
        f"What is the Indian state for the city '{location}'?\n"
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
            raise ValueError(f"Unexpected response: {state}")
    except Exception as e:
        print(f"  [WARN] city_to_state failed for '{location}': {e} â€” using raw value")
        state = location.strip().upper()

    _city_state_cache[key] = state
    return state


# â”€â”€ LLM re-ranker â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

_bedrock_client = boto3.client(
    "bedrock-runtime",
    region_name=BEDROCK_REGION,
    config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
)


def _llm_pick_best(query_name: str, candidates: list[dict]) -> dict | None:
    """
    Pass top-5 vector candidates to Claude via converse API.
    Claude returns the index (1-based) of the best match, or 0 if none fit.
    """
    lines = "\n".join(
        f"{i+1}. {c['employee_name']}  (emp_code={c['employee_code']}, "
        f"quess_id={c['quess_emp_id']})"
        for i, c in enumerate(candidates)
    )
    prompt = (
        f"You are an HR name-matching assistant.\n"
        f"Query name: \"{query_name}\"\n\n"
        f"Candidates:\n{lines}\n\n"
        f"Which candidate number best matches the query name? "
        f"Reply with ONLY the number (1-{len(candidates)}), "
        f"or 0 if none is a reasonable match. No explanation."
    )

    try:
        response = _bedrock_client.converse(
            modelId="us.anthropic.claude-sonnet-4-6",
            messages=[{"role": "user", "content": [{"text": prompt}]}],
            inferenceConfig={"maxTokens": 10},
        )
        answer = response["output"]["message"]["content"][0]["text"].strip()
        idx = int(answer)
        if 1 <= idx <= len(candidates):
            chosen = candidates[idx - 1]
            print(f"  [STAMP] LLM picked #{idx}: '{chosen['employee_name']}'")
            return chosen
        print(f"  [STAMP] LLM returned 0 â€” no match for '{query_name}'")
        return None
    except Exception as e:
        print(f"  [STAMP] LLM re-rank failed ({e}), using top vector result")
        return candidates[0]


# â”€â”€ Employee lookup â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

SELECT_COLS = (
    "employee_code, quess_emp_id, client_code, site, location, "
    "employee_name, client_name, doj, dos"
)


def _get_client_code(conn, client_name: str) -> str | None:
    """Resolve client_name â†’ client_code from employee_master (no client_master table)."""
    with conn.cursor() as cur:
        cur.execute(
            """
            SELECT client_code
            FROM   employee_master
            WHERE  client_name ILIKE %s
            LIMIT  1
            """,
            (f"%{client_name}%",),
        )
        row = cur.fetchone()
        if row:
            print(f"  [STAMP] Client '{client_name}' â†’ client_code={row[0]}")
            return str(row[0])
    print(f"  [STAMP] Client '{client_name}' not found in employee_master")
    return None


def _lookup_employee(conn, employee_name: str, client_code: str) -> dict | None:
    """
    1. Vector similarity search â†’ top 5 candidates (scoped to client_code)
    2. LLM picks the best match, or returns None if no good match exists
    """
    if not employee_name:
        return None

    query_vec = _embed(employee_name.strip())
    vec_str   = "[" + ",".join(str(v) for v in query_vec) + "]"
    try:
    
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            if client_code:
                cur.execute(
                    f"""
                    SELECT {SELECT_COLS},
                           1 - (name_embedding <=> %s::vector) AS similarity
                    FROM   employee_master
                    WHERE  name_embedding IS NOT NULL
                      AND  client_code = %s
                    ORDER  BY name_embedding <=> %s::vector
                    LIMIT  5
                    """,
                    (vec_str, client_code, vec_str),
                )
            else:
                cur.execute(
                    f"""
                    SELECT {SELECT_COLS},
                           1 - (name_embedding <=> %s::vector) AS similarity
                    FROM   employee_master
                    WHERE  name_embedding IS NOT NULL
                    ORDER  BY name_embedding <=> %s::vector
                    LIMIT  5
                    """,
                    (vec_str, vec_str),
                )
            candidates = [dict(r) for r in cur.fetchall()]
    except Exception as e:
        print(f"  [STAMP] Vector search failed for '{employee_name}': {e}")
        try:
            conn.rollback()
        except Exception:
            pass
        return None

    if not candidates:
        print(f"  [STAMP] No vector candidates found for '{employee_name}'")
        return None

    print(f"  [STAMP] Top {len(candidates)} candidates for '{employee_name}':")
    for i, c in enumerate(candidates):
        print(f"    {i+1}. {c['employee_name']} (sim={c['similarity']:.3f})")

    # Skip LLM if top result is already a confident match
    if candidates[0]["similarity"] >= 0.85:
        print(f"  [STAMP] High-confidence match, skipping LLM re-rank")
        return candidates[0]

    return _llm_pick_best(employee_name, candidates)


def _fmt_date(d) -> str:
    if d is None:
        return ""
    if hasattr(d, "strftime"):
        return d.strftime("%d-%m-%Y")
    # If already a string, try to reformat it
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d",
                "%d-%b-%Y", "%d-%b-%y", "%d %b %Y", "%d %b %y"):
        try:
            from datetime import datetime as _dt
            return _dt.strptime(str(d).strip(), fmt).strftime("%d-%m-%Y")
        except ValueError:
            continue
    return str(d)


# â”€â”€ Main stamper â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def stamp_employee_fields(data, client_name: str = "") -> object:
    """
    For every record in data:
      1. Resolve client_name â†’ client_code from client_master
      2. Vector similarity search (top-1) within that client's employees
      3. Stamp: employee_code, client_employee_code, DOJ, DOS, separation
    """
    records = data if isinstance(data, list) else [data]

    try:
        conn = _get_connection()
    except Exception as e:
        print(f"[STAMPER ERROR] Cannot connect to DB: {e}")
        return data

    try:
        # Step 1 â€” resolve client_code once for all records
        client_code = _get_client_code(conn, client_name) if client_name else None

        for record in records:
            emp_name = (
                str(record.get("daily_payload", {}).get("EmployeeName") or "")
                or str(record.get("cumulative_payload", {}).get("EMPLOYEENAME") or "")
                or str(record.get("employee_name") or "")
            ).strip()

            if not emp_name or emp_name.isdigit():
                continue

            # Step 2 â€” vector search scoped to this client
            row = _lookup_employee(conn, emp_name, client_code)
            if not row:
                print(f"  [STAMPER SKIP] name='{emp_name}' â€” not found in employee_master")
                continue

            # Step 3 â€” stamp fields
            # DOS: prefer value extracted by LLM (daily_payload.DOS), fall back to DB
            llm_dos = str(record.get("daily_payload", {}).get("DOS") or "").strip()
            db_dos  = _fmt_date(row.get("dos"))
            dos     = _fmt_date(llm_dos) if llm_dos else db_dos

            db_location = str(row.get("location") or "").strip()
            db_state    = _city_to_state(db_location) if db_location else ""

            emp_code    = str(row.get("employee_code") or "").strip()
            quess_id    = str(row.get("quess_emp_id")  or "").strip()
            doj         = _fmt_date(row.get("doj"))

            if "cumulative_payload" in record:
                cp = record["cumulative_payload"]
                cp["COMPANY_CODE"]  = str(row.get("client_code") or "").strip()
                cp["EMPLOYEE_CODE"] = emp_code
                cp["EMPLOYEENAME"]  = emp_name
                cp["DOJ"]           = doj
                cp["WORKLOCATION"]  = db_location
                cp["PTSTATE"]       = db_state
                cp["CLIENT_EMP_ID"] = quess_id

            if "daily_payload" in record:
                dp = record["daily_payload"]
                dp["EmployeeCode"]       = emp_code
                dp["ClientEmployeeCode"] = quess_id
                dp["EmployeeName"]       = emp_name
                dp["DOJ"]               = doj
                dp["DOS"]               = dos   # LLM value if present, else DB

            # Flat record format (e.g. Unisys) â€” stamp top-level fields directly
            if "cumulative_payload" not in record and "daily_payload" not in record:
                record["employee_code"]        = emp_code
                record["client_employee_code"] = quess_id
                record["DOJ"]                  = doj
                record["DOS"]                  = dos

            print(
                f"  [STAMPED] '{emp_name}' â†’ EMPLOYEE_CODE={emp_code} "
                f"DOJ={doj} DOS={dos} WORKLOCATION={db_location} PTSTATE={db_state}"
            )
    finally:
        conn.close()

    return data
