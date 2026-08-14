"""
client_resolver.py â€” Resolves a user-typed client name to the canonical
                     client_name stored in employee_master.

Flow:
    1. Embed user input
    2. Vector search â†’ top 5 candidates from employee_master
    3. If top-1 similarity >= 0.75 â†’ return it directly
    4. Else â†’ pass all 5 to LLM â†’ LLM picks the best match (or none)
"""

import os
import json
import boto3
import psycopg2
import psycopg2.extras
from botocore.config import Config

DB_CONFIG = {
    "host":     os.environ.get("PG_HOST",     "localhost"),
    "port":     int(os.environ.get("PG_PORT", "5432")),
    "dbname":   os.environ.get("PG_DB",       "timesheet"),
    "user":     os.environ.get("PG_USER",     "postgres"),
    "password": os.environ.get("PG_PASSWORD", ""),
    "options":  f"-c search_path={os.environ.get('PG_SCHEMA', 'dev')}",
}

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "ap-south-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL", "arn:aws:bedrock:ap-south-1:019398996451:application-inference-profile/03i5rpyxhzwt")
HIGH_SIM_THRESHOLD = 0.75


_embeddings    = None
_bedrock_client = boto3.client(
    "bedrock-runtime",
    region_name=BEDROCK_REGION,
    config=Config(read_timeout=60, connect_timeout=10, retries={"max_attempts": 2}),
)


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
    return _get_embeddings().embed_query(text)


class ClientMatch:
    def __init__(self, client_code: str, client_name: str, similarity: float):
        self.client_code = client_code
        self.client_name = client_name
        self.similarity  = similarity

    def __repr__(self):
        return (f"ClientMatch(code={self.client_code!r}, "
                f"name={self.client_name!r}, sim={self.similarity:.3f})")


# â”€â”€ Shared vector search helper â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def _vector_search(conn, search_terms: list[str], column: str) -> list[dict]:
    """
    Embed each term, search employee_master by `column`, merge results,
    return top-5 distinct client_names sorted by best similarity.
    """
    seen: dict[str, dict] = {}
    for term in search_terms:
        try:
            vec     = _embed(term)
            vec_str = "[" + ",".join(str(v) for v in vec) + "]"
            with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
                cur.execute(
                    f"""
                    SELECT DISTINCT ON (client_name)
                           client_code, client_name, site,
                           1 - ({column} <=> %s::vector) AS similarity
                    FROM   employee_master
                    WHERE  {column} IS NOT NULL
                    ORDER  BY client_name, {column} <=> %s::vector
                    """,
                    (vec_str, vec_str),
                )
                for row in cur.fetchall():
                    r = dict(row)
                    k = r["client_name"]
                    if k not in seen or r["similarity"] > seen[k]["similarity"]:
                        seen[k] = r
        except Exception as e:
            print(f"[CLIENT RESOLVER] _vector_search({column}, '{term}') failed: {e}")
            try:
                conn.rollback()  # clear the aborted transaction so subsequent queries work
            except Exception:
                pass

    return sorted(seen.values(), key=lambda r: r["similarity"], reverse=True)[:5]


# â”€â”€ LLM picker â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def _llm_pick_client(user_input: str, candidates: list[dict]) -> dict | None:
    """Ask Claude to pick the best matching client from the top-5 candidates."""
    lines = "\n".join(
        f"{i+1}. {c['client_name']}  (code={c['client_code']}, sim={c['similarity']:.3f})"
        for i, c in enumerate(candidates)
    )
    prompt = (
        f"A user typed this client name: \"{user_input}\"\n\n"
        f"Which of these database entries best matches it?\n{lines}\n\n"
        f"Reply with ONLY the number (1â€“{len(candidates)}), "
        f"or 0 if none is a reasonable match. No explanation."
    )
    try:
        response = _bedrock_client.converse(
            modelId=BEDROCK_MODEL,
            messages=[{"role": "user", "content": [{"text": prompt}]}],
            inferenceConfig={"maxTokens": 10},
        )
        answer = response["output"]["message"]["content"][0]["text"].strip()
        idx = int(answer)
        if 1 <= idx <= len(candidates):
            chosen = candidates[idx - 1]
            print(f"[CLIENT RESOLVER] LLM picked #{idx}: '{chosen['client_name']}'")
            return chosen
        print(f"[CLIENT RESOLVER] LLM returned 0 â€” no match for '{user_input}'")
        return None
    except Exception as e:
        print(f"[CLIENT RESOLVER] LLM pick failed ({e}), returning None")
        return None


# â”€â”€ Public API â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

def resolve_client(user_input: str) -> ClientMatch | None:
    if not user_input or not user_input.strip():
        return None

    try:
        conn = _get_connection()
    except Exception as e:
        print(f"[CLIENT RESOLVER] DB connection failed: {e}")
        return None

    search_terms = [user_input.strip()]

    try:
        # â”€â”€ STEP 1: client_name_embedding search â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
        match = _vector_search(conn, search_terms, column="client_name_embedding")
        if match:
            top = match[0]
            print(f"[CLIENT RESOLVER] client_name top-5 for '{user_input}':")
            for i, c in enumerate(match):
                print(f"  {i+1}. {c['client_name']} (sim={c['similarity']:.3f})")

            if top["similarity"] >= HIGH_SIM_THRESHOLD:
                print(f"[CLIENT RESOLVER] High-confidence: '{top['client_name']}'")
                return ClientMatch(str(top["client_code"]), top["client_name"], float(top["similarity"]))

            print(f"[CLIENT RESOLVER] Low confidence ({top['similarity']:.3f}), asking LLMâ€¦")
            chosen = _llm_pick_client(user_input, match)
            if chosen:
                return ClientMatch(str(chosen["client_code"]), chosen["client_name"], float(chosen["similarity"]))

        # â”€â”€ STEP 2: site_embedding search (LLM returned None) â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
        print(f"[CLIENT RESOLVER] Trying site_embedding search for '{user_input}'â€¦")
        site_match = _vector_search(conn, search_terms, column="site_embedding")
        if site_match:
            print(f"[CLIENT RESOLVER] Site top-5 for '{user_input}':")
            for i, c in enumerate(site_match):
                print(f"  {i+1}. client={c['client_name']}  site={c.get('site','')}  sim={c['similarity']:.3f}")

            st = site_match[0]
            if st["similarity"] >= HIGH_SIM_THRESHOLD:
                print(f"[CLIENT RESOLVER] Site high-confidence: '{st['client_name']}'")
                return ClientMatch(str(st["client_code"]), st["client_name"], float(st["similarity"]))

            sc = _llm_pick_client(user_input, site_match)
            if sc:
                return ClientMatch(str(sc["client_code"]), sc["client_name"], float(sc["similarity"]))

        # â”€â”€ STEP 3: ILIKE fallback â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            row = None
            for term in search_terms:
                cur.execute(
                    "SELECT client_code, client_name FROM employee_master "
                    "WHERE client_name ILIKE %s LIMIT 1",
                    (f"%{term}%",),
                )
                row = cur.fetchone()
                if row:
                    break
            if not row:
                for word in [w for w in user_input.strip().split() if len(w) >= 3]:
                    cur.execute(
                        "SELECT client_code, client_name FROM employee_master "
                        "WHERE client_name ILIKE %s LIMIT 1",
                        (f"%{word}%",),
                    )
                    row = cur.fetchone()
                    if row:
                        break

        if row:
            print(f"[CLIENT RESOLVER] ILIKE match '{user_input}' â†’ '{row['client_name']}'")
            return ClientMatch(str(row["client_code"]), row["client_name"], 0.5)

        print(f"[CLIENT RESOLVER] No match for '{user_input}'")
        return None

    finally:
        conn.close()
