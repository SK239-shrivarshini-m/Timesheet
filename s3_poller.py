"""
s3_poller.py — Poll S3 for timesheet PDFs and route to the correct extractor.

S3 bucket structure:
    shellkode-ts-automation/{YYYY_MM}/{client_name}/{filename.pdf}
    e.g. shellkode-ts-automation/2026_07/dxc/timesheet_HPTS02907013.pdf

Flow:
  1. Create s3_documents table if it doesn't exist
  2. List month folders in S3 (previous month)
  3. For each client folder inside that month → list PDFs
  4. Check s3_documents table — skip if filename already exists
  5. If new → route to the matching extractor
  6. Insert a row into s3_documents to mark as processed

Run:
  python s3_poller.py              # all clients, previous month
  python s3_poller.py dxc          # only folders matching "dxc"
"""

import json
import logging
import os
import sys
from datetime import datetime, timedelta

import boto3
import psycopg2
import psycopg2.extras
from dotenv import load_dotenv

load_dotenv()
logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")
logger = logging.getLogger(__name__)

# ── Config ────────────────────────────────────────────────────────────────────

S3_BUCKET  = os.environ.get("S3_POLL_BUCKET", "shellkode-ts-automation")
AWS_REGION = os.environ.get("AWS_REGION", "us-east-1")

DB_CONFIG = {
    "host":     os.environ.get("PG_HOST",     "localhost"),
    "port":     int(os.environ.get("PG_PORT", "5432")),
    "dbname":   os.environ.get("PG_DB",       "timesheet"),
    "user":     os.environ.get("PG_USER",     "postgres"),
    "password": os.environ.get("PG_PASSWORD", ""),
    "options":  f"-c search_path={os.environ.get('PG_SCHEMA', 'dev')}",
}

# S3 folder fragment → extractor module name
EXTRACTOR_MAP = {
    "dxc":       "dxc",
    "scb":"scb"
}

# ── S3 ────────────────────────────────────────────────────────────────────────

_s3 = None

def _s3_client():
    global _s3
    if _s3 is None:
        _s3 = boto3.client("s3", region_name=AWS_REGION)
    return _s3


def _previous_month() -> str:
    """Return YYYY_MM for the previous calendar month (matches S3 folder naming)."""
    first_of_this_month = datetime.utcnow().replace(day=1)
    last_month = first_of_this_month - timedelta(days=1)
    return last_month.strftime("%Y_%m")


def list_client_folders(month_prefix: str) -> list[str]:
    """
    List client sub-folders inside a month prefix.
    e.g. '2026_07/' → ['2026_07/dxc', '2026_07/hitachi']
    """
    prefix = month_prefix.rstrip("/") + "/"
    resp = _s3_client().list_objects_v2(Bucket=S3_BUCKET, Prefix=prefix, Delimiter="/")
    return [p["Prefix"].rstrip("/") for p in resp.get("CommonPrefixes", [])]


def list_pdfs(prefix: str) -> list[str]:
    """List all PDF keys under a prefix (checks S3 fresh every call)."""
    prefix = prefix.rstrip("/") + "/"
    paginator = _s3_client().get_paginator("list_objects_v2")
    keys = []
    for page in paginator.paginate(Bucket=S3_BUCKET, Prefix=prefix):
        for obj in page.get("Contents", []):
            if obj["Key"].lower().endswith(".pdf"):
                keys.append(obj["Key"])
    return keys


def download_pdf(s3_key: str) -> bytes:
    return _s3_client().get_object(Bucket=S3_BUCKET, Key=s3_key)["Body"].read()


# ── DB ────────────────────────────────────────────────────────────────────────

def _db_conn():
    return psycopg2.connect(**DB_CONFIG)


def ensure_s3_documents_table():
    """Create s3_documents table if it doesn't exist."""
    with _db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("""
                CREATE TABLE IF NOT EXISTS s3_documents (
                    id          SERIAL PRIMARY KEY,
                    client_name TEXT        NOT NULL DEFAULT '',
                    month       TEXT        NOT NULL DEFAULT '',
                    filename    TEXT        NOT NULL DEFAULT '',
                    s3_key      TEXT        NOT NULL UNIQUE,
                    status      TEXT        NOT NULL DEFAULT 'processed',
                    created_at  TIMESTAMP   NOT NULL DEFAULT NOW()
                )
            """)
        conn.commit()
    logger.info("[DB] s3_documents table ready.")


def is_already_in_s3_documents(s3_key: str) -> bool:
    """Return True if this s3_key already exists in s3_documents (any status)."""
    with _db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                "SELECT 1 FROM s3_documents WHERE s3_key = %s LIMIT 1",
                (s3_key,)
            )
            return cur.fetchone() is not None


def insert_s3_document(client_name: str, month: str, filename: str, s3_key: str, status: str = "processed"):
    """Mark a file in s3_documents with the given status."""
    with _db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("""
                INSERT INTO s3_documents (client_name, month, filename, s3_key, status)
                VALUES (%s, %s, %s, %s, %s)
                ON CONFLICT (s3_key) DO UPDATE SET status = EXCLUDED.status
            """, (client_name, month, filename, s3_key, status))
        conn.commit()
    logger.info("[DB] s3_documents ← %s (status=%s)", s3_key, status)


# ── Extractor routing ─────────────────────────────────────────────────────────

def _resolve_extractor(client_folder: str) -> str | None:
    name = client_folder.lower()
    for fragment, module in EXTRACTOR_MAP.items():
        if fragment in name:
            return module
    return None


def _run_extractor(module_name: str, pdf_bytes: bytes, filename: str) -> dict:
    import importlib
    mod    = importlib.import_module(module_name)
    result = mod.extract_from_bytes(pdf_bytes, filename)
    if isinstance(result, list):
        result = result[0] if result else {}
    return result


def _push_to_api(records: list[dict], filename: str) -> bool:
    """
    Push extracted records to Shell API via main._post_daily.
    On success, shell_daily_log and timesheet_records are written automatically
    inside _post_daily → insert_shell_daily_log → insert_timesheet_record_from_shell_log.
    msg_id is passed as None so the FK on emails(msg_id) is not violated.
    """
    import main as main_module
    try:
        token = main_module._get_token()
    except Exception as exc:
        logger.error("[PUSH] Auth failed: %s", exc)
        return False

    try:
        # msg_id=None — S3-sourced files have no emails row
        success = main_module._post_daily(records, token, msg_id=None)
        if success:
            logger.info("[PUSH] API push succeeded for %s", filename)
        else:
            logger.error("[PUSH] API push failed for %s", filename)
        return success
    except Exception as exc:
        logger.error("[PUSH] Exception pushing %s: %s", filename, exc)
        return False


# ── Poll ──────────────────────────────────────────────────────────────────────

def poll(client_filter: str = "") -> dict:
    """
    Poll S3 bucket for the previous month and process any new PDFs.

    S3 layout expected:
        {YYYY_MM}/{client_name}/{filename.pdf}

    Args:
        client_filter: optional string — only process matching client folders.

    Returns:
        Summary dict: { client_name: {found, processed, skipped, errors} }
    """
    # Always ensure the table exists before polling
    ensure_s3_documents_table()

    target_month = _previous_month()
    logger.info("[POLL] Bucket: %s  |  Month: %s", S3_BUCKET, target_month)

    # Step 1 — list client folders inside the month prefix (fresh S3 call)
    client_folders = list_client_folders(target_month)
    if not client_folders:
        logger.warning("[POLL] No client folders found under '%s/'", target_month)
        return {}

    logger.info("[POLL] Client folders found: %s", client_folders)
    summary = {}

    for folder_key in client_folders:
        # folder_key = "2026_07/dxc"
        client_name = folder_key.split("/")[-1]   # "dxc"

        if client_filter and client_filter.lower() not in client_name.lower():
            continue

        extractor_module = _resolve_extractor(client_name)
        if not extractor_module:
            logger.info("[POLL] No extractor for '%s' — skipping", client_name)
            continue

        # Step 2 — list PDFs for this client/month (fresh S3 call every time)
        pdf_keys = list_pdfs(folder_key)
        if not pdf_keys:
            logger.info("[POLL] No PDFs under %s", folder_key)
            summary[client_name] = {"found": 0, "processed": 0, "skipped": 0, "errors": 0}
            continue

        logger.info("[POLL] %s → %d PDF(s) found", client_name, len(pdf_keys))
        processed = skipped = errors = 0

        for s3_key in pdf_keys:
            filename = s3_key.split("/")[-1]

            # Step 3 — check s3_documents table (dedup by s3_key)
            if is_already_in_s3_documents(s3_key):
                logger.info("[POLL] Already processed: %s — skipping", filename)
                skipped += 1
                continue

            # Step 4 — download from S3
            try:
                pdf_bytes = download_pdf(s3_key)
                logger.info("[POLL] Downloaded: %s (%d bytes)", filename, len(pdf_bytes))
            except Exception as exc:
                logger.error("[POLL] Download failed for %s: %s", s3_key, exc)
                errors += 1
                continue

            # Step 5 — route to extractor
            logger.info("[POLL] Routing '%s' → %s extractor", filename, extractor_module)
            try:
                extracted = _run_extractor(extractor_module, pdf_bytes, filename)
            except Exception as exc:
                logger.error("[POLL] Extraction failed for %s: %s", filename, exc)
                insert_s3_document(client_name, target_month, filename, s3_key, status="error")
                errors += 1
                continue

            # Step 6 — push extracted JSON to Shell API via main._post_daily
            push_ok = _push_to_api([extracted], filename)
            if not push_ok:
                logger.error("[POLL] API push failed for %s — marking as error", filename)
                insert_s3_document(client_name, target_month, filename, s3_key, status="error")
                errors += 1
                continue

            # Step 7 — mark as processed in s3_documents
            insert_s3_document(client_name, target_month, filename, s3_key, status="processed")
            processed += 1

        summary[client_name] = {
            "found":     len(pdf_keys),
            "processed": processed,
            "skipped":   skipped,
            "errors":    errors,
        }

    return summary


# ── CLI ───────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import pprint
    client_filter = sys.argv[1] if len(sys.argv) > 1 else ""
    if client_filter:
        logger.info("[POLL] Client filter: %s", client_filter)

    result = poll(client_filter)
    print("\n── Poll Summary ──")
    pprint.pprint(result)
