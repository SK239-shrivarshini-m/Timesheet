import base64
import json
import logging
import os
import tempfile
import datetime
import time

import boto3
import fitz  # PyMuPDF
from botocore.config import Config

from constants import CONFIDENCE_INSTRUCTION
from prompt_loader import get_prompt

logger = logging.getLogger(__name__)

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "ap-south-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL", "arn:aws:bedrock:ap-south-1:019398996451:application-inference-profile/03i5rpyxhzwt")

_bedrock_client = boto3.client(
    "bedrock-runtime",
    region_name=BEDROCK_REGION,
    config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
)

# ── Prompt (loaded from prompts.yaml) ─────────────────────────────────────────

def _get_virtusa_prompt() -> str:
    return get_prompt("virtusa")


# ── Image loading (handles PDF, JPEG, PNG screenshots) ───────────────────────

def _load_images(file_path: str) -> list:
    """
    Returns list of (base64_str, media_type) tuples.
    Supports .pdf (rendered via PyMuPDF) and image files (.png, .jpg, .jpeg, .webp).
    """
    ext = os.path.splitext(file_path)[1].lower()

    if ext == ".pdf":
        doc    = fitz.open(file_path)
        mat    = fitz.Matrix(2.0, 2.0)
        result = []
        for i, page in enumerate(doc):
            pix = page.get_pixmap(matrix=mat, alpha=False)
            b64 = base64.standard_b64encode(pix.tobytes("jpeg", jpg_quality=85)).decode("utf-8")
            result.append((b64, "image/jpeg"))
            logger.info("Rendered PDF page %d: %dx%d px", i + 1, pix.width, pix.height)
        doc.close()
        if not result:
            raise RuntimeError(f"No pages found in PDF: {file_path}")
        return result

    # Image file — read directly
    fmt_map = {".png": "image/png", ".jpg": "image/jpeg",
               ".jpeg": "image/jpeg", ".webp": "image/webp"}
    media_type = fmt_map.get(ext, "image/jpeg")
    with open(file_path, "rb") as f:
        b64 = base64.standard_b64encode(f.read()).decode("utf-8")
    logger.info("Loaded image: %s (%s)", os.path.basename(file_path), media_type)
    return [(b64, media_type)]


# ── Bedrock call ──────────────────────────────────────────────────────────────

def _call_bedrock(page_images: list) -> dict:
    content = []
    for i, (b64, media_type) in enumerate(page_images):
        content.append({
            "image": {
                "format": media_type.split("/")[1],
                "source": {"bytes": base64.standard_b64decode(b64)},
            }
        })
        content.append({"text": f"[Screenshot {i + 1} of {len(page_images)}]"})
    content.append({"text": _get_virtusa_prompt() + CONFIDENCE_INSTRUCTION})

    logger.info("Sending %d image(s) to Bedrock (%s)", len(page_images), BEDROCK_MODEL)

    last_err = None
    for attempt in range(1, 4):
        try:
            response = _bedrock_client.converse(
                modelId=BEDROCK_MODEL,
                messages=[{"role": "user", "content": content}],
                inferenceConfig={"maxTokens": 4096},
            )
            raw = response["output"]["message"]["content"][0]["text"]
            break
        except Exception as e:
            last_err = e
            wait = attempt * 10
            logger.warning("Bedrock attempt %d failed: %s — retrying in %ds", attempt, e, wait)
            time.sleep(wait)
    else:
        raise RuntimeError(f"Bedrock failed after 3 attempts: {last_err}") from last_err

    if "```json" in raw:
        raw = raw.split("```json")[1].split("```")[0].strip()
    elif "```" in raw:
        raw = raw.split("```")[1].split("```")[0].strip()

    return json.loads(raw)


# ── Summary recomputation ─────────────────────────────────────────────────────

def _recompute_summary(month_entries: list) -> dict:
    payable_days    = 0
    total_holidays  = 0
    total_week_offs = 0
    total_pl_cl     = 0
    total_co        = 0

    for rec in month_entries:
        status = (rec.get("status") or "").strip()

        if status == "WO":
            total_week_offs += 1
        elif status == "H":
            total_holidays += 1
        elif status == "PL":
            total_pl_cl += 1
        elif status == "PL+4":
            total_pl_cl  += 0.5
            payable_days += 0.5
        elif status == "CO":
            total_co += 1
        elif status == "CO+4":
            total_co     += 0.5
            payable_days += 0.5
        elif "+" in status:
            payable_days += 0.5
            leave = status.split("+", 1)[0]
            if leave in ("PL", "CL"):
                total_pl_cl += 0.5
            elif leave == "CO":
                total_co += 0.5
        elif status.replace(".", "", 1).isdigit() and float(status) > 0:
            payable_days += 1

    return {
        "total_payable_days": payable_days,
        "total_co":           total_co,
        "total_pl_cl":        total_pl_cl,
        "total_holidays":     total_holidays,
        "total_week_offs":    total_week_offs,
    }


# ── Public entry points ───────────────────────────────────────────────────────

def extract_from_path(file_path: str, client_name: str = "Virtusa") -> dict:
    ext = os.path.splitext(file_path)[1].lower()
    if ext not in (".pdf", ".png", ".jpg", ".jpeg", ".webp"):
        raise ValueError(f"Virtusa extractor supports .pdf/.png/.jpg/.jpeg/.webp, got '{ext}'")
    images = _load_images(file_path)
    output = _call_bedrock(images)
    output["employee_code"]        = ""
    output["client_employee_code"] = ""
    output["DOJ"]                  = ""
    output["summary"] = _recompute_summary(output.get("month_entries") or [])
    return output


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str = "Virtusa") -> dict:
    ext = os.path.splitext(filename)[1].lower()
    if ext not in (".pdf", ".png", ".jpg", ".jpeg", ".webp"):
        raise ValueError(f"Virtusa extractor supports .pdf/.png/.jpg/.jpeg/.webp, got '{ext}'")

    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name

    try:
        images = _load_images(tmp_path)
        output = _call_bedrock(images)
        output["employee_code"]        = ""
        output["client_employee_code"] = ""
        output["DOJ"]                  = ""
        output["summary"] = _recompute_summary(output.get("month_entries") or [])

        try:
            out_dir  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "claude_outputs")
            os.makedirs(out_dir, exist_ok=True)
            ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            out_path = os.path.join(out_dir, f"virtusa_{ts}.json")
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(output, f, indent=2, ensure_ascii=False)
            logger.info("Virtusa output saved -> %s", out_path)
        except Exception as e:
            logger.warning("Could not save output: %s", e)

        return output

    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass


def extract_from_multi_bytes(
    files: list[tuple[bytes, str]],
    client_name: str = "Virtusa",
) -> dict:
    """
    Called by email_processor when the Virtusa email has multiple attachments
    (e.g. multiple weekly PPM screenshots: Week1.jpg, Week2.jpg, Week3.jpg …).

    Each file is ONE weekly screenshot — extracted individually (one Bedrock call
    per file) and returned as a LIST of weekly records. weekly_merger.py then
    combines them into a complete monthly record.

    This matches the design of weekly_merger: one extractor call per week,
    merger handles combining. Sending all weeks in one call produces wrong output
    because the prompt is designed for a single week (7 days).

    Args:
        files: list of (file_bytes, filename) — one tuple per attachment.
        client_name: resolved client name.

    Returns:
        List of weekly attendance dicts (one per file), each with 7 day entries.
    """
    results = []
    for file_bytes, filename in files:
        ext = os.path.splitext(filename)[1].lower()
        if ext not in (".pdf", ".png", ".jpg", ".jpeg", ".webp"):
            logger.warning(
                "[VIRTUSA] Skipping unsupported attachment '%s' (ext='%s')",
                filename, ext,
            )
            continue
        logger.info("[VIRTUSA] Processing attachment: %s", filename)
        record = extract_from_bytes(file_bytes, filename, client_name)
        results.append(record)
        logger.info(
            "[VIRTUSA] '%s' → %d entries extracted",
            filename, len(record.get("month_entries") or []),
        )

    if not results:
        raise ValueError("No supported image attachments found for Virtusa extraction.")

    logger.info("[VIRTUSA] %d weekly record(s) extracted — weekly_merger will combine", len(results))
    return results
