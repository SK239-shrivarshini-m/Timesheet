"""
fis.py — FIS Global Business Solutions timesheet extractor.

Input   : A .zip attachment containing one or more PDF timesheets.
          Each PDF is a monthly timesheet for one employee.
Format  : FIS portal PDF — standard monthly grid with daily attendance.
Handling: Non-weekly (full month per PDF). May contain multiple PDFs per zip.
          Each PDF produces one employee record.
          Returns a list of dicts matching the standard extractor contract.

Public API:
  extract_from_bytes(file_bytes, filename, client_name) -> list[dict]
  extract_from_path(file_path, client_name)             -> list[dict]
  extract_from_multi_bytes(files, client_name)          -> list[dict]
  postprocess(record)                                   -> dict
"""

import base64
import json
import logging
import os
import datetime
import time

import boto3
import fitz  # PyMuPDF
from botocore.config import Config

from constants import CONFIDENCE_INSTRUCTION
from employee_stramper import stamp_employee_fields
from schema import OUTPUT_SCHEMA
from prompt_loader import get_prompt

logger = logging.getLogger(__name__)

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "ap-south-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL", "arn:aws:bedrock:ap-south-1:019398996451:application-inference-profile/03i5rpyxhzwt")

_bedrock_client = boto3.client(
    "bedrock-runtime",
    region_name=BEDROCK_REGION,
    config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
)

# ── Prompt ─────────────────────────────────────────────────────────────────────


def _build_fis_prompt() -> str:
    return get_prompt("fis", schema=json.dumps(OUTPUT_SCHEMA, indent=2))


# ── PDF rendering ──────────────────────────────────────────────────────────────

def _render_pdf(pdf_bytes: bytes) -> tuple[list, str]:
    """
    Render all pages of a PDF to base64 JPEG images AND extract raw text.
    Returns (images, raw_text) where images = list of (b64_str, media_type).
    """
    images   = []
    texts    = []
    doc      = fitz.open(stream=pdf_bytes, filetype="pdf")
    mat      = fitz.Matrix(2.5, 2.5)   # 2.5× zoom for clarity

    for i, page in enumerate(doc):
        pix  = page.get_pixmap(matrix=mat, alpha=False)
        b64  = base64.standard_b64encode(pix.tobytes("jpeg", jpg_quality=85)).decode("utf-8")
        images.append((b64, "image/jpeg"))
        texts.append(page.get_text("text"))
        logger.info("[FIS] Rendered page %d: %dx%d px", i + 1, pix.width, pix.height)

    doc.close()
    if not images:
        raise RuntimeError("PDF has no pages.")
    return images, "\n".join(texts)


# ── Bedrock call ───────────────────────────────────────────────────────────────

def _call_bedrock(images: list, raw_text: str) -> dict:
    """Send page images + raw text to Claude and parse the JSON response."""
    content = []
    for i, (b64, media_type) in enumerate(images):
        content.append({
            "image": {
                "format": media_type.split("/")[1],
                "source": {"bytes": base64.standard_b64decode(b64)},
            }
        })
        content.append({"text": f"[Page {i + 1} of {len(images)}]"})

    content.append({"text": f"=== RAW PDF TEXT ===\n{raw_text}\n\n" + _build_fis_prompt() + CONFIDENCE_INSTRUCTION})

    logger.info("[FIS] Calling Bedrock with %d page(s)", len(images))

    last_err = None
    for attempt in range(1, 4):
        try:
            response = _bedrock_client.converse(
                modelId=BEDROCK_MODEL,
                messages=[{"role": "user", "content": content}],
                inferenceConfig={"maxTokens": 8192},
            )
            raw = response["output"]["message"]["content"][0]["text"]
            break
        except Exception as exc:
            last_err = exc
            wait = attempt * 10
            logger.warning("[FIS] Bedrock attempt %d failed: %s — retrying in %ds", attempt, exc, wait)
            time.sleep(wait)
    else:
        raise RuntimeError(f"Bedrock failed after 3 attempts: {last_err}") from last_err

    if "```json" in raw:
        raw = raw.split("```json")[1].split("```")[0].strip()
    elif "```" in raw:
        raw = raw.split("```")[1].split("```")[0].strip()

    return json.loads(raw)

def _postprocess(output: dict) -> dict:
    """Stamp employee fields via stamper, recompute summary, fix H count."""
    stamp_employee_fields(output, "FIS Global")

    # Recompute H count from ATTRIBUTE_N keys and set as string in daily_payload
    dp = output.get("daily_payload", {})
    h_count = sum(1 for k, v in dp.items() if k.startswith("ATTRIBUTE_") and v == "H")
    dp["H"] = str(h_count)

    # LOP count into cumulative_payload
    lop_count = sum(1 for k, v in dp.items() if k.startswith("ATTRIBUTE_") and v == "LOP")
    cp = output.get("cumulative_payload", {})
    cp["CURRENTMONTH_LOP"] = float(lop_count)

    return output


# ── Per-PDF extraction ─────────────────────────────────────────────────────────

def _extract_single_pdf(pdf_bytes: bytes, pdf_name: str) -> dict:
    """Render one PDF, call Bedrock, postprocess and return one record."""
    images, raw_text = _render_pdf(pdf_bytes)
    output = _call_bedrock(images, raw_text)

    # Save debug output
    try:
        out_dir  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "claude_outputs")
        os.makedirs(out_dir, exist_ok=True)
        ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        stem     = os.path.splitext(pdf_name)[0]
        out_path = os.path.join(out_dir, f"fis_{stem}_{ts}.json")
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(output, f, indent=2, ensure_ascii=False)
        logger.info("[FIS] Saved extraction output → %s", out_path)
    except Exception as exc:
        logger.warning("[FIS] Could not save output: %s", exc)

    return _postprocess(output)


# ── Public entry points ────────────────────────────────────────────────────────

def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str = "FIS Global") -> list[dict]:
    """
    Accept a single .pdf. ZIP unpacking is handled upstream by email_processor.
    Always returns a list of records.
    """
    ext = os.path.splitext(filename)[1].lower()
    if ext != ".pdf":
        raise ValueError(f"FIS extractor expects .pdf, got '{ext}'")

    logger.info("[FIS] Processing PDF: %s", filename)
    record = _extract_single_pdf(file_bytes, filename)
    return [record]


def extract_from_path(file_path: str, client_name: str = "FIS Global") -> list[dict]:
    ext = os.path.splitext(file_path)[1].lower()
    if ext != ".pdf":
        raise ValueError(f"FIS extractor expects .pdf, got '{ext}'")
    with open(file_path, "rb") as f:
        file_bytes = f.read()
    return extract_from_bytes(file_bytes, os.path.basename(file_path), client_name)


def extract_from_multi_bytes(files: list, client_name: str = "FIS Global") -> list[dict]:
    """
    Called by email_processor. Handles multiple attachments (zip or pdf).
    Each zip is unpacked; all PDFs are processed individually.
    Returns a flat list of records.
    """
    results = []
    for file_bytes, filename in files:
        logger.info("[FIS] Processing attachment: %s", filename)
        try:
            records = extract_from_bytes(file_bytes, filename, client_name)
            results.extend(records)
        except Exception as exc:
            logger.error("[FIS] Error processing '%s': %s", filename, exc)
    if not results:
        raise ValueError("No records extracted from FIS attachments.")
    return results


def postprocess(record: dict) -> dict:
    """Public hook for post-merge stamping."""
    return _postprocess(record)
