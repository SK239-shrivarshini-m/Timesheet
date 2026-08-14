"""
essilor.py — Essilor Atlas portal timesheet extractor.

Format  : Monthly PDF grid timesheet from the Atlas portal.
          - Day numbers (01–30/31) are COLUMN HEADERS across the top.
          - Project rows show "1" for each worked day.
          - Non-Project Activity rows (Leave, Holiday, Compensatory Off,
            Weekly Off, Loss of Pay) show "1" for each applicable day.
          - Status "CLOSED" or "Closed – TS Approved" = approved.

Public API:
  extract_from_path(file_path, client_name)            -> dict
  extract_from_bytes(file_bytes, filename, client_name) -> dict
  extract_from_multi_bytes(files, client_name)          -> dict
"""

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


def _build_prompt() -> str:
    return get_prompt("essilor", schema=json.dumps(OUTPUT_SCHEMA, indent=2))


# ── PDF helpers ────────────────────────────────────────────────────────────────

def _extract_pdf_text(pdf_path: str) -> str:
    doc  = fitz.open(pdf_path)
    text = "\n".join(page.get_text("text") for page in doc)
    doc.close()
    return text


def _pdf_to_rendered_images(pdf_path: str) -> list:
    doc    = fitz.open(pdf_path)
    mat    = fitz.Matrix(3.0, 3.0)
    result = []
    for i, page in enumerate(doc):
        pix = page.get_pixmap(matrix=mat, alpha=False)
        b64 = base64.standard_b64encode(
            pix.tobytes("jpeg", jpg_quality=90)
        ).decode("utf-8")
        result.append((b64, "image/jpeg"))
        logger.info(
            "Rendered page %d: %dx%d px (%.1f KB)",
            i + 1, pix.width, pix.height, len(b64) * 0.75 / 1024,
        )
    doc.close()
    if not result:
        raise RuntimeError(f"No pages found in PDF: {pdf_path}")
    return result


# ── Bedrock call ───────────────────────────────────────────────────────────────

def _call_bedrock(page_images: list, pdf_text: str) -> dict:
    content = []
    for i, (b64, media_type) in enumerate(page_images):
        content.append({
            "image": {
                "format": media_type.split("/")[1],
                "source": {"bytes": base64.standard_b64decode(b64)},
            }
        })
        content.append({"text": f"[Page {i + 1} of {len(page_images)}]"})

    content.append({
        "text": (
            "=== RAW PDF TEXT (use this as primary source for grid values) ===\n\n"
            + pdf_text
            + "\n\n=== END RAW PDF TEXT ===\n\n"
            + _build_prompt()
            + CONFIDENCE_INSTRUCTION
        )
    })

    logger.info("Sending %d page(s) + raw text to Bedrock (%s)", len(page_images), BEDROCK_MODEL)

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

    # Attempt 1: parse as-is
    try:
        parsed = json.loads(raw)
        if isinstance(parsed, list):
            parsed = parsed[0]
        return parsed
    except json.JSONDecodeError:
        pass

    # Attempt 2: extract the outermost JSON object from mixed-content response
    start = raw.find("{")
    end   = raw.rfind("}")
    if start != -1 and end != -1 and end > start:
        try:
            parsed = json.loads(raw[start : end + 1])
            if isinstance(parsed, list):
                parsed = parsed[0]
            logger.warning("Extracted JSON from mixed LLM response (offset %d:%d)", start, end)
            return parsed
        except json.JSONDecodeError:
            pass

    raise ValueError(f"LLM response is not valid JSON. Raw preview: {raw[:200]!r}")


# ── Full-month validation ──────────────────────────────────────────────────────

def _validate_full_month(output: dict) -> None:
    daily = output.get("daily_payload", {})
    attr_keys = [k for k in daily if k.startswith("ATTRIBUTE_")]
    if not attr_keys:
        raise ValueError(
            "No ATTRIBUTE_N entries extracted from the Atlas timesheet. "
            "Please check the PDF and re-upload."
        )

    fixed_days = daily.get("FIXED_DAYS") or len(attr_keys)
    try:
        fixed_days = int(fixed_days)
    except (TypeError, ValueError):
        fixed_days = len(attr_keys)

    if len(attr_keys) < fixed_days * 0.8:
        raise ValueError(
            f"Expected {fixed_days} ATTRIBUTE_N entries but only got {len(attr_keys)}. "
            "The Atlas timesheet extraction appears incomplete — please re-upload."
        )


# ── Post-processing ────────────────────────────────────────────────────────────

def _postprocess(output: dict) -> dict:
    dp = output.setdefault("daily_payload", {})
    dp["EmployeeCode"]       = ""
    dp["ClientEmployeeCode"] = dp.get("ClientEmployeeCode") or ""
    dp["DOJ"]                = ""
    return output


# ── Main pipeline ──────────────────────────────────────────────────────────────

def _process(pdf_path: str) -> dict:
    pdf_text    = _extract_pdf_text(pdf_path)
    page_images = _pdf_to_rendered_images(pdf_path)
    output      = _call_bedrock(page_images, pdf_text)
    output      = _postprocess(output)
    _validate_full_month(output)
    return output


# ── Public entry points ────────────────────────────────────────────────────────

def extract_from_path(file_path: str, client_name: str = "Essilor") -> dict:
    ext = os.path.splitext(file_path)[1].lower()
    if ext != ".pdf":
        raise ValueError(f"Essilor extractor only supports .pdf, got '{ext}'")
    return _process(file_path)


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str = "Essilor") -> dict:
    ext = os.path.splitext(filename)[1].lower()
    if ext != ".pdf":
        raise ValueError(f"Essilor extractor only supports .pdf, got '{ext}'")

    with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name

    try:
        output = _process(tmp_path)

        try:
            out_dir  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "claude_outputs")
            os.makedirs(out_dir, exist_ok=True)
            ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            out_path = os.path.join(out_dir, f"essilor_{ts}.json")
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(output, f, indent=2, ensure_ascii=False)
            logger.info("Essilor output saved -> %s", out_path)
        except Exception as e:
            logger.warning("Could not save output: %s", e)

        return output

    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass


def extract_from_multi_bytes(files: list, client_name: str = "Essilor") -> dict:
    """All attachments sent together in one Bedrock call."""
    tmp_paths  = []
    all_images = []
    all_texts  = []
    try:
        for file_bytes, filename in files:
            ext = os.path.splitext(filename)[1].lower()
            if ext != ".pdf":
                logger.warning("[ESSILOR] Skipping unsupported attachment '%s'", filename)
                continue
            with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
                tmp.write(file_bytes)
                tmp_paths.append(tmp.name)
            all_images.extend(_pdf_to_rendered_images(tmp_paths[-1]))
            all_texts.append(_extract_pdf_text(tmp_paths[-1]))

        if not all_images:
            raise ValueError("No supported PDF attachments found for Essilor extraction.")

        logger.info("[ESSILOR] Sending %d image(s) from %d file(s) in one Bedrock call",
                    len(all_images), len(files))
        combined_text = "\n\n".join(all_texts)
        output = _call_bedrock(all_images, combined_text)
        output = _postprocess(output)
        return output
    finally:
        for p in tmp_paths:
            try:
                os.unlink(p)
            except Exception:
                pass
