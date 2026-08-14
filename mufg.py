import base64
import datetime
import json
import logging
import os
import tempfile

import boto3
import fitz  # PyMuPDF
from botocore.config import Config

from constants import CONFIDENCE_INSTRUCTION
from prompt_loader import get_prompt
from schema import OUTPUT_SCHEMA

logger = logging.getLogger(__name__)

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "ap-south-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL", "arn:aws:bedrock:ap-south-1:019398996451:application-inference-profile/03i5rpyxhzwt")

_bedrock_client = boto3.client(
    "bedrock-runtime",
    region_name=BEDROCK_REGION,
    config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
)

# -- Prompt loaded from prompts.yaml via prompt_loader --


# ── PDF -> rendered images ────────────────────────────────────────────────────

def _pdf_to_rendered_images(pdf_path: str) -> list:
    """Render each page as JPEG at 2.5x — important for reading small table values."""
    doc    = fitz.open(pdf_path)
    mat    = fitz.Matrix(2.5, 2.5)
    result = []
    for i, page in enumerate(doc):
        pix = page.get_pixmap(matrix=mat, alpha=False)
        b64 = base64.standard_b64encode(pix.tobytes("jpeg", jpg_quality=85)).decode("utf-8")
        result.append((b64, "image/jpeg"))
        logger.info("Rendered page %d: %dx%d px", i + 1, pix.width, pix.height)
    doc.close()
    if not result:
        raise RuntimeError(f"No pages found in PDF: {pdf_path}")
    return result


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
        content.append({"text": f"[Page {i + 1} of {len(page_images)}]"})
    prompt = get_prompt("mufg", schema=json.dumps(OUTPUT_SCHEMA, indent=2))
    content.append({"text": prompt + CONFIDENCE_INSTRUCTION})

    logger.info("Sending %d image(s) to Bedrock (%s)", len(page_images), BEDROCK_MODEL)
    response = _bedrock_client.converse(
        modelId=BEDROCK_MODEL,
        messages=[{"role": "user", "content": content}],
        inferenceConfig={"maxTokens": 8192},
    )
    raw = response["output"]["message"]["content"][0]["text"]

    if "```json" in raw:
        raw = raw.split("```json")[1].split("```")[0].strip()
    elif "```" in raw:
        raw = raw.split("```")[1].split("```")[0].strip()

    return json.loads(raw)


# ── Full-month validation ─────────────────────────────────────────────────────

def _validate_full_month(output: dict) -> None:
    dp = output.get("daily_payload", {})
    attr_keys = [k for k in dp if k.startswith("ATTRIBUTE_")]

    if not attr_keys:
        raise ValueError(
            "No entries found. Please upload a complete MUFG monthly attendance sheet."
        )

    real_statuses = {"9", "H", "CO", "PL+4", "WO", "PL"}
    if not any(dp[k] in real_statuses for k in attr_keys):
        raise ValueError(
            "No valid attendance data found. Please upload a complete monthly attendance sheet."
        )


# ── Main pipeline ─────────────────────────────────────────────────────────────

def _process(pdf_path: str) -> dict:
    page_images = _pdf_to_rendered_images(pdf_path)
    output      = _call_bedrock(page_images)

    # Always wipe DB-sourced fields — stamper fills these from employee_master
    output["employee_code"] = ""
    output["DOJ"]           = ""

    _validate_full_month(output)
    return output


# ── Public entry points ───────────────────────────────────────────────────────

def extract_from_path(file_path: str, client_name: str = "MUFG Bank") -> dict:
    ext = os.path.splitext(file_path)[1].lower()
    if ext != ".pdf":
        raise ValueError(f"MUFG extractor only supports .pdf, got '{ext}'")
    return _process(file_path)


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str = "MUFG Bank") -> dict:
    ext = os.path.splitext(filename)[1].lower()
    if ext != ".pdf":
        raise ValueError(f"MUFG extractor only supports .pdf, got '{ext}'")

    with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name

    try:
        output = _process(tmp_path)

        try:
            out_dir  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "claude_outputs")
            os.makedirs(out_dir, exist_ok=True)
            ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            out_path = os.path.join(out_dir, f"mufg_{ts}.json")
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(output, f, indent=2, ensure_ascii=False)
            logger.info("MUFG output saved -> %s", out_path)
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
    client_name: str = "MUFG Bank",
) -> dict:
    """
    Called by email_processor when the MUFG email has multiple PDF attachments
    (e.g. one PDF per employee, or a split attendance sheet across pages).

    ALL PDFs are rendered to images and sent together in ONE Bedrock call so
    the LLM sees the complete attendance sheet at once.

    Args:
        files: list of (file_bytes, filename) — one tuple per attachment.
        client_name: resolved client name (unused beyond logging).

    Returns:
        Single attendance dict with month_entries covering all dates visible
        across all attachments.
    """
    tmp_paths  = []
    all_images = []

    try:
        for file_bytes, filename in files:
            ext = os.path.splitext(filename)[1].lower()
            if ext != ".pdf":
                logger.warning(
                    "[MUFG] Skipping unsupported attachment '%s' (ext='%s') — only .pdf supported",
                    filename, ext,
                )
                continue
            with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
                tmp.write(file_bytes)
                tmp_paths.append(tmp.name)

            imgs = _pdf_to_rendered_images(tmp_paths[-1])
            all_images.extend(imgs)
            logger.info(
                "[MUFG] Loaded '%s' → %d page(s) (running total: %d)",
                filename, len(imgs), len(all_images),
            )

        if not all_images:
            raise ValueError("No supported PDF attachments found for MUFG extraction.")

        logger.info(
            "[MUFG] Sending %d page image(s) from %d file(s) to ONE Bedrock call",
            len(all_images), len(files),
        )

        output = _call_bedrock(all_images)
        output["employee_code"] = ""
        output["DOJ"]           = ""
        _validate_full_month(output)

        # Save debug output
        try:
            out_dir  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "claude_outputs")
            os.makedirs(out_dir, exist_ok=True)
            ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            out_path = os.path.join(out_dir, f"mufg_multi_{ts}.json")
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(output, f, indent=2, ensure_ascii=False)
            logger.info("[MUFG] Multi-file output saved -> %s", out_path)
        except Exception as e:
            logger.warning("[MUFG] Could not save output: %s", e)

        return output

    finally:
        for p in tmp_paths:
            try:
                os.unlink(p)
            except Exception:
                pass
