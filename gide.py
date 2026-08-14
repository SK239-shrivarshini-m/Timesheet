"""
gide.py — GI-DE (External) biometric IN-OUT DETAIL report extractor.

Format  : System-generated monthly PDF from the biometric attendance system.
          One PDF covers one full calendar month. May contain multiple employees.
          NOT a portal timesheet — rows contain actual IN/OUT times from the
          biometric reader, with an ABSENT/LEAVE code column.

Public API:
  extract_from_path(file_path, client_name)            -> list[dict] | dict
  extract_from_bytes(file_bytes, filename, client_name) -> list[dict] | dict
  extract_from_multi_bytes(files, client_name)          -> list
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
    return get_prompt("gide", schema=json.dumps(OUTPUT_SCHEMA, indent=2))


# ── PDF helpers ────────────────────────────────────────────────────────────────

def _extract_pdf_text(pdf_path: str) -> str:
    doc  = fitz.open(pdf_path)
    text = "\n".join(page.get_text("text") for page in doc)
    doc.close()
    return text


def _pdf_to_rendered_images(pdf_path: str) -> list:
    doc    = fitz.open(pdf_path)
    mat    = fitz.Matrix(2.5, 2.5)
    result = []
    for i, page in enumerate(doc):
        pix = page.get_pixmap(matrix=mat, alpha=False)
        b64 = base64.standard_b64encode(
            pix.tobytes("jpeg", jpg_quality=85)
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

def _call_bedrock(page_images: list, pdf_text: str) -> list[dict]:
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
            "=== RAW PDF TEXT (use this as primary source for all row values) ===\n\n"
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

    parsed = json.loads(raw)

    if isinstance(parsed, dict):
        return [parsed]
    return parsed


# ── Post-processing ────────────────────────────────────────────────────────────

def _postprocess(records: list[dict]) -> list[dict]:
    out = []
    for rec in records:
        dp = rec.setdefault("daily_payload", {})
        dp["EmployeeCode"]       = ""
        dp["ClientEmployeeCode"] = dp.get("ClientEmployeeCode") or ""
        dp["DOJ"]                = ""
        rec["status"]            = "approved"
        out.append(rec)
    return out


# ── Public entry points ────────────────────────────────────────────────────────

def extract_from_path(file_path: str, client_name: str = "GI-DE") -> list[dict] | dict:
    ext = os.path.splitext(file_path)[1].lower()
    if ext != ".pdf":
        raise ValueError(f"GI-DE extractor only supports .pdf, got '{ext}'")
    pdf_text    = _extract_pdf_text(file_path)
    page_images = _pdf_to_rendered_images(file_path)
    records     = _call_bedrock(page_images, pdf_text)
    return _postprocess(records)


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str = "GI-DE") -> list[dict] | dict:
    ext = os.path.splitext(filename)[1].lower()
    if ext != ".pdf":
        raise ValueError(f"GI-DE extractor only supports .pdf, got '{ext}'")

    with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name

    try:
        pdf_text    = _extract_pdf_text(tmp_path)
        page_images = _pdf_to_rendered_images(tmp_path)
        records     = _call_bedrock(page_images, pdf_text)
        result      = _postprocess(records)

        try:
            out_dir  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "claude_outputs")
            os.makedirs(out_dir, exist_ok=True)
            ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            out_path = os.path.join(out_dir, f"gide_{ts}.json")
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(result, f, indent=2, ensure_ascii=False)
            logger.info("GI-DE output saved -> %s", out_path)
        except Exception as e:
            logger.warning("Could not save output: %s", e)

        return result

    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass


def extract_from_multi_bytes(files: list, client_name: str = "GI-DE") -> list:
    """All attachments sent together in one Bedrock call."""
    tmp_paths  = []
    all_images = []
    all_texts  = []
    try:
        for file_bytes, filename in files:
            ext = os.path.splitext(filename)[1].lower()
            if ext != ".pdf":
                logger.warning("[GIDE] Skipping unsupported attachment '%s'", filename)
                continue
            with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
                tmp.write(file_bytes)
                tmp_paths.append(tmp.name)
            all_images.extend(_pdf_to_rendered_images(tmp_paths[-1]))
            all_texts.append(_extract_pdf_text(tmp_paths[-1]))

        if not all_images:
            raise ValueError("No supported PDF attachments found for GI-DE extraction.")

        logger.info("[GIDE] Sending %d image(s) from %d file(s) in one Bedrock call",
                    len(all_images), len(files))
        combined_text = "\n\n".join(all_texts)
        records = _call_bedrock(all_images, combined_text)
        return _postprocess(records)
    finally:
        for p in tmp_paths:
            try:
                os.unlink(p)
            except Exception:
                pass
