"""
dxc.py — DXC Technology Fieldglass timesheet extractor.

Input   : A single PDF (Fieldglass portal monthly timesheet).
Format  : Multi-page PDF with weekly grids showing daily hours.
          All pages are sent to the LLM in ONE call.

Public API:
  extract_from_bytes(file_bytes, filename, client_name) -> dict
  extract_from_path(file_path, client_name)             -> dict
  extract_from_multi_bytes(files, client_name)          -> dict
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


# ── Prompt ────────────────────────────────────────────────────────────────────

def _build_prompt() -> str:
    return get_prompt("dxc", schema=json.dumps(OUTPUT_SCHEMA, indent=2))


# ── PDF rendering ─────────────────────────────────────────────────────────────

def _render_pdf(pdf_bytes: bytes) -> list[tuple[str, str]]:
    """Render every page of a PDF to base64 JPEG. Returns list of (b64, media_type)."""
    doc    = fitz.open(stream=pdf_bytes, filetype="pdf")
    mat    = fitz.Matrix(2.5, 2.5)
    result = []
    for i, page in enumerate(doc):
        pix = page.get_pixmap(matrix=mat, alpha=False)
        b64 = base64.standard_b64encode(pix.tobytes("jpeg", jpg_quality=85)).decode("utf-8")
        result.append((b64, "image/jpeg"))
        logger.info("[DXC] Rendered page %d: %dx%d px", i + 1, pix.width, pix.height)
    doc.close()
    if not result:
        raise RuntimeError("PDF has no pages.")
    return result


# ── Bedrock call ──────────────────────────────────────────────────────────────

def _call_bedrock(images: list[tuple[str, str]]) -> dict:
    """Send all page images in a single Bedrock call and return parsed JSON."""
    content = []
    for i, (b64, media_type) in enumerate(images):
        content.append({
            "image": {
                "format": media_type.split("/")[1],
                "source": {"bytes": base64.standard_b64decode(b64)},
            }
        })
        content.append({"text": f"[Page {i + 1} of {len(images)}]"})
    content.append({"text": _build_prompt() + CONFIDENCE_INSTRUCTION})

    logger.info("[DXC] Sending %d page(s) to Bedrock in one call", len(images))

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
            logger.warning("[DXC] Bedrock attempt %d failed: %s — retrying in %ds", attempt, exc, wait)
            time.sleep(wait)
    else:
        raise RuntimeError(f"Bedrock failed after 3 attempts: {last_err}") from last_err

    if "```json" in raw:
        raw = raw.split("```json")[1].split("```")[0].strip()
    elif "```" in raw:
        raw = raw.split("```")[1].split("```")[0].strip()

    return json.loads(raw)


# ── Post-processing ───────────────────────────────────────────────────────────

def _normalize_name(name: str) -> str:
    """
    DXC Fieldglass stores names as "Lastname, Firstname".
    Convert to "Firstname Lastname" for employee_master vector search.
    If no comma, return as-is.
    """
    if "," in name:
        last, first = name.split(",", 1)
        return f"{first.strip()} {last.strip()}"
    return name


def _postprocess(output: dict) -> dict:
    """Stamp employee fields (EmployeeCode, ClientEmployeeCode, DOJ, DOS) from DB."""
    dp = output.setdefault("daily_payload", {})

    # Move top-level employee_name into daily_payload so the stamper can find it
    if not dp.get("EmployeeName"):
        dp["EmployeeName"] = (
            str(output.get("employee_name") or "")
            or str(output.get("worker") or "")
        ).strip()

    # Normalize "Lastname, Firstname" → "Firstname Lastname" for DB lookup
    raw_name = dp.get("EmployeeName", "")
    dp["EmployeeName"] = _normalize_name(raw_name)

    # Ensure stamper-writable fields exist (stamper will overwrite with DB values)
    dp.setdefault("EmployeeCode",       "")
    dp.setdefault("ClientEmployeeCode", "")
    dp.setdefault("DOJ",                "")
    dp.setdefault("DOS",                "")

    # Call stamper — fills EmployeeCode, ClientEmployeeCode, DOJ, DOS from employee_master
    stamp_employee_fields(output, "DXC Technology")

    # Log what the stamper resolved
    logger.info(
        "[DXC] Stamped → EmployeeCode=%s  ClientEmployeeCode=%s  DOJ=%s  DOS=%s",
        dp.get("EmployeeCode"),
        dp.get("ClientEmployeeCode"),
        dp.get("DOJ"),
        dp.get("DOS"),
    )

    # DXC never has explicit holidays — force to 0
    dp["H"] = "0"

    # Remove summary if LLM included it — not used for DXC
    output.pop("summary", None)

    return output


def _save_debug(output: dict, label: str) -> None:
    try:
        out_dir  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "claude_outputs")
        os.makedirs(out_dir, exist_ok=True)
        ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        out_path = os.path.join(out_dir, f"dxc_{label}_{ts}.json")
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(output, f, indent=2, ensure_ascii=False)
        logger.info("[DXC] Output saved → %s", out_path)
    except Exception as exc:
        logger.warning("[DXC] Could not save output: %s", exc)


# ── Public entry points ───────────────────────────────────────────────────────

def extract_from_path(file_path: str, client_name: str = "DXC Technology") -> dict:
    ext = os.path.splitext(file_path)[1].lower()
    if ext != ".pdf":
        raise ValueError(f"DXC extractor expects .pdf, got '{ext}'")
    with open(file_path, "rb") as f:
        file_bytes = f.read()
    return extract_from_bytes(file_bytes, os.path.basename(file_path), client_name)


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str = "DXC Technology") -> dict:
    ext = os.path.splitext(filename)[1].lower()
    if ext != ".pdf":
        raise ValueError(f"DXC extractor expects .pdf, got '{ext}'")

    logger.info("[DXC] Processing PDF: %s", filename)

    images = _render_pdf(file_bytes)

    logger.info("[DXC] LLM call starting — %d page(s)", len(images))
    llm_output = _call_bedrock(images)
    logger.info("[DXC] LLM call complete — stamping employee fields")

    output = _postprocess(llm_output)
    _save_debug(output, os.path.splitext(filename)[0])
    return output


def extract_from_multi_bytes(
    files: list[tuple[bytes, str]],
    client_name: str = "DXC Technology",
) -> dict:
    """
    Multiple attachments → all pages merged into ONE Bedrock call.
    Returns a single dict (DXC timesheets are one employee per submission).
    """
    all_images: list[tuple[str, str]] = []

    for file_bytes, filename in files:
        ext = os.path.splitext(filename)[1].lower()
        if ext != ".pdf":
            logger.warning("[DXC] Skipping unsupported attachment '%s'", filename)
            continue
        imgs = _render_pdf(file_bytes)
        all_images.extend(imgs)
        logger.info("[DXC] Loaded '%s' → %d page(s) (total: %d)", filename, len(imgs), len(all_images))

    if not all_images:
        raise ValueError("No supported PDF attachments found for DXC extraction.")

    logger.info("[DXC] Sending %d total page(s) to ONE Bedrock call", len(all_images))
    llm_output = _call_bedrock(all_images)
    logger.info("[DXC] LLM call complete — stamping employee fields")
    output = _postprocess(llm_output)
    _save_debug(output, "multi")
    return output


# ── CLI entry point ───────────────────────────────────────────────────────────

if __name__ == "__main__":
    import sys
    import pprint

    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")

    if len(sys.argv) < 2:
        print("Usage: python dxc.py <path_to_timesheet.pdf>")
        sys.exit(1)

    pdf_path = sys.argv[1]
    print(f"\n[DXC] Running extraction on: {pdf_path}\n")

    result = extract_from_path(pdf_path)

    print("\n[DXC] Extraction complete. Output:\n")
    pprint.pprint(result)
