"""
shell.py — Shell India (SAP Fieldglass) timesheet extractor.

Format  : Weekly Fieldglass portal screenshots (one per week, Mon–Sun).
Handling: Weekly client — files are merged by weekly_merger.py into a full
          calendar-month record before download is allowed.

Public API (matches all other client extractors):
  extract_from_path(file_path, client_name) -> dict
  extract_from_bytes(file_bytes, filename, client_name) -> dict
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
from prompt_loader import get_prompt

logger = logging.getLogger(__name__)

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "ap-south-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL", "arn:aws:bedrock:ap-south-1:019398996451:application-inference-profile/03i5rpyxhzwt")

# ── Bedrock client ─────────────────────────────────────────────────────────────

_bedrock_client = boto3.client(
    "bedrock-runtime",
    region_name=BEDROCK_REGION,
    config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
)

# ── Prompt (loaded from prompts.yaml) ─────────────────────────────────────────

def _get_shell_prompt() -> str:
    return get_prompt("shell")




# ── Image loading ─────────────────────────────────────────────────────────────

def _load_images(file_path: str) -> list:
    """Return list of (base64_str, media_type). Supports PDF and image files."""
    ext = os.path.splitext(file_path)[1].lower()

    if ext == ".pdf":
        doc    = fitz.open(file_path)
        mat    = fitz.Matrix(2.5, 2.5)
        result = []
        for i, page in enumerate(doc):
            pix = page.get_pixmap(matrix=mat, alpha=False)
            b64 = base64.standard_b64encode(
                pix.tobytes("jpeg", jpg_quality=85)
            ).decode("utf-8")
            result.append((b64, "image/jpeg"))
            logger.info("Rendered PDF page %d: %dx%d px", i + 1, pix.width, pix.height)
        doc.close()
        if not result:
            raise RuntimeError(f"No pages found in PDF: {file_path}")
        return result

    fmt_map = {
        ".png":  "image/png",
        ".jpg":  "image/jpeg",
        ".jpeg": "image/jpeg",
        ".webp": "image/webp",
    }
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
    content.append({"text": _get_shell_prompt() + CONFIDENCE_INSTRUCTION})

    logger.info(
        "Sending %d image(s) to Bedrock (%s)", len(page_images), BEDROCK_MODEL
    )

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
            logger.warning(
                "Bedrock attempt %d failed: %s — retrying in %ds", attempt, e, wait
            )
            time.sleep(wait)
    else:
        raise RuntimeError(
            f"Bedrock failed after 3 attempts: {last_err}"
        ) from last_err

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

        if status == "WO+8":
            payable_days += 1
        elif status == "WO":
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
            left = status.split("+", 1)[0]
            if left in ("PL", "CL"):
                total_pl_cl += 0.5
            elif left == "CO":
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
# Full-month coverage validation is handled by weekly_merger.py.
# Each call here returns ONLY the days in that one weekly screenshot.

def extract_from_path(file_path: str, client_name: str = "Shell") -> dict:
    ext = os.path.splitext(file_path)[1].lower()
    if ext not in (".pdf", ".png", ".jpg", ".jpeg", ".webp"):
        raise ValueError(
            f"Shell extractor supports .pdf / .png / .jpg / .jpeg / .webp, got '{ext}'"
        )
    images = _load_images(file_path)
    output = _call_bedrock(images)
    output["employee_code"]        = ""
    output["client_employee_code"] = ""
    output["DOJ"]                  = ""
    output["summary"] = _recompute_summary(output.get("month_entries") or [])
    return output


def extract_from_bytes(
    file_bytes: bytes, filename: str, client_name: str = "Shell"
) -> dict:
    ext = os.path.splitext(filename)[1].lower()
    if ext not in (".pdf", ".png", ".jpg", ".jpeg", ".webp"):
        raise ValueError(
            f"Shell extractor supports .pdf / .png / .jpg / .jpeg / .webp, got '{ext}'"
        )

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

        # Persist raw output for debugging
        try:
            out_dir  = os.path.join(
                os.path.dirname(os.path.abspath(__file__)), "claude_outputs"
            )
            os.makedirs(out_dir, exist_ok=True)
            ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            out_path = os.path.join(out_dir, f"shell_{ts}.json")
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(output, f, indent=2, ensure_ascii=False)
            logger.info("Shell output saved -> %s", out_path)
        except Exception as e:
            logger.warning("Could not save output: %s", e)

        return output

    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass


def extract_from_multi_bytes(
    files: list,
    client_name: str = "Shell",
) -> dict:
    """All attachments sent together in one Bedrock call."""
    tmp_paths  = []
    all_images = []
    try:
        for file_bytes, filename in files:
            ext = os.path.splitext(filename)[1].lower()
            if ext not in (".pdf", ".png", ".jpg", ".jpeg", ".webp"):
                logger.warning("[SHELL] Skipping unsupported attachment '%s'", filename)
                continue
            with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
                tmp.write(file_bytes)
                tmp_paths.append(tmp.name)
            all_images.extend(_load_images(tmp_paths[-1]))

        if not all_images:
            raise ValueError("No supported image attachments found for Shell extraction.")

        logger.info("[SHELL] Sending %d image(s) from %d file(s) in one Bedrock call",
                    len(all_images), len(files))
        output = _call_bedrock(all_images)
        output["employee_code"]        = ""
        output["client_employee_code"] = ""
        output["DOJ"]                  = ""
        output["summary"] = _recompute_summary(output.get("month_entries") or [])
        return output
    finally:
        for p in tmp_paths:
            try:
                os.unlink(p)
            except Exception:
                pass
