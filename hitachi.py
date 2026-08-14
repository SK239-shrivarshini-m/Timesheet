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


def _build_prompt() -> str:
    return get_prompt("hitachi")


# ── Image loading (PDF or screenshot) ────────────────────────────────────────

def _load_images(file_path: str) -> list:
    ext = os.path.splitext(file_path)[1].lower()

    if ext == ".pdf":
        doc    = fitz.open(file_path)
        mat    = fitz.Matrix(2.5, 2.5)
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
    content.append({"text": _build_prompt() + CONFIDENCE_INSTRUCTION})

    logger.info("Sending %d image(s) to Bedrock (%s)", len(page_images), BEDROCK_MODEL)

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

    return json.loads(raw)


def _postprocess(output: dict) -> dict:
    # weekly_merger builds daily_payload from month_entries; nothing to do here.
    return output


# ── Public entry points ───────────────────────────────────────────────────────

def extract_from_path(file_path: str, client_name: str = "Hitachi") -> dict:
    ext = os.path.splitext(file_path)[1].lower()
    if ext not in (".pdf", ".png", ".jpg", ".jpeg", ".webp"):
        raise ValueError(
            f"Hitachi extractor supports .pdf / .png / .jpg / .jpeg / .webp, got '{ext}'"
        )
    return _postprocess(_call_bedrock(_load_images(file_path)))


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str = "Hitachi") -> dict:
    ext = os.path.splitext(filename)[1].lower()
    if ext in (".xlsx", ".xls"):
        print(f"[HITACHI] Excel input '{filename}' — routing to airtel SAP prompt")
        import airtel as _airtel
        return _airtel.extract_from_bytes(file_bytes, filename, client_name)
    if ext not in (".pdf", ".png", ".jpg", ".jpeg", ".webp"):
        raise ValueError(
            f"Hitachi extractor supports .pdf / .png / .jpg / .jpeg / .webp, got '{ext}'"
        )

    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name

    try:
        output = _postprocess(_call_bedrock(_load_images(tmp_path)))

        try:
            out_dir  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "claude_outputs")
            os.makedirs(out_dir, exist_ok=True)
            ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            out_path = os.path.join(out_dir, f"hitachi_{ts}.json")
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(output, f, indent=2, ensure_ascii=False)
            logger.info("Hitachi output saved -> %s", out_path)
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
    client_name: str = "Hitachi",
) -> dict:
    """All attachments sent together in one Bedrock call."""
    tmp_paths  = []
    all_images = []

    try:
        for file_bytes, filename in files:
            ext = os.path.splitext(filename)[1].lower()
            if ext in (".xlsx", ".xls"):
                print(f"[HITACHI] Excel input '{filename}' — routing to airtel SAP prompt")
                import airtel as _airtel
                return _airtel.extract_from_bytes(file_bytes, filename, client_name)
            if ext not in (".pdf", ".png", ".jpg", ".jpeg", ".webp"):
                logger.warning(
                    "[HITACHI] Skipping unsupported attachment '%s' (ext='%s')", filename, ext
                )
                continue
            with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
                tmp.write(file_bytes)
                tmp_paths.append(tmp.name)

            imgs = _load_images(tmp_paths[-1])
            all_images.extend(imgs)
            logger.info(
                "[HITACHI] Loaded '%s' → %d image(s) (running total: %d)",
                filename, len(imgs), len(all_images),
            )

        if not all_images:
            raise ValueError("No supported image attachments found for Hitachi extraction.")

        logger.info(
            "[HITACHI] Sending %d image(s) from %d file(s) to ONE Bedrock call",
            len(all_images), len(files),
        )

        output = _postprocess(_call_bedrock(all_images))

        try:
            out_dir  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "claude_outputs")
            os.makedirs(out_dir, exist_ok=True)
            ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            out_path = os.path.join(out_dir, f"hitachi_multi_{ts}.json")
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(output, f, indent=2, ensure_ascii=False)
            logger.info("[HITACHI] Multi-file output saved -> %s", out_path)
        except Exception as e:
            logger.warning("[HITACHI] Could not save output: %s", e)

        return output

    finally:
        for p in tmp_paths:
            try:
                os.unlink(p)
            except Exception:
                pass
