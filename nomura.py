import base64
import json
import logging
import os
import tempfile
import datetime
import calendar
import winreg

import boto3
import fitz
import pythoncom
import win32com.client
from docx2pdf import convert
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

# ── Prompt ────────────────────────────────────────────────────────────────────

# ── Prompt (loaded from prompts.yaml) ─────────────────────────────────────────

def _get_nomura_prompt() -> str:
    return get_prompt("nomura")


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
        elif status in ("PL", "CL"):
            total_pl_cl += 1
        elif status in ("PL+4", "CL+4"):
            total_pl_cl  += 0.5
            payable_days += 0.5
        elif status == "CO":
            total_co += 1
        elif status == "CO+4":
            total_co     += 0.5
            payable_days += 0.5
        elif "+" in status:
            payable_days += 0.5
        elif status.replace(".", "", 1).isdigit() and float(status) > 0:
            payable_days += 1

    return {
        "total_payable_days": payable_days,
        "total_co":           total_co,
        "total_pl_cl":        total_pl_cl,
        "total_holidays":     total_holidays,
        "total_week_offs":    total_week_offs,
    }


# ── Trusted location helpers ──────────────────────────────────────────────────

def _add_trusted_location(reg_path: str, folder: str):
    try:
        root = winreg.OpenKey(winreg.HKEY_CURRENT_USER, reg_path, 0, winreg.KEY_ALL_ACCESS)
        i = 0
        while True:
            try:
                winreg.OpenKey(root, f"Location{i}")
                i += 1
            except FileNotFoundError:
                break
        sub = winreg.CreateKey(root, f"Location{i}")
        winreg.SetValueEx(sub, "Path",            0, winreg.REG_SZ,    folder.rstrip("\\") + "\\")
        winreg.SetValueEx(sub, "AllowSubFolders", 0, winreg.REG_DWORD, 1)
        winreg.SetValueEx(sub, "Description",     0, winreg.REG_SZ,    "AutoTrusted by script")
        winreg.CloseKey(sub)
        winreg.CloseKey(root)
    except Exception as e:
        logger.warning("Trusted location not set: %s", e)


def _add_trusted_location_word(folder: str):
    _add_trusted_location(
        r"SOFTWARE\Microsoft\Office\16.0\Word\Security\Trusted Locations", folder)


# ── File conversion ───────────────────────────────────────────────────────────

def _docx_to_pdf(docx_path: str) -> str:
    abs_path = os.path.abspath(docx_path)
    pdf_path = os.path.splitext(abs_path)[0] + ".pdf"
    _add_trusted_location_word(os.path.dirname(abs_path))
    pythoncom.CoInitialize()
    try:
        convert(abs_path, pdf_path)
    finally:
        pythoncom.CoUninitialize()
    logger.info("DOCX -> PDF: %s", pdf_path)
    return pdf_path


# ── PDF -> rendered images ────────────────────────────────────────────────────

def _pdf_to_rendered_images(pdf_path: str) -> list:
    doc    = fitz.open(pdf_path)
    mat    = fitz.Matrix(2.0, 2.0)
    result = []
    for i, page in enumerate(doc):
        pix = page.get_pixmap(matrix=mat, alpha=False)
        b64 = base64.standard_b64encode(pix.tobytes("jpeg", jpg_quality=85)).decode("utf-8")
        result.append((b64, "image/jpeg"))
        logger.info("Rendered page %d: %dx%d px (%.1f KB)",
                    i + 1, pix.width, pix.height, len(b64) * 0.75 / 1024)
    doc.close()
    if not result:
        raise RuntimeError(f"No pages found in PDF: {pdf_path}")
    return result


# ── Bedrock call ──────────────────────────────────────────────────────────────

def _call_bedrock(page_images: list) -> dict:
    import time
    content = []
    for i, (b64, media_type) in enumerate(page_images):
        content.append({
            "image": {
                "format": media_type.split("/")[1],
                "source": {"bytes": base64.standard_b64decode(b64)},
            }
        })
        content.append({"text": f"[Page {i + 1} of {len(page_images)}]"})
    content.append({"text": _get_nomura_prompt() + CONFIDENCE_INSTRUCTION})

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
            logger.warning("Bedrock attempt %d failed: %s - retrying in %ds", attempt, e, wait)
            time.sleep(wait)
    else:
        raise RuntimeError(f"Bedrock failed after 3 attempts: {last_err}") from last_err

    if "```json" in raw:
        raw = raw.split("```json")[1].split("```")[0].strip()
    elif "```" in raw:
        raw = raw.split("```")[1].split("```")[0].strip()

    return json.loads(raw)


def _fix_year_in_entries(output: dict) -> dict:
    """
    Correct wrong years in attendance_month, attendance_year, and all
    month_entries dates.

    Two-pass approach:
    1. Day-of-week validation: if the extracted dates have the wrong year,
       the day names (Monday/Tuesday…) won't match the date. Find the year
       offset that makes them match.
    2. Fallback: if no day names are present, use today's date to anchor —
       if attendance_month is > 13 months in the past, bump by 1 year.
    """
    DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]

    entries = output.get("month_entries") or []
    if not entries:
        return output

    declared_month = output.get("attendance_month", "")  # e.g. "2025-05"
    try:
        decl_year  = int(declared_month[:4])
        decl_month = int(declared_month[5:7])
    except (ValueError, IndexError):
        decl_year, decl_month = 0, 0

    # ── Pass 1: day-of-week cross-check ──────────────────────────────────────
    # Collect entries that have both a parseable date and a day name
    mismatches = 0
    total_checked = 0
    year_offsets_needed = []

    for e in entries:
        date_str = e.get("date", "")
        day_name = e.get("day", "").strip().capitalize()
        if not date_str or day_name not in DAYS:
            continue
        try:
            d = datetime.date.fromisoformat(date_str)
        except ValueError:
            continue
        total_checked += 1
        actual_day = DAYS[d.weekday()]
        if actual_day != day_name:
            mismatches += 1
            # Try offsets +1, +2 years to find a match
            for offset in range(1, 4):
                try:
                    candidate = datetime.date(d.year + offset, d.month, d.day)
                    if DAYS[candidate.weekday()] == day_name:
                        year_offsets_needed.append(offset)
                        break
                except ValueError:
                    pass

    # If majority of checked entries need the same offset, apply it
    if mismatches > 0 and total_checked > 0 and year_offsets_needed:
        from collections import Counter
        best_offset = Counter(year_offsets_needed).most_common(1)[0][0]
        wrong_year = str(decl_year)
        correct_year = decl_year + best_offset

        logger.warning(
            "Year fix (day-of-week): %d/%d dates had wrong day name — "
            "shifting year from %d to %d",
            mismatches, total_checked, decl_year, correct_year
        )

        output["attendance_month"] = f"{correct_year}-{decl_month:02d}" if decl_month else output.get("attendance_month", "")
        output["attendance_year"]  = str(correct_year)
        correct_year_str = str(correct_year)
        for e in entries:
            date = e.get("date", "")
            if date.startswith(wrong_year):
                e["date"] = correct_year_str + date[4:]
        return output

    # ── Pass 2: today-anchor fallback (no day names to validate) ─────────────
    if decl_year == 0:
        return output

    today = datetime.date.today()
    months_diff = (today.year - decl_year) * 12 + (today.month - decl_month)

    if months_diff > 13:
        years_to_add = (months_diff - 1) // 12
        correct_year = decl_year + years_to_add

        logger.warning(
            "Year fix (date anchor): declared '%s' is %d months ago — "
            "bumping year by %d to %d",
            declared_month, months_diff, years_to_add, correct_year
        )

        wrong_year_str   = str(decl_year)
        correct_year_str = str(correct_year)
        output["attendance_month"] = f"{correct_year}-{decl_month:02d}"
        output["attendance_year"]  = str(correct_year)
        for e in entries:
            date = e.get("date", "")
            if date.startswith(wrong_year_str):
                e["date"] = correct_year_str + date[4:]

    return output

# ── Public entry points ───────────────────────────────────────────────────────

def extract_from_path(file_path: str, client_name: str = "Nomura") -> dict:
    ext = os.path.splitext(file_path)[1].lower()
    if ext not in (".pdf", ".docx"):
        raise ValueError(f"Nomura extractor supports .pdf and .docx, got '{ext}'")

    if ext == ".docx":
        pdf_path    = _docx_to_pdf(file_path)
        page_images = _pdf_to_rendered_images(pdf_path)
    else:
        page_images = _pdf_to_rendered_images(file_path)

    output = _call_bedrock(page_images)
    output = _fix_year_in_entries(output)
    output["summary"] = _recompute_summary(output.get("month_entries") or [])
    return output


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str = "Nomura") -> dict:
    ext = os.path.splitext(filename)[1].lower()
    if ext not in (".pdf", ".docx"):
        raise ValueError(f"Nomura extractor supports .pdf and .docx, got '{ext}'")

    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name

    pdf_path = None
    try:
        if ext == ".docx":
            pdf_path    = _docx_to_pdf(tmp_path)
            page_images = _pdf_to_rendered_images(pdf_path)
        else:
            page_images = _pdf_to_rendered_images(tmp_path)

        output = _call_bedrock(page_images)
        output = _fix_year_in_entries(output)
        output["summary"] = _recompute_summary(output.get("month_entries") or [])

        try:
            out_dir  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "claude_outputs")
            os.makedirs(out_dir, exist_ok=True)
            ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            out_path = os.path.join(out_dir, f"nomura_{ts}.json")
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(output, f, indent=2, ensure_ascii=False)
            logger.info("Nomura output saved -> %s", out_path)
        except Exception as e:
            logger.warning("Could not save output: %s", e)

        return output

    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass
        if pdf_path and os.path.exists(pdf_path):
            try:
                os.unlink(pdf_path)
            except Exception:
                pass


def extract_from_multi_bytes(
    files: list,
    client_name: str = "Nomura",
) -> dict:
    """All attachments sent together in one Bedrock call."""
    tmp_paths  = []
    pdf_paths  = []
    all_images = []
    try:
        for file_bytes, filename in files:
            ext = os.path.splitext(filename)[1].lower()
            if ext not in (".pdf", ".docx"):
                logger.warning("[NOMURA] Skipping unsupported attachment '%s'", filename)
                continue
            with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
                tmp.write(file_bytes)
                tmp_paths.append(tmp.name)
            if ext == ".docx":
                pdf_path = _docx_to_pdf(tmp_paths[-1])
                pdf_paths.append(pdf_path)
                all_images.extend(_pdf_to_rendered_images(pdf_path))
            else:
                all_images.extend(_pdf_to_rendered_images(tmp_paths[-1]))

        if not all_images:
            raise ValueError("No supported attachments found for Nomura extraction.")

        logger.info("[NOMURA] Sending %d image(s) from %d file(s) in one Bedrock call",
                    len(all_images), len(files))
        output = _call_bedrock(all_images)
        output = _fix_year_in_entries(output)
        output["summary"] = _recompute_summary(output.get("month_entries") or [])
        return output
    finally:
        for p in tmp_paths + pdf_paths:
            try:
                os.unlink(p)
            except Exception:
                pass
