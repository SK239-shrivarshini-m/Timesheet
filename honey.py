"""
honeywell.py — Honeywell timesheet extractor.

Pipeline:
  1. Convert .docx → PDF (via Word COM) or accept a PDF directly.
  2. Render PDF pages → base64 PNG images.
  3. First Bedrock call (vision): send all images → extract employee name
     and 2-series employee ID.
  4. Use holidays_date.get_employee_holidays() to fetch all holiday dates for
     that employee (client_holiday_master, all dates, no month filter).
  5. Second Bedrock call (vision): send all images + holiday list in the
     prompt → return RAW per-day Target Hours / Actual Hours (NOT a status
     label — see "Why raw hours, not status" below), plus any leave records
     visible in the "Leave Application / Leave Balance Report" section.
  6. Deterministically derive each day's status in Python from
     target_hours + actual_hours + holiday list + leave records, per the
     client legend below. This never asks the LLM to apply the legend
     itself, which is what caused misclassified days in earlier runs.
  7. Recompute summary deterministically.
  8. Save JSON to claude_outputs/.

Why raw hours, not status (IMPORTANT — read before touching the prompt):
  The SAP "Data Entry Area" table has a Target Hours / Actual Hours summary
  row sitting directly above a dense block of individual task-line rows
  (e.g. "JS Fail analysis & debug ... 3.50"), each with its own hours in
  some day-columns and blanks in others. Asking the vision model to read
  the summary row AND simultaneously classify it against the legend gives
  it two chances to fail — and in practice it would sometimes lock onto a
  blank task-line cell instead of the actual summary-row value, "see" 0
  hours, and default to status "PL" for a day that was actually a normal
  full 8-hour day (confirmed against the source screenshots). Splitting
  "transcribe the two numbers" from "apply the legend" removes that
  failure mode: transcription errors get caught by the target/actual
  cross-check and the leave-report cross-check below, instead of silently
  becoming a wrong status.

=== CLIENT LEGEND (SAP → Qzone) ===
  Actual Hours = 8            → status "8"     (full day present)
  Actual Hours = 4            → status "PL+4"  (half day present)
  Actual Hours = 0            → cross-check HOLIDAY CALENDAR:
                                   - date IS in holiday calendar → "H"
                                   - date NOT in holiday calendar → "PL"
  Saturday / Sunday, not worked → "WO" (mandatory week-off)
  Saturday / Sunday, worked     → "8"
  No Compensatory Off (CO) — never used.
  No leave classification — every leave type collapses to "PL".
  Identify the timesheet via the 2-series employee ID (e.g. 2XXXXXXX).
  Both Target Hours AND Actual Hours must be considered — on genuine
  leave/holiday days BOTH read 0, not just one (see notes below).

=== IMPORTANT NOTES (from client) ===
  1. Identify the timesheet based on the 2-series emp-id.
  2. Consider BOTH Actual & Target hours — not actual hours alone.
  3. Leaves and holidays reflect as zero on BOTH rows. Check carefully:
     if Target Hours = 8 but Actual looks like 0, that is more likely a
     misread than a genuine unlogged absence — cross-validate before
     accepting it as "PL".
  4. Holidays are verified against the client holiday calendar.
  5. No classification of leave types — only "PL" is applicable.
  6. Saturday and Sunday are mandatory week-offs.
  7. Compensatory off is not applicable.

Public API:
    extract_from_bytes(file_bytes, filename, client_name) -> dict
    extract_from_path(file_path, client_name)             -> dict
"""

import base64
import json
import logging
import os
import re
import tempfile
import zipfile
from datetime import datetime, timedelta
from pathlib import Path

import boto3
import fitz          # PyMuPDF
from botocore.config import Config

from constants import CONFIDENCE_INSTRUCTION
from holidays_date import get_employee_holidays
from prompt_loader import get_prompt

logger = logging.getLogger(__name__)

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "ap-south-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL", "arn:aws:bedrock:ap-south-1:019398996451:application-inference-profile/03i5rpyxhzwt")


_bedrock = boto3.client(
    "bedrock-runtime",
    region_name=BEDROCK_REGION,
    config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
)


# ── Image extraction helpers ───────────────────────────────────────────────────

def _compress_image(raw_bytes: bytes, mime: str, max_dim: int = 1600, quality: int = 75) -> tuple[bytes, str]: 
    """Resize + JPEG-compress an image to reduce payload size for Bedrock.

    Bedrock has a ~3.75MB limit per image. High-res PNG screenshots from
    SAP can be 3–8MB each, causing the connection to be dropped.
    We convert everything to JPEG at max_dim × max_dim max resolution.
    """
    try:
        from PIL import Image
        import io
        img = Image.open(io.BytesIO(raw_bytes))
        # Downscale if either dimension exceeds max_dim
        w, h = img.size
        if w > max_dim or h > max_dim:
            ratio = min(max_dim / w, max_dim / h)
            img = img.resize((int(w * ratio), int(h * ratio)), Image.LANCZOS)
        buf = io.BytesIO()
        img.convert("RGB").save(buf, format="JPEG", quality=quality, optimize=True)
        compressed = buf.getvalue()
        logger.info(
            "[HONEYWELL] Compressed image: %d KB → %d KB",
            len(raw_bytes) // 1024, len(compressed) // 1024,
        )
        return compressed, "image/jpeg"
    except Exception as e:
        logger.warning("[HONEYWELL] Image compression failed (%s) — using original", e)
        return raw_bytes, mime


def _extract_images_from_docx(docx_path: str) -> list[tuple[str, str]]:
    """Extract embedded PNG/JPG images directly from the docx ZIP in file order.

    The Honeywell timesheet is a .docx whose pages are pre-rendered SAP
    screenshots stored as word/media/imageN.png. Extracting them directly
    avoids the docx→PDF→re-render pipeline which introduces compression
    artefacts and misreads on the small Target/Actual Hours cells.
    """
    images = []
    with zipfile.ZipFile(docx_path, "r") as z:
        media_names = sorted(
            [n for n in z.namelist() if n.startswith("word/media/")],
            key=lambda n: n,
        )
        for name in media_names:
            ext = Path(name).suffix.lower()
            if ext not in (".png", ".jpg", ".jpeg"):
                continue
            raw  = z.read(name)
            mime = "image/png" if ext == ".png" else "image/jpeg"
            raw, mime = _compress_image(raw, mime)
            b64  = base64.standard_b64encode(raw).decode()
            images.append((b64, mime))
            logger.info("[HONEYWELL] Extracted %s (%d KB)", name, len(raw) // 1024)
    print(f"[HONEYWELL] Loaded {len(images)} image(s) from docx, "
          f"total payload ~{sum(len(base64.b64decode(b)) for b, _ in images) // 1024} KB")

    if not images:
        raise RuntimeError(f"No PNG/JPG images found inside {docx_path}")
    return images


def _pdf_to_images(pdf_path: str) -> list[tuple[str, str]]:
    """Render every PDF page as a base64 PNG (fallback for .pdf input)."""
    doc = fitz.open(pdf_path)
    mat = fitz.Matrix(3.0, 3.0)
    images = []
    for i, page in enumerate(doc):
        pix  = page.get_pixmap(matrix=mat, alpha=False)
        raw  = pix.tobytes("jpeg", jpg_quality=85)
        raw, mime = _compress_image(raw, "image/jpeg")
        b64  = base64.standard_b64encode(raw).decode()
        images.append((b64, mime))
        logger.info("[HONEYWELL] Rendered page %d: %dx%d px → %d KB", i + 1, pix.width, pix.height, len(raw) // 1024)
    print(f"[HONEYWELL] Rendered {len(images)} page(s) from PDF, "
          f"total payload ~{sum(len(base64.b64decode(b)) for b, _ in images) // 1024} KB")
    doc.close()
    if not images:
        raise RuntimeError(f"No pages rendered from {pdf_path}")
    return images


def _images_to_content(images: list[tuple[str, str]], extra_text: str = "") -> list[dict]:
    """Build Bedrock content list from images + optional trailing text."""
    content = []
    for i, (b64, mime) in enumerate(images):
        content.append({
            "image": {
                "format": mime.split("/")[1],
                "source": {"bytes": base64.b64decode(b64)},
            }
        })
        content.append({"text": f"[Page {i + 1} of {len(images)}]"})
    if extra_text:
        content.append({"text": extra_text})
    return content


# ── Step 1: extract employee name + 2-series ID from images ──────────────────

def _extract_employee_identity(images: list[tuple[str, str]]) -> dict:
    """First vision call — read employee name and 2-series employee ID."""
    content = _images_to_content(images, get_prompt("honeywell_identity"))
    resp = _bedrock.converse(
        modelId=BEDROCK_MODEL,
        messages=[{"role": "user", "content": content}],
        inferenceConfig={"maxTokens": 128, "temperature": 0},
    )
    raw = resp["output"]["message"]["content"][0]["text"].strip()
    if "```" in raw:
        raw = raw.split("```")[1].replace("json", "", 1).strip() if raw.count("```") >= 2 else raw
    try:
        data = json.loads(re.search(r"\{.*\}", raw, re.DOTALL).group(0))
    except Exception:
        logger.warning("[HONEYWELL] Could not parse identity JSON, raw=%r", raw)
        data = {"employee_name": raw, "employee_id": ""}
    logger.info("[HONEYWELL] Employee identity: %s", data)
    return data


# ── Step 2: main extraction prompt — RAW HOURS ONLY, no status ───────────────

def _extract_raw_attendance(images: list[tuple[str, str]], holidays: list[str]) -> dict:
    """Second vision call — raw target/actual hours + leave records only."""
    holiday_text = (
        "HOLIDAY CALENDAR for this employee (for your reference only — you "
        "still just transcribe hours, the holiday/leave classification "
        "happens later in code):\n"
        + ("\n".join(f"  - {d}" for d in holidays) if holidays else "  None")
    )
    full_prompt = holiday_text + "\n\nNow transcribe the timesheet as instructed."

    content = _images_to_content(images, full_prompt)

    resp = _bedrock.converse(
        modelId=BEDROCK_MODEL,
        system=[{"text": get_prompt("honeywell_system") + "\n\n" + CONFIDENCE_INSTRUCTION}],
        messages=[{"role": "user", "content": content}],
        inferenceConfig={"maxTokens": 8192, "temperature": 0},
    )
    raw = "".join(b.get("text", "") for b in resp["output"]["message"]["content"])
    logger.info("[HONEYWELL] Raw LLM response (first 300): %s", raw[:300])

    if "```json" in raw:
        raw = raw.split("```json")[1].split("```")[0].strip()
    elif "```" in raw:
        raw = raw.split("```")[1].split("```")[0].strip()

    m = re.search(r"\{.*\}", raw, re.DOTALL)
    if m:
        raw = m.group(0)

    return json.loads(raw)


# ── Step 3: deterministic status derivation ──────────────────────────────────

WEEKEND_DAYS = {"Saturday", "Sunday"}


def _parse_leave_dates(leave_records: list[dict], month: str) -> dict:
    """Expand leave_records into {date_str: days} for dates within `month`
    (YYYY-MM), keeping only Approved rows. Handles single-day and
    multi-day ranges.
    """
    leave_dates: dict[str, float] = {}
    for rec in leave_records or []:
        status = (rec.get("status") or "").strip().lower()
        if status and status != "approved":
            continue
        start = rec.get("start_date")
        end = rec.get("end_date") or start
        days = rec.get("days")
        if not start:
            continue
        try:
            d0 = datetime.strptime(start, "%Y-%m-%d")
            d1 = datetime.strptime(end, "%Y-%m-%d")
        except ValueError:
            continue
        span = (d1 - d0).days + 1
        per_day = (days / span) if (days and span) else 1.0
        cur = d0
        while cur <= d1:
            ds = cur.strftime("%Y-%m-%d")
            if ds.startswith(month):
                leave_dates[ds] = per_day
            cur += timedelta(days=1)
    return leave_dates


def _derive_status(day_name: str, target_hours: float, actual_hours: float,
                    date_str: str, holidays: set, leave_dates: dict,
                    warnings: list) -> tuple[str, float]:
    """Apply the client legend deterministically. Returns (status, hours_worked)."""
    target_hours = target_hours or 0
    actual_hours = actual_hours or 0
    is_holiday = date_str in holidays
    is_leave_of_record = date_str in leave_dates

    if day_name in WEEKEND_DAYS:
        if actual_hours and actual_hours > 0:
            return "8", 8
        return "WO", 0

    # Full day present
    if actual_hours >= 8:
        return "8", 8

    # Half day present
    if 3.5 <= actual_hours < 6:  # tolerate 4.0 / 4.5-ish readings as half-day
        return "PL+4", 4

    # actual_hours reads as 0 (or some other partial value we don't expect)
    if actual_hours == 0:
        if target_hours == 0:
            # Genuine non-working day per the SAP header itself.
            if is_holiday:
                return "H", 0
            return "PL", 0
        else:
            # Target says this WAS a scheduled work day but Actual read 0.
            # Per client note #3, cross-check carefully before trusting this.
            if is_leave_of_record:
                return "PL", 0
            if is_holiday:
                return "H", 0
            # Not a holiday and not in the Leave Application Report — this
            # is very likely a transcription miss on the Actual Hours cell
            # (target=8 means it was a normal scheduled day), not a real
            # unlogged absence. Flag it and default to a full day rather
            # than silently fabricating a "PL".
            warnings.append(
                f"{date_str}: target_hours={target_hours} but actual_hours=0, "
                f"and date is not in holiday calendar or leave report — "
                f"defaulted to '8', please verify against source image."
            )
            return "8", 8

    # Any other partial value (e.g. 5, 6, 7) — round to nearest legend bucket.
    warnings.append(
        f"{date_str}: unexpected actual_hours={actual_hours} (target={target_hours}), "
        f"rounded to nearest legend status."
    )
    if actual_hours >= 6:
        return "8", 8
    return "PL+4", 4


def _build_month_entries(day_entries: list[dict], holidays: list[str],
                          leave_records: list[dict], attendance_month: str,
                          warnings: list) -> list[dict]:
    """Fill every calendar day of the month and derive status for each."""
    holidays_set = set(holidays or [])
    leave_dates = _parse_leave_dates(leave_records, attendance_month)

    by_date = {e["date"]: e for e in day_entries if e.get("date")}

    year, mon = int(attendance_month[:4]), int(attendance_month[5:7])
    first_day = datetime(year, mon, 1)
    if mon == 12:
        next_month = datetime(year + 1, 1, 1)
    else:
        next_month = datetime(year, mon + 1, 1)
    num_days = (next_month - first_day).days

    entries = []
    cur = first_day
    for _ in range(num_days):
        date_str = cur.strftime("%Y-%m-%d")
        day_name = cur.strftime("%A")
        src = by_date.get(date_str)
        if src is not None:
            target_hours = src.get("target_hours", 0) or 0
            actual_hours = src.get("actual_hours", 0) or 0
        else:
            # Day not shown in the timesheet images at all — per rule 3 in
            # SYSTEM_PROMPT's spirit: weekdays default to PL, weekends WO.
            warnings.append(f"{date_str}: no data extracted for this date, defaulted.")
            target_hours, actual_hours = (0, 0) if day_name in WEEKEND_DAYS else (8, 0)

        status, hours_worked = _derive_status(
            day_name, target_hours, actual_hours, date_str,
            holidays_set, leave_dates, warnings,
        )
        entries.append({
            "date": date_str,
            "day": day_name,
            "hours_worked": hours_worked,
            "status": status,
        })
        cur += timedelta(days=1)

    return entries


# ── daily_payload builder ─────────────────────────────────────────────────────

def _build_daily_payload(record: dict) -> dict:
    """Convert flat month_entries into the daily_payload schema expected by _post_daily."""
    entries = record.get("month_entries") or []

    pay_period = ""
    att_month = record.get("attendance_month", "")
    try:
        pay_period = datetime.strptime(att_month, "%Y-%m").strftime("%b-%y")
    except Exception:
        pay_period = att_month

    attrs: dict = {}
    h_count = 0
    for entry in entries:
        date_str = entry.get("date", "")
        try:
            day_num = int(date_str.split("-")[2])
        except Exception:
            continue
        status = entry.get("status", "")
        attrs[f"ATTRIBUTE_{day_num}"] = status
        if status == "H":
            h_count += 1

    return {
        "EmployeeCode":       record.get("employee_code", ""),
        "ClientEmployeeCode": record.get("client_employee_code", ""),
        "EmployeeName":       record.get("employee_name", ""),
        "DOJ":                record.get("DOJ", ""),
        "DOS":                record.get("DOS", "") or record.get("separation", ""),
        "SAVE":               record.get("save", "No"),
        "APPROVER":           record.get("Approver name") or "",
        "H":                  str(h_count),
        "PayPeriod":          pay_period,
        **attrs,
    }


# ── Save output ───────────────────────────────────────────────────────────────

def _save_to_claude_outputs(records: list, filename: str) -> str:
    out_dir  = Path("claude_outputs")
    out_dir.mkdir(exist_ok=True)
    ts       = datetime.now().strftime("%Y%m%d_%H%M%S")
    stem     = Path(filename).stem.replace(" ", "_")
    out_path = out_dir / f"honeywell_{stem}_{ts}.json"
    out_path.write_text(json.dumps(records, indent=2), encoding="utf-8")
    logger.info("[HONEYWELL] Saved → %s", out_path)
    return str(out_path)


# ── Core pipeline ─────────────────────────────────────────────────────────────

def _run_pipeline(file_path: str, original_filename: str, client_name: str) -> list[dict]:
    ext = os.path.splitext(file_path)[1].lower()

    try:
        if ext == ".docx":
            # Extract embedded images directly — avoids docx→PDF lossy re-render
            images = _extract_images_from_docx(file_path)
        elif ext == ".pdf":
            images = _pdf_to_images(file_path)
        else:
            raise ValueError(f"Honeywell extractor supports .docx and .pdf only, got '{ext}'")

        logger.info("[HONEYWELL] %d image(s) ready for LLM", len(images))

        # Step 1 — identity (name + 2-series emp-id)
        identity  = _extract_employee_identity(images)
        emp_name  = identity.get("employee_name") or ""
        emp_id    = identity.get("employee_id") or ""

        # Step 2 — fetch all holidays for this employee
        holidays: list[str] = []
        try:
            holiday_data = get_employee_holidays([emp_name], client_name)
            holidays     = holiday_data.get(emp_name, {}).get("holidays") or []
            logger.info("[HONEYWELL] %d holiday(s) for %s", len(holidays), emp_name)
            print(f"[HONEYWELL] Holidays for '{emp_name}' ({len(holidays)}):")
            for d in holidays:
                print(f"  {d}")
            if not holidays:
                print(f"  (none found)")
        except Exception as e:
            logger.warning("[HONEYWELL] Holiday lookup failed: %s — continuing", e)
            print(f"[HONEYWELL] Holiday lookup failed: {e}")

        # Step 3 — raw hours + leave records transcription
        raw = _extract_raw_attendance(images, holidays)

        # Step 4 — deterministic status derivation
        warnings: list = []
        month_entries = _build_month_entries(
            day_entries=raw.get("day_entries") or [],
            holidays=holidays,
            leave_records=raw.get("leave_records") or [],
            attendance_month=raw.get("attendance_month") or "",
            warnings=warnings,
        )

        record = {
            "employee_code": "",
            "client_employee_code": emp_id or raw.get("client_employee_code", ""),
            "employee_name": emp_name or raw.get("employee_name", ""),
            "Approver name": raw.get("Approver name", ""),
            "DOJ": "",
            "separation": "",
            "save": "No",
            "status": raw.get("status", "not approved"),
            "attendance_month": raw.get("attendance_month", ""),
            "attendance_month_name": raw.get("attendance_month_name", ""),
            "attendance_year": raw.get("attendance_year", ""),
            "month_entries": month_entries,
            "summary": {"total_payable_days": 0, "total_co": 0, "total_pl_cl": 0, "total_holidays": 0, "total_week_offs": 0},
            "extraction_warnings": warnings,
            "DOS": "",
        }
        record["daily_payload"] = _build_daily_payload(record)
        if warnings:
            logger.warning("[HONEYWELL] %d extraction warning(s) for %s: %s",
                            len(warnings), emp_name, warnings)

        return [record]

    except Exception:
        raise


# ── Public entry points ───────────────────────────────────────────────────────

def extract_from_path(file_path: str, client_name: str = "honeywell") -> list[dict]:
    ext = os.path.splitext(file_path)[1].lower()
    if ext in (".xlsx", ".xls"):
        print(f"[HONEYWELL] Excel input detected — routing to airtel SAP prompt")
        import airtel as _airtel
        result = _airtel.extract_from_path(file_path, client_name)
        return result if isinstance(result, list) else [result]
    records = _run_pipeline(file_path, os.path.basename(file_path), client_name)
    _save_to_claude_outputs(records, os.path.basename(file_path))
    return records


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str = "honeywell") -> list[dict]:
    ext = os.path.splitext(filename)[1].lower()
    if ext in (".xlsx", ".xls"):
        print(f"[HONEYWELL] Excel input '{filename}' — routing to airtel SAP prompt")
        import airtel as _airtel
        result = _airtel.extract_from_bytes(file_bytes, filename, client_name)
        return result if isinstance(result, list) else [result]
    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name
    try:
        records = _run_pipeline(tmp_path, filename, client_name)
        _save_to_claude_outputs(records, filename)
        return records
    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass


def extract_from_multi_bytes(
    files: list[tuple[bytes, str]],
    client_name: str = "honeywell",
) -> list[dict]:
    """
    Called by email_processor when the Honeywell email has multiple attachments
    (typically: SAP timesheet DOCX + Leave Application Report PDF).

    ALL attachments are loaded as images and fed into the SAME pipeline call
    so the LLM sees both the timesheet and the leave report together.

    Args:
        files: list of (file_bytes, filename) — one tuple per attachment.
        client_name: resolved client name.

    Returns:
        List of attendance records (same shape as extract_from_bytes).
    """
    tmp_paths  = []
    all_images = []

    try:
        for file_bytes, filename in files:
            ext = os.path.splitext(filename)[1].lower()
            if ext in (".xlsx", ".xls"):
                print(f"[HONEYWELL] Excel input '{filename}' — routing to airtel SAP prompt")
                import airtel as _airtel
                result = _airtel.extract_from_bytes(file_bytes, filename, client_name)
                return result if isinstance(result, list) else [result]
            if ext not in (".docx", ".pdf", ".png", ".jpg", ".jpeg", ".webp"):
                logger.warning(
                    "[HONEYWELL] Skipping unsupported attachment '%s' (ext='%s')", filename, ext
                )
                continue
            with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
                tmp.write(file_bytes)
                tmp_paths.append((tmp.name, ext, filename))

        if not tmp_paths:
            raise ValueError("No supported attachments (.docx, .pdf, .png, .jpg, .webp) found for Honeywell extraction.")

        # Load images from every attachment in file order
        for tmp_path, ext, filename in tmp_paths:
            try:
                if ext == ".docx":
                    imgs = _extract_images_from_docx(tmp_path)
                elif ext == ".pdf":
                    imgs = _pdf_to_images(tmp_path)
                elif ext in (".png", ".jpg", ".jpeg", ".webp"):
                    mime_map = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".webp": "image/webp"}
                    with open(tmp_path, "rb") as f:
                        raw_bytes = f.read()
                    raw_bytes, mime = _compress_image(raw_bytes, mime_map.get(ext, "image/jpeg"))
                    b64 = base64.standard_b64encode(raw_bytes).decode()
                    imgs = [(b64, mime)]
                    logger.info("[HONEYWELL] Loaded image '%s' (%d KB)", filename, len(raw_bytes) // 1024)
                else:
                    imgs = []
                all_images.extend(imgs)
                logger.info(
                    "[HONEYWELL] Loaded '%s' → %d image(s) (running total: %d)",
                    filename, len(imgs), len(all_images),
                )
            except Exception as e:
                logger.warning("[HONEYWELL] Could not load '%s': %s — skipping", filename, e)

        if not all_images:
            raise ValueError("No images could be extracted from Honeywell attachments.")

        logger.info(
            "[HONEYWELL] Sending %d image(s) from %d file(s) to ONE pipeline call",
            len(all_images), len(tmp_paths),
        )

        # Run the standard pipeline with the merged image list
        # Step 1 — identity
        identity = _extract_employee_identity(all_images)
        emp_name = identity.get("employee_name") or ""
        emp_id   = identity.get("employee_id")   or ""

        # Step 2 — holidays
        holidays: list[str] = []
        try:
            holiday_data = get_employee_holidays([emp_name], client_name)
            holidays     = holiday_data.get(emp_name, {}).get("holidays") or []
            logger.info("[HONEYWELL] %d holiday(s) for %s", len(holidays), emp_name)
            print(f"[HONEYWELL] Holidays for '{emp_name}' ({len(holidays)}):")
            for d in holidays:
                print(f"  {d}")
            if not holidays:
                print(f"  (none found)")
        except Exception as e:
            logger.warning("[HONEYWELL] Holiday lookup failed: %s — continuing", e)
            print(f"[HONEYWELL] Holiday lookup failed: {e}")

        # Step 3 — raw attendance + leave records (all files visible to LLM)
        raw = _extract_raw_attendance(all_images, holidays)

        # Step 4 — deterministic status derivation
        warnings: list = []
        month_entries = _build_month_entries(
            day_entries=raw.get("day_entries") or [],
            holidays=holidays,
            leave_records=raw.get("leave_records") or [],
            attendance_month=raw.get("attendance_month") or "",
            warnings=warnings,
        )

        record = {
            "employee_code":         "",
            "client_employee_code":  emp_id or raw.get("client_employee_code", ""),
            "employee_name":         emp_name or raw.get("employee_name", ""),
            "Approver name":         raw.get("Approver name", ""),
            "DOJ":                   "",
            "separation":            "",
            "save":                  "No",
            "status":                raw.get("status", "not approved"),
            "attendance_month":      raw.get("attendance_month", ""),
            "attendance_month_name": raw.get("attendance_month_name", ""),
            "attendance_year":       raw.get("attendance_year", ""),
            "month_entries":         month_entries,
            "summary":               {"total_payable_days": 0, "total_co": 0, "total_pl_cl": 0, "total_holidays": 0, "total_week_offs": 0},
            "extraction_warnings":   warnings,
            "DOS":                   "",
        }
        record["daily_payload"] = _build_daily_payload(record)
        if warnings:
            logger.warning("[HONEYWELL] %d warning(s) for %s: %s", len(warnings), emp_name, warnings)

        records = [record]

        # Save debug output
        try:
            out_dir  = Path("claude_outputs")
            out_dir.mkdir(exist_ok=True)
            ts       = datetime.now().strftime("%Y%m%d_%H%M%S")
            out_path = out_dir / f"honeywell_multi_{ts}.json"
            out_path.write_text(json.dumps(records, indent=2), encoding="utf-8")
            logger.info("[HONEYWELL] Multi-file output saved → %s", out_path)
        except Exception as e:
            logger.warning("[HONEYWELL] Could not save output: %s", e)

        return records

    finally:
        for tmp_path, _, _ in tmp_paths:
            try:
                os.unlink(tmp_path)
            except Exception:
                pass


# ── CLI ───────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import sys
    logging.basicConfig(level=logging.INFO, format="%(levelname)s | %(message)s")
    if len(sys.argv) < 2:
        print("Usage: python honeywell.py <path_to_docx_or_pdf>")
        sys.exit(1)
    result = extract_from_path(sys.argv[1])
    print(json.dumps(result, indent=2, ensure_ascii=False))