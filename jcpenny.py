"""
jcpenney.py — JCPenney portal timecard extractor.

Format  : Screenshot(s) of the JCPenney portal showing a weekly timecard
          search-results table. Each row = one week with a "Recorded Hours"
          total. No day-by-day breakdown is present in the portal.

Handling: Weekly client — files are merged by weekly_merger.py into a full
          calendar-month record before download is allowed.

Day reconstruction logic (Python-side, authoritative):
  Recorded Hours = 40 → Mon–Fri all "8", Sat/Sun "WO"
  Recorded Hours = 36 → 4 × "8" + 1 × "PL+4", Sat/Sun "WO"
  Recorded Hours = 32 → 4 × "8" + 1 × "PL",   Sat/Sun "WO"
  Recorded Hours < 32 → (40 - hours) / 8 absent days → "PL", rest "8"
  Recorded Hours > 40 → Mon–Fri "8" + extra hours on Sat → "WO+8"

Holiday Master integration: absent days are currently marked "PL".
When requires_holiday_check = true a future post-processor can swap "PL" → "H".

Public API:
  extract_from_path(file_path, client_name)            -> dict
  extract_from_bytes(file_bytes, filename, client_name) -> dict
"""

import base64
import json
import logging
import os
import math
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

# ── Prompt ─────────────────────────────────────────────────────────────────────

def _build_prompt() -> str:
    return get_prompt("jcpenney")



# ── Image loading ──────────────────────────────────────────────────────────────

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


# ── Bedrock call ───────────────────────────────────────────────────────────────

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

    logger.info(
        "Sending %d image(s) to Bedrock (%s)", len(page_images), BEDROCK_MODEL
    )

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


# ── Date parsing ───────────────────────────────────────────────────────────────

_MONTH_ABBR = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4,  "may": 5,  "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}

def _parse_date(s: str) -> datetime.date:
    """
    Parse "DD-Mon-YYYY" (e.g. "26-Jan-2026") into a datetime.date.
    Also handles "YYYY-MM-DD" if the model returns ISO format.
    """
    s = s.strip()
    # ISO format fallback
    if len(s) == 10 and s[4] == "-" and s[7] == "-":
        return datetime.date.fromisoformat(s)
    # DD-Mon-YYYY
    parts = s.replace("/", "-").split("-")
    if len(parts) == 3:
        day_str, mon_str, year_str = parts
        month = _MONTH_ABBR.get(mon_str.strip().lower()[:3])
        if month:
            return datetime.date(int(year_str), month, int(day_str))
    raise ValueError(f"Cannot parse date: {s!r}")


# ── Day reconstruction from Recorded Hours ────────────────────────────────────

_DAYS_OF_WEEK = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
# weekday() → 0=Mon … 4=Fri, 5=Sat, 6=Sun

def _reconstruct_week(
    period_start: datetime.date,
    period_end:   datetime.date,
    recorded_hours: int,
    week_status: str,
) -> list[dict]:
    """
    Given a weekly period and total Recorded Hours, produce 7 daily entries.

    Logic:
      hours = 40 → Mon–Fri all "8",  Sat/Sun "WO"
      hours = 36 → 4 × "8" + 1 × "PL+4" (Friday gets the half-day),  Sat/Sun "WO"
      hours = 32 → 4 × "8" + 1 × "PL" (Friday gets the absent day),  Sat/Sun "WO"
      hours < 32 → (5 - hours//8) absent days marked "PL" starting from Monday,
                   rest "8",  Sat/Sun "WO"
      hours > 40 → Mon–Fri all "8", extra_days = (hours - 40) // 8 → "WO+8" on Sat
                   (and Sun if 2 extra days),  remaining weekend days "WO"

    requires_holiday_check is set True whenever any day is marked "PL",
    so a future post-processor can verify the holiday master.
    """
    entries: list[dict] = []

    # Build a list of all calendar days in the period
    days: list[datetime.date] = []
    cur = period_start
    while cur <= period_end:
        days.append(cur)
        cur += datetime.timedelta(days=1)

    # Separate weekdays and weekend days
    weekdays  = [d for d in days if d.weekday() < 5]   # Mon–Fri
    saturdays = [d for d in days if d.weekday() == 5]
    sundays   = [d for d in days if d.weekday() == 6]

    requires_holiday_check = False
    weekday_statuses: dict[datetime.date, tuple[str, float]] = {}

    if recorded_hours >= 40:
        # Assign all weekdays as present
        for d in weekdays:
            weekday_statuses[d] = ("8", 8.0)

        # Handle overtime on weekends
        extra_hours = recorded_hours - 40
        extra_days  = extra_hours // 8
        weekend_all = sorted(saturdays + sundays)
        worked_weekend = weekend_all[:extra_days]
        off_weekend    = weekend_all[extra_days:]

        for d in worked_weekend:
            entries.append({
                "date":         d.isoformat(),
                "day":          d.strftime("%A"),
                "hours_worked": 8,
                "status":       "WO+8",
            })
        for d in off_weekend:
            entries.append({
                "date":         d.isoformat(),
                "day":          d.strftime("%A"),
                "hours_worked": 0,
                "status":       "WO",
            })

    else:
        # Calculate how many days were worked and how many were absent
        days_worked = recorded_hours // 8
        half_day    = (recorded_hours % 8) == 4   # e.g. 36 hrs → 4 full + 1 half
        days_absent = 5 - days_worked - (1 if half_day else 0)

        # Assign worked days first (Mon to Fri in order)
        for i, d in enumerate(weekdays):
            if i < days_worked:
                weekday_statuses[d] = ("8", 8.0)
            elif half_day and i == days_worked:
                weekday_statuses[d] = ("PL+4", 4.0)
                requires_holiday_check = True   # absent half — check holiday
            else:
                # Absent day — default PL; holiday check will override if applicable
                weekday_statuses[d] = ("PL", 0.0)
                requires_holiday_check = True

        # Weekends are always WO when hours ≤ 40
        for d in saturdays + sundays:
            entries.append({
                "date":         d.isoformat(),
                "day":          d.strftime("%A"),
                "hours_worked": 0,
                "status":       "WO",
            })

    # Add weekday entries
    for d, (status, hrs) in weekday_statuses.items():
        entries.append({
            "date":         d.isoformat(),
            "day":          d.strftime("%A"),
            "hours_worked": hrs,
            "status":       status,
            "requires_holiday_check": requires_holiday_check and status in ("PL", "PL+4"),
        })

    entries.sort(key=lambda e: e["date"])
    return entries


# ── daily_payload builder ─────────────────────────────────────────────────────

def _build_daily_payload(record: dict) -> dict:
    """Convert month_entries into the daily_payload schema expected by _post_daily."""
    entries = record.get("month_entries") or []

    pay_period = ""
    att_month = record.get("attendance_month", "") or record.get("PAY_PERIOD ", "")
    try:
        pay_period = datetime.datetime.strptime(att_month[:7], "%Y-%m").strftime("%b-%y")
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
        status = (entry.get("status") or "").strip()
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


# ── Main processing pipeline ───────────────────────────────────────────────────

def _build_month_entries(output: dict) -> dict:
    """
    Convert the model's flat 'weeks' list into full daily 'month_entries'
    by reconstructing each week's 7 days from its Recorded Hours.
    """
    weeks = output.get("weeks") or []
    if not weeks:
        logger.warning("No weeks found in Bedrock output")
        output["month_entries"] = []
        return output

    all_entries: list[dict] = []
    seen_dates: set[str]    = set()

    for week in weeks:
        try:
            period_start    = _parse_date(week["period_starting"])
            period_end      = _parse_date(week["period_ending"])
            recorded_hours  = int(week.get("recorded_hours", 40))
            week_status     = week.get("week_status", "not approved")
        except (KeyError, ValueError) as e:
            logger.warning("Skipping malformed week record %s: %s", week, e)
            continue

        daily = _reconstruct_week(period_start, period_end, recorded_hours, week_status)

        for entry in daily:
            date = entry["date"]
            if date not in seen_dates:
                seen_dates.add(date)
                all_entries.append(entry)

    all_entries.sort(key=lambda e: e["date"])

    # Keep only entries that fall within the attendance_month (YYYY-MM)
    att_month = (output.get("attendance_month") or "")[:7]
    if att_month:
        all_entries = [e for e in all_entries if e["date"].startswith(att_month)]

    output["month_entries"] = all_entries
    return output


# ── Public entry points ────────────────────────────────────────────────────────
# Full-month coverage validation is handled by weekly_merger.py.
# Each call here returns the days from the weeks visible in that screenshot.

def extract_from_path(
    file_path: str, client_name: str = "JCPenney"
) -> dict:
    ext = os.path.splitext(file_path)[1].lower()
    if ext not in (".pdf", ".png", ".jpg", ".jpeg", ".webp"):
        raise ValueError(
            f"JCPenney extractor supports .pdf / .png / .jpg / .jpeg / .webp, got '{ext}'"
        )
    images = _load_images(file_path)
    output = _call_bedrock(images)
    output = _build_month_entries(output)
    output["employee_code"] = ""
    output["DOJ"]           = ""
    output["daily_payload"] = _build_daily_payload(output)
    return output


def extract_from_bytes(
    file_bytes: bytes, filename: str, client_name: str = "JCPenney"
) -> dict:
    ext = os.path.splitext(filename)[1].lower()
    if ext not in (".pdf", ".png", ".jpg", ".jpeg", ".webp"):
        raise ValueError(
            f"JCPenney extractor supports .pdf / .png / .jpg / .jpeg / .webp, got '{ext}'"
        )

    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name

    try:
        images = _load_images(tmp_path)
        output = _call_bedrock(images)
        output = _build_month_entries(output)
        output["employee_code"] = ""
        output["DOJ"]           = ""
        output["daily_payload"] = _build_daily_payload(output)

        # Persist raw output for debugging
        try:
            out_dir  = os.path.join(
                os.path.dirname(os.path.abspath(__file__)), "claude_outputs"
            )
            os.makedirs(out_dir, exist_ok=True)
            ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            out_path = os.path.join(out_dir, f"jcpenney_{ts}.json")
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(output, f, indent=2, ensure_ascii=False)
            logger.info("JCPenney output saved -> %s", out_path)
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
    client_name: str = "JCPenney",
) -> dict:
    """All attachments sent together in one Bedrock call."""
    tmp_paths  = []
    all_images = []
    try:
        for file_bytes, filename in files:
            ext = os.path.splitext(filename)[1].lower()
            if ext not in (".pdf", ".png", ".jpg", ".jpeg", ".webp"):
                logger.warning("[JCPENNEY] Skipping unsupported attachment '%s'", filename)
                continue
            with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
                tmp.write(file_bytes)
                tmp_paths.append(tmp.name)
            all_images.extend(_load_images(tmp_paths[-1]))

        if not all_images:
            raise ValueError("No supported image attachments found for JCPenney extraction.")

        logger.info("[JCPENNEY] Sending %d image(s) from %d file(s) in one Bedrock call",
                    len(all_images), len(files))
        output = _call_bedrock(all_images)
        output = _build_month_entries(output)
        output["employee_code"] = ""
        output["DOJ"]           = ""
        output["daily_payload"] = _build_daily_payload(output)
        return output
    finally:
        for p in tmp_paths:
            try:
                os.unlink(p)
            except Exception:
                pass
