import base64
import json
import logging
import os
import tempfile
import calendar
import re

import boto3
import openpyxl
import xlrd
from botocore.config import Config

logger = logging.getLogger(__name__)

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "ap-south-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL", "arn:aws:bedrock:ap-south-1:019398996451:application-inference-profile/03i5rpyxhzwt")

from constants import CONFIDENCE_INSTRUCTION
from schema import OUTPUT_SCHEMA
from prompt_loader import get_prompt

_bedrock_client = boto3.client(
    "bedrock-runtime",
    region_name=BEDROCK_REGION,
    config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
)

# ── Prompts ───────────────────────────────────────────────────────────────────

def _build_cba_prompt() -> str:
    return get_prompt("cba", schema=json.dumps(OUTPUT_SCHEMA, indent=2))

def _get_prompt(client_name: str) -> str:
    name = client_name.strip().lower()
    if "cba" in name:
        return _build_cba_prompt()

# ── Trusted location helpers ──────────────────────────────────────────────────
# (not needed for openpyxl — kept as no-ops for compatibility)

def _add_trusted_location(reg_path, folder): pass
def _add_trusted_location_excel(folder): pass
def _add_trusted_location_word(folder): pass


# ── Workbook loader (supports both .xls and .xlsx) ───────────────────────────

def _load_workbook(file_path: str) -> openpyxl.Workbook:
    """Load .xlsx with openpyxl or .xls via xlrd → convert to openpyxl Workbook."""
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".xlsx":
        return openpyxl.load_workbook(file_path, data_only=True)

    # .xls — read with xlrd then copy into a new openpyxl workbook
    xls_wb = xlrd.open_workbook(file_path)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sheet_name in xls_wb.sheet_names():
        xls_ws = xls_wb.sheet_by_name(sheet_name)
        ws = wb.create_sheet(title=sheet_name)
        for row_idx in range(xls_ws.nrows):
            for col_idx in range(xls_ws.ncols):
                cell = xls_ws.cell(row_idx, col_idx)
                # xlrd stores dates as floats — convert them to readable strings
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        dt = xlrd.xldate_as_datetime(cell.value, xls_wb.datemode)
                        value = dt.strftime("%d/%b/%y")
                    except Exception:
                        value = cell.value
                else:
                    value = cell.value
                ws.cell(row=row_idx + 1, column=col_idx + 1, value=value)
    return wb



# ── Month sheet selector ──────────────────────────────────────────────────────

MONTH_NAMES = {m.upper(): i for i, m in enumerate(calendar.month_abbr) if m}
MONTH_NAMES.update({m.upper(): i for i, m in enumerate(calendar.month_name) if m})


def _find_latest_month_sheet(wb: openpyxl.Workbook) -> openpyxl.worksheet.worksheet.Worksheet:
    """Return the worksheet whose name represents the most recent month."""
    best_ws  = None
    best_key = (-1, -1)

    for name in wb.sheetnames:
        m = re.search(r"([A-Za-z]+)['\-\s](\d{2,4})", name)
        if not m:
            continue
        mon_str, yr_str = m.group(1).upper(), m.group(2)
        mon_num = MONTH_NAMES.get(mon_str[:3]) or MONTH_NAMES.get(mon_str)
        if not mon_num:
            continue
        yr = int(yr_str)
        if yr < 100:
            yr += 2000
        key = (yr, mon_num)
        if key > best_key:
            best_key = key
            best_ws  = wb[name]

    return best_ws or wb.active


# ── Sheet → structured text ───────────────────────────────────────────────────

def _sheet_to_text(ws: openpyxl.worksheet.worksheet.Worksheet) -> str:
    """
    Extract only the meaningful rows from a CBA timesheet sheet.
    Stops collecting after hitting 10 consecutive fully-empty rows
    (avoids sucking in the hundreds of blank legend rows).
    Returns a tab-separated text block.
    """
    rows_text = []
    empty_streak = 0

    for row in ws.iter_rows(values_only=True):
        # strip trailing Nones
        cells = list(row)
        while cells and cells[-1] is None:
            cells.pop()

        if not any(c is not None for c in cells):
            empty_streak += 1
            if empty_streak >= 10:
                break
            continue

        empty_streak = 0
        rows_text.append("\t".join("" if c is None else str(c) for c in cells))

    return "\n".join(rows_text)


# ── Bedrock call (text only — no images) ─────────────────────────────────────

def _call_bedrock(sheet_text: str, prompt: str) -> dict:
    content = [
        {"text": "Below is the raw CBA timesheet data extracted from Excel:\n\n"
                 + sheet_text + "\n\n" + prompt + CONFIDENCE_INSTRUCTION}
    ]

    logger.info("Sending CBA sheet text to Bedrock converse (%s)", BEDROCK_MODEL)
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


# ── Public entry points ───────────────────────────────────────────────────────

def _compute_shift_allowance(output: dict) -> str:
    """
    Extract on_call_allowance from LLM output and return the grand_total_allowance
    as a string to inject into daily_payload["shift_allowance"].
    """
    on_call = output.get("on_call_allowance")
    if not on_call:
        return ""
    total = on_call.get("grand_total_allowance", 0)
    return str(total) if total else ""


def _inject_shift_allowance(output: dict) -> dict:
    """
    If on_call_allowance exists in the LLM output, compute the total and add
    it as 'shift_allowance' inside daily_payload. Keep on_call_allowance details
    in the output for record-keeping.
    """
    allowance_str = _compute_shift_allowance(output)
    if allowance_str:
        dp = output.setdefault("daily_payload", {})
        dp["shift_allowance"] = allowance_str
    return output


def extract_from_path(file_path: str, client_name: str) -> dict:
    ext = os.path.splitext(file_path)[1].lower()
    if ext not in (".xlsx", ".xls"):
        raise ValueError(f"CBA extractor only supports .xlsx/.xls, got '{ext}'")

    prompt = _get_prompt(client_name)
    wb     = _load_workbook(file_path)
    ws     = _find_latest_month_sheet(wb)
    logger.info("CBA: using sheet '%s'", ws.title)

    sheet_text = _sheet_to_text(ws)
    output = _call_bedrock(sheet_text, prompt)
    if isinstance(output, dict):
        _inject_shift_allowance(output)
    elif isinstance(output, list):
        for rec in output:
            if isinstance(rec, dict):
                _inject_shift_allowance(rec)
    return output


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str) -> dict:
    ext = os.path.splitext(filename)[1].lower()
    if ext not in (".xlsx", ".xls"):
        raise ValueError(f"CBA extractor only supports .xlsx/.xls, got '{ext}'")

    prompt = _get_prompt(client_name)

    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name

    try:
        wb = _load_workbook(tmp_path)
        ws = _find_latest_month_sheet(wb)
        logger.info("CBA: using sheet '%s'", ws.title)

        sheet_text = _sheet_to_text(ws)
        output = _call_bedrock(sheet_text, prompt)
        if isinstance(output, dict):
            _inject_shift_allowance(output)
            output.pop("summary", None)
        elif isinstance(output, list):
            for rec in output:
                if isinstance(rec, dict):
                    _inject_shift_allowance(rec)
                    rec.pop("summary", None)

        # save output
        try:
            import datetime
            out_dir  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "claude_outputs")
            os.makedirs(out_dir, exist_ok=True)
            ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            out_path = os.path.join(out_dir, f"claude_{ts}.json")
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(output, f, indent=2, ensure_ascii=False)
            logger.info("CBA output saved → %s", out_path)
        except Exception as e:
            logger.warning("Could not save output: %s", e)

        return output
    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass


def extract_from_multi_bytes(files: list, client_name: str = "cba") -> list:
    """Process each attachment separately and return combined results."""
    all_results = []
    for file_bytes, filename in files:
        result = extract_from_bytes(file_bytes, filename, client_name)
        if isinstance(result, list):
            all_results.extend(result)
        else:
            all_results.append(result)
    return all_results
