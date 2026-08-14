"""
robert_bosh.py — Robert Bosch / BGSW Activity Report Excel extractor.

Flow:
  1. Reads the "Activity Report" sheet from .xlsx (or .xls converted on the fly).
  2. Flattens non-empty cells to a compact text representation.
  3. Sends that text to Bedrock Claude using the 'robert_bosh' prompt from
     prompts.yaml + OUTPUT_SCHEMA, returning daily_payload / ATTRIBUTE_N JSON.

Entry points
------------
extract_from_bytes(file_bytes, filename, client_name)   <- called by email_processor
extract_from_path(file_path, client_name)               <- CLI / direct use
extract_from_multi_bytes(files, client_name)            <- multiple attachments
"""

import io
import json
import os
import re
import tempfile
import uuid
import argparse
import sys
from datetime import datetime
from pathlib import Path

import boto3
import openpyxl
from botocore.config import Config

from constants import CONFIDENCE_INSTRUCTION
from prompt_loader import get_prompt
from schema import OUTPUT_SCHEMA

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "us-east-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL",  "us.anthropic.claude-sonnet-4-6")


# ── Sheet → text ──────────────────────────────────────────────────────────────

def extract_sheet_text(xlsx_path: str, sheet_name: str = "Activity Report") -> str:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb[sheet_name]
    lines = []
    for row in ws.iter_rows():
        cells = []
        for cell in row:
            v = cell.value
            if v is None:
                continue
            if isinstance(v, datetime):
                v = v.strftime("%Y-%m-%d %H:%M:%S") if v.time() != v.min.time() else v.strftime("%Y-%m-%d")
            cells.append(f"{cell.coordinate}={v}")
        if cells:
            lines.append(f"Row {row[0].row}: " + " | ".join(cells))
    wb.close()
    return "\n".join(lines)


# ── Bedrock call ──────────────────────────────────────────────────────────────

def _call_bedrock(sheet_text: str) -> dict:
    prompt = get_prompt("robert_bosh", schema=json.dumps(OUTPUT_SCHEMA, indent=2))
    system_prompt = prompt + "\n\n" + CONFIDENCE_INSTRUCTION

    client = boto3.client(
        "bedrock-runtime",
        region_name=BEDROCK_REGION,
        config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
    )
    response = client.converse(
        modelId=BEDROCK_MODEL,
        system=[{"text": system_prompt}],
        messages=[{"role": "user", "content": [{"text": "Here is the flattened timesheet data:\n\n" + sheet_text}]}],
        inferenceConfig={"maxTokens": 8192, "temperature": 0.2},
    )
    raw = response["output"]["message"]["content"][0]["text"]

    cleaned = re.sub(r"^```(json)?|```$", "", raw.strip(), flags=re.MULTILINE).strip()
    start = cleaned.find("{")
    end   = cleaned.rfind("}")
    if start == -1 or end == -1:
        raise json.JSONDecodeError("No JSON object found in model output", cleaned, 0)
    return json.loads(cleaned[start:end + 1])


# ── .xls → .xlsx conversion ───────────────────────────────────────────────────

def _xls_to_xlsx_bytes(xls_bytes: bytes) -> bytes:
    import xlrd
    from openpyxl import Workbook as _Workbook

    xls_wb  = xlrd.open_workbook(file_contents=xls_bytes)
    xlsx_wb = _Workbook()
    xlsx_wb.remove(xlsx_wb.active)

    for sheet_name in xls_wb.sheet_names():
        xls_ws  = xls_wb.sheet_by_name(sheet_name)
        xlsx_ws = xlsx_wb.create_sheet(title=sheet_name)
        for row_idx in range(xls_ws.nrows):
            for col_idx, cell in enumerate(xls_ws.row(row_idx)):
                xlsx_ws.cell(row=row_idx + 1, column=col_idx + 1,
                             value=cell.value if cell.ctype != 0 else None)

    buf = io.BytesIO()
    xlsx_wb.save(buf)
    buf.seek(0)
    return buf.read()


# ── Save debug output ─────────────────────────────────────────────────────────

def _save_output(result: dict, filename: str) -> None:
    try:
        out_dir  = Path(os.path.dirname(os.path.abspath(__file__))) / "claude_outputs"
        out_dir.mkdir(exist_ok=True)
        ts       = datetime.now().strftime("%Y%m%d_%H%M%S")
        stem     = Path(filename).stem.replace(" ", "_")
        out_path = out_dir / f"robertbosch_{stem}_{ts}.json"
        out_path.write_text(json.dumps(result, indent=2), encoding="utf-8")
        print(f"[ROBERTBOSCH] Saved → {out_path}")
    except Exception as e:
        print(f"[ROBERTBOSCH] Could not save output: {e}")


# ── Public entry points ───────────────────────────────────────────────────────

def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str = "",
                       sheet_name: str = "Activity Report") -> dict:
    ext = os.path.splitext(filename)[1].lower()
    if ext == ".xls":
        file_bytes = _xls_to_xlsx_bytes(file_bytes)
        filename   = os.path.splitext(filename)[0] + ".xlsx"

    tmp_path = os.path.join(tempfile.gettempdir(), f"{uuid.uuid4().hex}_{filename}")
    with open(tmp_path, "wb") as f:
        f.write(file_bytes)
    try:
        sheet_text = extract_sheet_text(tmp_path, sheet_name)
        result = _call_bedrock(sheet_text)
        result["employee_code"] = ""
        result["DOJ"]           = ""
        _save_output(result, filename)
        return result
    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass


def extract_from_path(file_path: str, client_name: str = "",
                      sheet_name: str = "Activity Report") -> dict:
    with open(file_path, "rb") as f:
        file_bytes = f.read()
    return extract_from_bytes(file_bytes, os.path.basename(file_path),
                              client_name, sheet_name)


def extract_from_multi_bytes(files: list, client_name: str = "") -> list:
    all_results = []
    for file_bytes, filename in files:
        result = extract_from_bytes(file_bytes, filename, client_name)
        if isinstance(result, list):
            all_results.extend(result)
        else:
            all_results.append(result)
    return all_results


# ── CLI ───────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Robert Bosch timesheet extractor")
    parser.add_argument("xlsx_path")
    parser.add_argument("--sheet", default="Activity Report")
    parser.add_argument("--out", default=None)
    args = parser.parse_args()

    result = extract_from_path(args.xlsx_path, sheet_name=args.sheet)
    output_json = json.dumps(result, indent=2, ensure_ascii=False)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(output_json)
        print(f"Saved to {args.out}")
    else:
        print(output_json)


if __name__ == "__main__":
    main()
