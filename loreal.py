"""
Loreal/Quess Singapore timesheet processor.

Pipeline:
  1. Python finds the attendance header row dynamically (no hardcoded row numbers).
  2. Python reads the 4 side-by-side Date/WH/Remarks blocks.
  3. Python searches for employee metadata by label (no hardcoded cell addresses).
  4. A clean, minimal prompt is sent to Claude (Bedrock) — only useful data, no raw cell refs.
  5. Claude applies attendance business rules and returns JSON.
  6. Python recomputes summary counts deterministically.

Usage:
    python loreal.py path/to/timesheet.xlsx [--out output.json]

Requires: boto3, openpyxl
AWS credentials must be configured with Bedrock access in ap-south-1.
"""

import argparse
import json
import re
import sys
from pathlib import Path

import boto3
import openpyxl

from constants import CONFIDENCE_INSTRUCTION
from schema import OUTPUT_SCHEMA
from prompt_loader import get_prompt

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "ap-south-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL", "arn:aws:bedrock:ap-south-1:019398996451:application-inference-profile/03i5rpyxhzwt")

def _build_loreal_prompt() -> str:
    return get_prompt("loreal", schema=json.dumps(OUTPUT_SCHEMA, indent=2))

# BLOCKS is derived dynamically in find_attendance_header() — not hardcoded.

# Labels to search for employee metadata (case-insensitive, partial match)
META_LABELS = {
    "employee_name": ["employee name", "name"],
    "doj":           ["date of joining", "doj"],
    "manager":       ["manager", "approver"],
    "client":        ["client"],
    "month":         ["month"],
}


def load_sheet(xlsx_path):
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    if "TIMESHEET" in wb.sheetnames:
        return wb["TIMESHEET"]
    ws = wb.active
    print(f"WARNING: 'TIMESHEET' sheet not found. Using: '{ws.title}'")
    return ws


def find_attendance_header(ws):
    """
    Find the header row containing Date/WH/Remarks and derive block column
    positions dynamically from that row.

    Returns (header_row_number, blocks) where blocks is a list of
    (date_col, wh_col, remarks_col) tuples — all 1-indexed.
    Returns (None, []) if not found.
    """
    for row in ws.iter_rows():
        cells = {str(c.value).strip() if c.value else "": c.column for c in row}
        values = list(cells.keys())
        if "Date" not in values or "WH" not in values or "Remarks" not in values:
            continue

        # Collect every column where the header says "Date"
        date_cols = [c.column for c in row if c.value and str(c.value).strip() == "Date"]

        blocks = []
        for date_col in date_cols:
            # WH and Remarks are expected in the next 1 and 2 columns
            wh_col  = ws.cell(row[0].row, date_col + 1).column
            rem_col = ws.cell(row[0].row, date_col + 2).column
            wh_val  = str(ws.cell(row[0].row, wh_col).value  or "").strip()
            rem_val = str(ws.cell(row[0].row, rem_col).value or "").strip()
            if wh_val == "WH" and rem_val == "Remarks":
                blocks.append((date_col, wh_col, rem_col))

        if blocks:
            return row[0].row, blocks

    return None, []


def read_attendance(ws, header_row, blocks):
    """Read data rows after the header across all dynamically found blocks."""
    attendance = []
    # Read up to 35 rows (max month length) — stop when a block has no more dates
    for r in range(header_row + 1, header_row + 36):
        found_any = False
        for date_col, wh_col, rem_col in blocks:
            date_val = ws.cell(r, date_col).value
            if date_val is None:
                continue
            try:
                date_num = int(date_val)
            except (ValueError, TypeError):
                continue
            found_any = True
            attendance.append({
                "date":    date_num,
                "wh":      ws.cell(r, wh_col).value,
                "remarks": ws.cell(r, rem_col).value,
            })
        if not found_any and r > header_row + 2:
            break  # no data in any block for this row — stop
    attendance.sort(key=lambda x: x["date"])
    return attendance


def find_value(ws, *labels):
    """Search entire sheet for a cell matching any label; return the nearest non-empty cell to its right (up to 5 cols)."""
    def _check(cell):
        if not cell.value:
            return None
        cell_text = str(cell.value).strip().lower()
        for label in labels:
            if cell_text == label.lower():
                # scan up to 5 columns to the right for the value
                for offset in range(1, 6):
                    neighbour = ws.cell(cell.row, cell.column + offset).value
                    if neighbour is not None and str(neighbour).strip():
                        return neighbour
        return None

    # Pass 1: exact match
    for row in ws.iter_rows():
        for cell in row:
            result = _check(cell)
            if result is not None:
                return result

    # Pass 2: partial match (label contained in cell, cell text not too long)
    for row in ws.iter_rows():
        for cell in row:
            if not cell.value:
                continue
            cell_text = str(cell.value).strip().lower()
            for label in labels:
                if label.lower() in cell_text and len(cell_text) < len(label) + 15:
                    for offset in range(1, 6):
                        neighbour = ws.cell(cell.row, cell.column + offset).value
                        if neighbour is not None and str(neighbour).strip():
                            return neighbour
    return None


def read_employee_info(ws):
    return {
        "employee_name": find_value(ws, "employee name", "name"),
        "doj":           find_value(ws, "date of joining", "doj"),
        "manager":       find_value(ws, "manager", "approver"),
        "client":        find_value(ws, "client"),
        "month":         find_value(ws, "month"),
    }


def build_prompt_message(employee, attendance):
    """Build the clean text sent to Claude."""
    # Format DOJ nicely if it's a date object
    doj = employee["doj"]
    if hasattr(doj, "strftime"):
        doj = doj.strftime("%d-%b-%Y")

    # Strip email from manager name if present
    manager = str(employee["manager"] or "")
    manager = re.sub(r"\s*<[^>]+>", "", manager).strip()

    lines = [
        f"Employee Name: {employee['employee_name'] or ''}",
        f"DOJ: {doj or ''}",
        f"Manager: {manager}",
        f"Client: {employee['client'] or ''}",
        f"Month: {employee['month'] or ''}",
        "",
        "Attendance",
        "Date | WH | Remarks",
    ]
    for entry in attendance:
        lines.append(f"{entry['date']} | {entry['wh'] or ''} | {entry['remarks'] or ''}")

    return "\n".join(lines)


def call_bedrock(system_prompt, user_message):
    client = boto3.client("bedrock-runtime", region_name=BEDROCK_REGION)
    response = client.converse(
        modelId=BEDROCK_MODEL,
        system=[{"text": system_prompt + CONFIDENCE_INSTRUCTION}],
        messages=[{"role": "user", "content": [{"text": user_message}]}],
        inferenceConfig={"maxTokens": 8192, "temperature": 0.3},
    )
    return response["output"]["message"]["content"][0]["text"]


def extract_json(raw):
    """Pull the JSON object out of the response even if wrapped in prose/fences."""
    # Try fenced block first
    m = re.search(r"```(?:json)?\s*(\{.*?\})\s*```", raw, re.DOTALL)
    if m:
        return m.group(1).strip()
    # Fall back to first { ... } block
    m = re.search(r"\{.*\}", raw, re.DOTALL)
    return m.group(0).strip() if m else ""


def recompute_summary(output: dict) -> dict:
    """Recompute summary from daily_payload ATTRIBUTE_N keys — don't trust LLM arithmetic."""
    daily = output.get("daily_payload", {})
    payable_days    = 0.0
    total_holidays  = 0
    total_week_offs = 0
    total_pl_cl     = 0.0
    total_co        = 0

    for key, val in daily.items():
        if not key.startswith("ATTRIBUTE_"):
            continue
        status = (val or "").strip()
        if status in ("WO+8", "WO+9"):
            payable_days += 1
        elif "+" in status:
            payable_days += 0.5
            leave = status.split("+", 1)[0]
            if leave in ("PL", "CL"):
                total_pl_cl += 0.5
            elif leave == "CO":
                total_co += 0.5
        elif status.replace(".", "", 1).isdigit() and float(status) > 0:
            payable_days += 1
        elif status == "WO":
            total_week_offs += 1
        elif status == "H":
            total_holidays += 1
        elif status == "PL":
            total_pl_cl += 1
        elif status == "CO":
            total_co += 1

    return {
        "total_payable_days": payable_days,
        "total_co":           total_co,
        "total_pl_cl":        total_pl_cl,
        "total_holidays":     total_holidays,
        "total_week_offs":    total_week_offs,
    }


def _save_to_claude_outputs(result: dict, filename: str) -> str:
    """Save extracted JSON (with confidence scores) to claude_outputs/."""
    from datetime import datetime
    out_dir = Path("claude_outputs")
    out_dir.mkdir(exist_ok=True)
    ts       = datetime.now().strftime("%Y%m%d_%H%M%S")
    stem     = Path(filename).stem.replace(" ", "_")
    out_path = out_dir / f"loreal_{stem}_{ts}.json"
    out_path.write_text(json.dumps(result, indent=2), encoding="utf-8")
    print(f"[LOREAL] Saved → {out_path}")
    return str(out_path)


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str = "") -> dict:
    """
    Entry point for new_app.py integration.
    Accepts raw file bytes, writes to a temp file, runs extraction, returns the result dict.
    """
    import tempfile, uuid, os as _os
    ext = _os.path.splitext(filename)[1].lower() or ".xlsx"
    tmp_path = _os.path.join(tempfile.gettempdir(), f"{uuid.uuid4().hex}_{filename}")
    try:
        with open(tmp_path, "wb") as f:
            f.write(file_bytes)
        ws = load_sheet(tmp_path)
        header_row, blocks = find_attendance_header(ws)
        if not header_row:
            raise ValueError("Could not find attendance header row (Date/WH/Remarks).")
        attendance = read_attendance(ws, header_row, blocks)
        employee   = read_employee_info(ws)
        print("\n=== EMPLOYEE INFO READ FROM SHEET ===")
        print(employee)
        user_message = build_prompt_message(employee, attendance)
        print("\n=== MESSAGE SENT TO CLAUDE ===")
        print(user_message)
        print("=== END ===\n")
        raw_response = call_bedrock(_build_loreal_prompt(), user_message)
        if not raw_response or not raw_response.strip():
            raise ValueError("Bedrock returned an empty response.")
        cleaned = extract_json(raw_response)
        if not cleaned:
            raise ValueError(f"Could not find JSON in Bedrock response: {raw_response[:200]}")
        result = json.loads(cleaned)
        result["summary"] = recompute_summary(result)
        # Alias so holiday_marker.apply_holidays() can find the employee
        result.setdefault("employee_id", result.get("client_employee_code") or result.get("employee_code") or "")
        _save_to_claude_outputs(result, filename)
        return result
    finally:
        try:
            _os.unlink(tmp_path)
        except Exception:
            pass


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("xlsx_path")
    parser.add_argument("--out", default="timesheet_output.json")
    args = parser.parse_args()

    ws = load_sheet(args.xlsx_path)

    header_row, blocks = find_attendance_header(ws)
    if not header_row:
        print("ERROR: Could not find attendance header row (Date/WH/Remarks).")
        sys.exit(1)
    print(f"Attendance header found at row {header_row}, blocks: {blocks}")

    attendance = read_attendance(ws, header_row, blocks)
    employee   = read_employee_info(ws)

    print(f"\n=== EMPLOYEE INFO ===")
    print(employee)
    print(f"\nAttendance records read: {len(attendance)}")
    print("\n=== MESSAGE TO CLAUDE ===")
    user_message = build_prompt_message(employee, attendance)
    print(user_message)
    print("=== END ===\n")

    raw_response = call_bedrock(LOREAL_PROMPT, user_message)

    if not raw_response or not raw_response.strip():
        print("ERROR: Bedrock returned an empty response.")
        sys.exit(1)

    cleaned = extract_json(raw_response)
    if not cleaned:
        print("ERROR: Could not find JSON in response.")
        print("Raw response:\n", raw_response)
        sys.exit(1)

    try:
        result = json.loads(cleaned)
    except json.JSONDecodeError as e:
        print(f"ERROR: JSON parse failed: {e}")
        print("Cleaned:\n", cleaned)
        sys.exit(1)

    result["summary"] = recompute_summary(result["month_entries"])
    result.setdefault("employee_id", result.get("client_employee_code") or result.get("employee_code") or "")

    with open(args.out, "w") as f:
        json.dump(result, f, indent=2)

    print(f"\nWrote {args.out}")
    print(json.dumps(result["summary"], indent=2))


if __name__ == "__main__":
    main()


def extract_from_multi_bytes(files: list, client_name: str = "") -> list:
    """Process each attachment separately and return combined results."""
    all_results = []
    for file_bytes, filename in files:
        result = extract_from_bytes(file_bytes, filename, client_name)
        if isinstance(result, list):
            all_results.extend(result)
        else:
            all_results.append(result)
    return all_results
