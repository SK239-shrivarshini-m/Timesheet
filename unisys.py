"""
unisys_extractor.py — UNISYS India Excel timesheet extractor.

Client: UNISYS INDIA PRIVATE LIMITED
Headcount: 40+
Source: Month-wise timesheet Excel file via email from Client POC

Processing Logic:
    1. Read Excel with columns: Time Sheet Start Date, Time Sheet End Date,
       Total Billable Hours, Billable Hours (ST), Time Sheet Status
    2. FETCH employee-specific holidays from holiday_master.py
       (based on employee location → state → client_holiday_master table)
    3. Extract all dates from Start Date to End Date (inclusive)
    4. For Mon-Fri (working days):
       - Distribute billable hours: 9 hours = full day (9), 4-5 hours = half day (PL+4)
       - For 0 billable hours days: Check employee's holidays → H (if holiday) or PL (if not)
    5. Sat-Sun = Week Off (WO)
    6. Only process "Invoiced" or "Approved" status timesheets

Mapping:
    Client → Qzone
    9 hours        → 9
    Leave          → PL
    4/5 hours      → PL+4
    Holiday        → H (from holiday_master - employee location specific)
    0 hours        → H or PL (check employee's holidays from holiday_master)
    Sat/Sun        → WO

Important Notes:
    - Mon-Fri are working days
    - Cross-verify Employee Name, Period End Date, Status
    - No leave sub-types (all leave = PL)
    - Billable Hours (ST) shows actual hours worked
    - Holiday detection is employee-specific (based on their location/state)

Holiday Master Integration:
    - Uses holiday_master.py to fetch holidays per employee
    - Employee name → employee_master (location/city) → state conversion (via LLM)
    - Query client_holiday_master with (company_code, state) → holiday dates
    - Each employee gets their location-specific holidays
"""

import logging
from datetime import datetime, timedelta
from collections import defaultdict
from typing import List, Dict, Any, Tuple

logger = logging.getLogger(__name__)


def _fetch_employee_holidays(employee_names: list, client_name: str) -> dict:
    """
    Fetch holidays for multiple employees from holiday_master.

    Args:
        employee_names: List of employee names to fetch holidays for
        client_name: Client name (e.g., "Unisys")

    Returns:
        Dict mapping employee_name to list of holiday date strings (YYYY-MM-DD)
        Example: {"Isaac, Jacob": ["2026-06-15", "2026-06-26"], ...}
    """
    try:
        from holiday_master import get_employee_holidays

        logger.info(f"[HOLIDAY] Fetching holidays for {len(employee_names)} employee(s) from holiday_master")

        # Call holiday_master API
        holiday_data = get_employee_holidays(
            employee_names=employee_names,
            client_name=client_name,
        )

        # Extract just the holidays list per employee
        result = {}
        for emp_name, data in holiday_data.items():
            holidays_list = data.get('holidays', [])
            result[emp_name] = holidays_list
            if holidays_list:
                logger.info(f"[HOLIDAY] {emp_name}: {len(holidays_list)} holiday(s) - {data.get('location', '')} ({data.get('state', '')})")
            else:
                logger.warning(f"[HOLIDAY] {emp_name}: No holidays found (location: {data.get('location', 'unknown')})")

        return result

    except ImportError as e:
        logger.warning(f"[HOLIDAY] holiday_master module not available: {e}")
        logger.warning(f"[HOLIDAY] All non-worked days will be marked as PL")
        return {}
    except Exception as e:
        logger.error(f"[HOLIDAY] Error fetching holidays from holiday_master: {e}")
        logger.warning(f"[HOLIDAY] All non-worked days will be marked as PL")
        return {}


def _parse_date(date_val) -> datetime:
    """Parse date from Excel (datetime object or string)."""
    if isinstance(date_val, datetime):
        return date_val
    if isinstance(date_val, str):
        # Try common formats
        for fmt in ["%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"]:
            try:
                return datetime.strptime(date_val, fmt)
            except ValueError:
                continue
    raise ValueError(f"Cannot parse date: {date_val}")


def _process_date_range_with_billable(
    start_date: datetime,
    end_date: datetime,
    total_billable_hours: float,
    holidays: set
) -> Dict[str, str]:
    """
    Process a date range and assign status based on billable hours and employee's holidays.

    LOGIC (based on client requirements):
    ────────────────────────────────────────────────────────────────────────
    Excel provides ONE "Billable Hours (ST)" value for the entire period.

    Example: Period 2026-06-13 to 2026-06-25 with 45.00 billable hours
             → 10 working days (Mon-Fri) in range
             → 45 ÷ 9 = 5 full days worked
             → First 5 weekdays = "9" (worked)
             → Remaining 5 weekdays = check employee's holidays from holiday_master

    Distribution strategy:
    1. Calculate: full_days = billable_hours ÷ 9
                  remaining  = billable_hours % 9
    2. If remaining is 4-5 hours → one half day (PL+4)
    3. Assign first N weekdays as "9" (full days worked)
    4. Assign next weekday as "PL+4" if half day exists
    5. For remaining weekdays (0 hours worked):
       - Check if date is in THIS EMPLOYEE'S holiday list (from holiday_master)
       - If YES → "H" (holiday - employee's location/state specific)
       - If NO → "PL" (leave)
    6. All Sat/Sun → "WO"
    ────────────────────────────────────────────────────────────────────────

    Args:
        start_date: Period start date
        end_date: Period end date
        total_billable_hours: Total Billable Hours (ST) from Excel
        holidays: Set of holiday date strings (YYYY-MM-DD) for THIS specific employee
                  from holiday_master (location-specific, client-specific)

    Returns:
        Dict mapping date string (YYYY-MM-DD) to status code (9, PL, H, WO, PL+4)
    """
    daily_status = {}

    # Get all weekdays (Mon-Fri) in range
    weekdays = []
    current = start_date
    while current <= end_date:
        if current.weekday() < 5:  # Mon-Fri
            weekdays.append(current)
        current += timedelta(days=1)

    num_weekdays = len(weekdays)
    logger.info(f"  Date range has {num_weekdays} working days (Mon-Fri)")

    # Calculate full days and half days from total billable hours
    full_days_worked = int(total_billable_hours // 9)
    remaining_hours = total_billable_hours % 9

    # Check if remaining hours constitute a half day (4-5 hours)
    has_half_day = 4 <= remaining_hours <= 5

    logger.info(f"  {total_billable_hours} hours = {full_days_worked} full days + {remaining_hours:.1f} remaining hours")
    if has_half_day:
        logger.info(f"  Detected half day ({remaining_hours:.1f} hours)")

    # Assign status to each weekday
    worked_full_count = 0
    worked_half_count = 0

    for i, date in enumerate(weekdays):
        date_str = date.strftime("%Y-%m-%d")

        # Assign worked days first (full days)
        if worked_full_count < full_days_worked:
            daily_status[date_str] = "9"
            worked_full_count += 1
        # Then assign half day if exists
        elif has_half_day and worked_half_count == 0:
            daily_status[date_str] = "PL+4"
            worked_half_count += 1
        # Remaining days: check employee's holidays from holiday_master
        else:
            if date_str in holidays:  # Direct set membership check
                daily_status[date_str] = "H"
                logger.debug(f"  {date_str} → H (holiday found in holiday_master)")
            else:
                daily_status[date_str] = "PL"
                logger.debug(f"  {date_str} → PL (not a holiday, marked as leave)")

    return daily_status


def _process_period_record(
    record: Dict[str, Any],
    holidays: set
) -> List[Dict[str, Any]]:
    """
    Process a single period record and generate daily entries.

    Args:
        record: Dictionary with keys: Worker, Time Sheet Start Date, Time Sheet End Date,
                Total Billable Hours, Billable Hours (ST), Time Sheet Status
        holidays: Set of holiday date strings (YYYY-MM-DD) for THIS specific employee
                  fetched from holiday_master based on employee location/state

    Returns:
        List of daily record dictionaries
    """
    worker = record.get("Worker", "")
    worker_id = record.get("Worker ID", "")
    ts_start = record.get("Time Sheet Start Date")
    ts_end = record.get("Time Sheet End Date")
    billable_st = record.get("Billable Hours (ST)", 0)
    ts_status = record.get("Time Sheet Status", "")

    # Parse dates
    try:
        start_date = _parse_date(ts_start)
        end_date = _parse_date(ts_end)
    except Exception as e:
        logger.error(f"Failed to parse dates for {worker}: {e}")
        return []

    # Convert billable hours to float
    try:
        if billable_st == "-" or billable_st is None or billable_st == "":
            billable_st = 0.0
        else:
            billable_st = float(billable_st)
    except (ValueError, TypeError):
        logger.warning(f"Invalid billable hours for {worker}: {billable_st}, defaulting to 0")
        billable_st = 0.0

    logger.info(f"Processing period: {worker} | {start_date.date()} to {end_date.date()} | {billable_st} hrs")

    # Get status for working days based on billable hours
    daily_status = _process_date_range_with_billable(start_date, end_date, billable_st, holidays)

    # Generate daily records for ALL dates (including weekends)
    daily_records = []
    current = start_date

    while current <= end_date:
        date_str = current.strftime("%Y-%m-%d")
        day_name = current.strftime("%A")

        # Check if weekend
        if current.weekday() >= 5:  # Saturday or Sunday
            status = "WO"
            hours = 0.0
        else:
            # Weekday - get status from processing
            status = daily_status.get(date_str, "PL")  # Default to PL if missing
            hours = 9.0 if status == "9" else (4.5 if status == "PL+4" else 0.0)

        daily_records.append({
            "date": date_str,
            "day": day_name,
            "total_hours": hours,
            "status": status,
            "qzone_value": status,
            "comment": None,
        })

        current += timedelta(days=1)

    return daily_records


def _extract_unisys_excel(
    file_path: str,
    client_name: str = "Unisys"
) -> List[Dict[str, Any]]:
    """
    Extract Unisys timesheet from Excel file.

    Args:
        file_path: Path to Excel file
        client_name: Client name for holiday lookup

    Returns:
        List of employee records, each with:
            {
                "employee_name": str,
                "employee_id": str,
                "status": "approved" | "not approved",
                "attendance_month": "YYYY-MM",
                "attendance_month_name": str,
                "attendance_year": str,
                "daily_records": [...],
                "month_entries": [...],
                "summary": {...}
            }
    """
    from openpyxl import load_workbook

    logger.info(f"Loading Unisys Excel: {file_path}")

    wb = load_workbook(file_path)
    ws = wb.active

    # Read header row
    header = [cell.value for cell in ws[1]]
    logger.info(f"Excel columns: {header}")

    # Map column names to indices
    col_map = {name: idx for idx, name in enumerate(header)}

    # Required columns
    required = ["Worker", "Time Sheet Start Date", "Time Sheet End Date",
                "Billable Hours (ST)", "Time Sheet Status"]

    for req in required:
        if req not in col_map:
            raise ValueError(f"Missing required column: {req}")

    # Group records by worker
    worker_records = defaultdict(list)

    # Read data rows
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[col_map["Worker"]]:  # Skip empty rows
            continue

        record = {
            "Worker": row[col_map["Worker"]],
            "Worker ID": row[col_map.get("Worker ID", col_map["Worker"])],
            "Time Sheet Start Date": row[col_map["Time Sheet Start Date"]],
            "Time Sheet End Date": row[col_map["Time Sheet End Date"]],
            "Total Billable Hours": row[col_map.get("Total Billable Hours", col_map["Billable Hours (ST)"])],
            "Billable Hours (ST)": row[col_map["Billable Hours (ST)"]],
            "Time Sheet Status": row[col_map["Time Sheet Status"]],
            "Hiring Manager": row[col_map.get("Hiring Manager", col_map["Worker"])],
        }

        # Filter: Only Invoiced or Approved
        status = (record["Time Sheet Status"] or "").strip().lower()
        if status not in ("invoiced", "approved"):
            logger.debug(f"Skipping {record['Worker']} - status: {status}")
            continue

        worker_records[record["Worker"]].append(record)

    logger.info(f"Found {len(worker_records)} unique workers with Invoiced/Approved timesheets")

    # ── FETCH HOLIDAYS for all employees BEFORE processing ────────────────────
    unique_workers = list(worker_records.keys())
    employee_holidays = _fetch_employee_holidays(unique_workers, client_name)
    # Returns: {"Isaac, Jacob": ["2026-06-15", "2026-06-26"], ...}

    # Process each worker
    all_outputs = []

    for worker_name, records in worker_records.items():
        logger.info(f"\nProcessing worker: {worker_name} ({len(records)} period(s))")

        # Get this employee's holidays as a set for O(1) lookup
        holidays_set = set(employee_holidays.get(worker_name, []))
        if holidays_set:
            logger.info(f"  Using {len(holidays_set)} holidays for {worker_name}")
        else:
            logger.warning(f"  No holidays available for {worker_name} - all non-worked days will be PL")

        # Collect all daily records from all periods
        all_daily_records = []

        for record in records:
            daily_recs = _process_period_record(record, holidays_set)
            all_daily_records.extend(daily_recs)

        if not all_daily_records:
            logger.warning(f"No daily records generated for {worker_name}")
            continue

        # Deduplicate by date (keep first occurrence)
        seen_dates = set()
        merged_records = []
        for rec in sorted(all_daily_records, key=lambda r: r["date"]):
            date = rec["date"]
            if date not in seen_dates:
                seen_dates.add(date)
                merged_records.append(rec)

        logger.info(f"  Total: {len(all_daily_records)} records → {len(merged_records)} unique dates")

        # Determine attendance month from the merged date range
        if merged_records:
            first_date = merged_records[0]["date"]
            last_date = merged_records[-1]["date"]

            try:
                dt_first = datetime.strptime(first_date, "%Y-%m-%d")
                dt_last = datetime.strptime(last_date, "%Y-%m-%d")

                # If all dates are within same month, use that month
                if dt_first.year == dt_last.year and dt_first.month == dt_last.month:
                    attendance_month = dt_first.strftime("%Y-%m")
                    month_name = dt_first.strftime("%B")
                    year = dt_first.strftime("%Y")
                else:
                    # Spans multiple months - use range format
                    attendance_month = f"{first_date} to {last_date}"
                    month_name = f"{dt_first.strftime('%b %Y')} - {dt_last.strftime('%b %Y')}"
                    year = dt_first.strftime("%Y")
            except ValueError:
                attendance_month = f"{first_date} to {last_date}"
                month_name = ""
                year = ""
        else:
            attendance_month = ""
            month_name = ""
            year = ""

        # Keep all merged records
        filtered_records = merged_records

        logger.info(f"  Final output: {len(filtered_records)} days")

        # Calculate summary from all records
        summary = _calculate_summary(filtered_records)

        # Get worker ID (use first record's Worker ID)
        worker_id = records[0]["Worker ID"]
        approver = records[0].get("Hiring Manager", "")

        output = {
            "employee_name": worker_name,
            "employee_id": worker_id,
            "client_employee_code": worker_id,
            "approver_name": approver,
            "status": "approved",  # All records are Invoiced/Approved
            "attendance_month": attendance_month,
            "attendance_month_name": month_name,
            "attendance_year": year,
            "daily_records": filtered_records,
            "month_entries": filtered_records,
            "summary": summary,
            # Flat aliases for legacy code
            "total_payable_days": summary["total_payable_days"],
            "total_wo": summary["total_week_offs"],
            "total_pl_cl": summary["total_pl_cl"],
            "total_co": summary["total_co"],
            "total_holiday": summary["total_holidays"],
            "total_lop": summary["total_lop"],
            "total_ot_hours": summary["total_ot_hours"],
        }

        # VERIFY: Ensure we're outputting the filtered count
        logger.info(f"  OUTPUT CHECK: daily_records={len(output['daily_records'])}, month_entries={len(output['month_entries'])}")

        all_outputs.append(output)

        logger.info(f"  Summary: {summary['total_payable_days']} payable, "
                   f"{summary['total_pl_cl']} PL, {summary['total_holidays']} H, "
                   f"{summary['total_week_offs']} WO")

    return all_outputs


def _extract_unisys_excel_bytes(
    file_bytes: bytes,
    filename: str,
    client_name: str = "Unisys"
) -> List[Dict[str, Any]]:
    """
    Extract Unisys timesheet from Excel file bytes.

    Args:
        file_bytes: Raw bytes of Excel file
        filename: Original filename
        client_name: Client name

    Returns:
        List of employee records (same format as _extract_unisys_excel)
    """
    import tempfile
    import os

    # Write bytes to temp file
    with tempfile.NamedTemporaryFile(mode='wb', suffix='.xlsx', delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name

    try:
        result = _extract_unisys_excel(tmp_path, client_name)
        return result
    finally:
        # Clean up temp file
        try:
            os.unlink(tmp_path)
        except:
            pass


def _calculate_summary(daily_records: List[Dict[str, Any]]) -> Dict[str, Any]:
    """
    Calculate summary from daily records.

    Args:
        daily_records: List of daily record dicts

    Returns:
        Summary dict with totals
    """
    payable_days = 0.0
    total_holidays = 0
    total_week_offs = 0
    total_pl_cl = 0.0
    total_co = 0.0
    total_lop = 0
    total_ot_hours = 0.0

    for rec in daily_records:
        qv = (rec.get("qzone_value") or "").strip()

        if qv == "9":
            payable_days += 1
        elif qv == "PL+4":  # Half day leave
            total_pl_cl += 0.5
            payable_days += 0.5
        elif qv == "PL":
            total_pl_cl += 1
        elif qv == "H":
            total_holidays += 1
        elif qv == "WO":
            total_week_offs += 1
        elif qv == "CO":
            total_co += 1
            payable_days += 1
        elif qv == "LOP":
            total_lop += 1

    return {
        "total_payable_days": payable_days,
        "total_lop": total_lop,
        "total_ot_hours": round(total_ot_hours, 2),
        "total_co": total_co,
        "total_pl_cl": total_pl_cl,
        "total_holidays": total_holidays,
        "total_week_offs": total_week_offs,
    }


# ── Convert to OUTPUT_SCHEMA format ──────────────────────────────────────────

def _to_output_schema(record: Dict[str, Any]) -> Dict[str, Any]:
    """
    Convert a Unisys internal record into the standard OUTPUT_SCHEMA format
    with daily_payload containing ATTRIBUTE_1..N keys.
    """
    daily_records = record.get("month_entries") or record.get("daily_records") or []
    summary = record.get("summary", {})

    # Build daily_payload with ATTRIBUTE_N keys
    daily_payload = {
        "EmployeeCode": "",
        "ClientEmployeeCode": str(record.get("client_employee_code") or record.get("employee_id") or ""),
        "EmployeeName": record.get("employee_name", ""),
        "DOJ": "",
        "DOS": "",
        "SAVE": "No",
        "APPROVER": record.get("approver_name", ""),
        "H": str(summary.get("total_holidays", 0)),
        "PayPeriod": record.get("attendance_month_name", "") + " " + record.get("attendance_year", "")[-2:] if record.get("attendance_year") else "",
    }

    # Map each day to ATTRIBUTE_N
    for i, day_rec in enumerate(daily_records, start=1):
        daily_payload[f"ATTRIBUTE_{i}"] = day_rec.get("qzone_value") or day_rec.get("status") or ""

    daily_payload["FIXED_DAYS"] = len(daily_records)

    return {
        "employee_code": "",
        "client_employee_code": daily_payload["ClientEmployeeCode"],
        "employee_name": record.get("employee_name", ""),
        "Approver name": record.get("approver_name", ""),
        "DOJ": "",
        "separation": "",
        "save": "No",
        "status": record.get("status", "approved"),
        "attendance_month": record.get("attendance_month", ""),
        "attendance_month_name": record.get("attendance_month_name", ""),
        "attendance_year": record.get("attendance_year", ""),
        "daily_payload": daily_payload,
        "summary": {
            "total_payable_days": summary.get("total_payable_days", 0),
            "total_co": summary.get("total_co", 0),
            "total_pl_cl": summary.get("total_pl_cl", 0),
            "total_holidays": summary.get("total_holidays", 0),
            "total_week_offs": summary.get("total_week_offs", 0),
        },
    }


# ── Public API (standard interface for streamlit_app) ─────────────────────────

def extract_from_path(file_path: str, client_name: str = "Unisys") -> list:
    """
    Standard interface: Extract Unisys timesheet from file path.
    Returns list of employee records in OUTPUT_SCHEMA format.
    """
    results = _extract_unisys_excel(file_path, client_name)
    if not results:
        raise ValueError(f"No valid employee records extracted from {file_path}")
    return [_to_output_schema(r) for r in results]


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str = "Unisys") -> list:
    """
    Standard interface: Extract Unisys timesheet from file bytes.
    Returns list of employee records in OUTPUT_SCHEMA format.
    """
    results = _extract_unisys_excel_bytes(file_bytes, filename, client_name)
    if not results:
        raise ValueError(f"No valid employee records extracted from {filename}")
    return [_to_output_schema(r) for r in results]


# ── CLI entry point ───────────────────────────────────────────────────────────

if __name__ == "__main__":
    import sys

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)-8s | %(name)s | %(message)s",
    )

    if len(sys.argv) < 2:
        print("Usage: python unisys_extractor.py <excel_path> [client_name]")
        print()
        print("Examples:")
        print('  python unisys_extractor.py unisys1.xlsx')
        print('  python unisys_extractor.py "C:\\Users\\DS\\Documents\\unisys1.xlsx" "Unisys"')
        sys.exit(1)

    excel_path = sys.argv[1]
    client = sys.argv[2] if len(sys.argv) > 2 else "Unisys"

    print(f"\nClient : {client}")
    print(f"File   : {excel_path}\n")

    results = _extract_unisys_excel(excel_path, client)

    print(f"\n{'='*80}")
    print(f"Extracted {len(results)} employee(s):\n")

    for result in results:
        print(f"Employee  : {result['employee_name']}")
        print(f"Worker ID : {result['employee_id']}")
        print(f"Month     : {result['attendance_month_name']} {result['attendance_year']}")
        print(f"Status    : {result['status']}")
        print(f"Entries   : {len(result['month_entries'])} days")
        print(f"Summary   :")
        summary = result['summary']
        print(f"  Payable Days : {summary['total_payable_days']}")
        print(f"  PL/CL        : {summary['total_pl_cl']}")
        print(f"  Holidays     : {summary['total_holidays']}")
        print(f"  Week Offs    : {summary['total_week_offs']}")
        print(f"  Comp Off     : {summary['total_co']}")
        print(f"  LOP          : {summary['total_lop']}")
        print()

    # Save to JSON
    import json
    import os
    out_path = os.path.splitext(excel_path)[0] + "_extracted.json"
    with open(out_path, "w", encoding="utf-8") as fp:
        json.dump(results, fp, indent=2, ensure_ascii=False)

    print(f"Saved -> {out_path}")


def extract_from_multi_bytes(files: list, client_name: str = "Unisys") -> list:
    """Process each attachment separately and return combined results in OUTPUT_SCHEMA format."""
    all_results = []
    for file_bytes, filename in files:
        result = extract_from_bytes(file_bytes, filename, client_name)
        if isinstance(result, list):
            all_results.extend(result)
        else:
            all_results.append(result)
    return all_results
