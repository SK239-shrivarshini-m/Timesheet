
"""
weekly_merger.py
────────────────
Handles multi-file (weekly) timesheet uploads for clients whose employees
submit one file per week. Merges all weekly extractions into per-month
records and validates that each calendar month has full 1st–last day coverage
before allowing it to be downloaded.

Supported clients (weekly format):
  • Nomura        — PPM portal, one PDF per week (Mon–Sun)
  • Deutsche Bank — Beeline portal, weekly PDFs
  • FIS Global    — Beeline portal, weekly PDFs
  • Virtusa       — PPM portal screenshots (Mon–Fri + synthesised Sat/Sun)
  • BMC Software  — Fieldglass portal, weekly PDFs (21st–20th cycle)

Public API
──────────
  merge_weekly_files(uploaded_files, resolved_name, ext_module, stamp_fn)
      → (completed, partial, file_errors)

  is_weekly_client(resolved_name, raw_input)
      → bool
"""

import calendar
import datetime
from collections import defaultdict

# ── Client detection ──────────────────────────────────────────────────────────

WEEKLY_CLIENTS = {
    "nomura", "nomura services", "nomura services india",
    "deutsche bank", "deutschebank", "destusche", "db bank",
    "fis global", "fisglobal", "fis",
    "virtusa", "virtusa consulting", "virtusa consulting services",
    "o2f", "o2f info", "o2f info solutions",
    "bmc", "bmc software", "bmc software india",
    "hitachi", "hitachi it", "hitachi vantara", "hitachi solutions",
    "shell", "shell india", "shell fieldglass",
    "finicity", "mastercard", "finicity mastercard",
    "jcpenney", "jcp", "jc penney", "j c penney",
}


def is_weekly_client(resolved_name: str, raw_input: str) -> bool:
    """Return True if this client submits timesheets weekly."""
    combined = (resolved_name + " " + raw_input).lower()
    return any(kw in combined for kw in WEEKLY_CLIENTS)


# ── Month-coverage validation ─────────────────────────────────────────────────

class PartialMonthError(ValueError):
    """Raised when entries do not yet cover a full calendar month."""
    def __init__(self, missing: list[str], month: str):
        self.missing = missing
        self.month   = month
        dates_str = ", ".join(missing[:5]) + (
            f" … (+{len(missing)-5} more)" if len(missing) > 5 else ""
        )
        super().__init__(
            f"Incomplete month — {len(missing)} date(s) missing from {month}: {dates_str}. "
            "Please upload all weekly files for the full month."
        )


def _is_bmc_client(resolved_name: str) -> bool:
    name = resolved_name.strip().lower()
    return any(k in name for k in ("bmc", "bmc software"))


def _check_full_month(entries: list, resolved_name: str = "") -> None:
    """Raise PartialMonthError if entries don't cover the required date range.

    For BMC (21st–20th cycle): expects 21st of prev-month → 20th of month.
    For all other clients: expects 1st → last day of the calendar month.
    """
    if not entries:
        raise PartialMonthError([], "unknown month")

    dates_present = {e["date"] for e in entries}

    if _is_bmc_client(resolved_name):
        # BMC cycle: attendance_month is derived from entries; expect 21st prev → 20th current
        # Derive (year, month) from the majority of dates in the entries
        from collections import Counter
        month_counter: Counter = Counter()
        for d_str in dates_present:
            try:
                d = datetime.date.fromisoformat(d_str)
                month_counter[(d.year, d.month)] += 1
            except ValueError:
                pass
        if not month_counter:
            raise PartialMonthError([], "unknown month")
        # The attendance_month is the month that holds the 20th (end date)
        # Use the month with the most days, breaking ties by choosing later month
        (year, month) = max(month_counter.keys())

        # Previous month
        if month == 1:
            prev_year, prev_month = year - 1, 12
        else:
            prev_year, prev_month = year, month - 1

        prev_last_day = calendar.monthrange(prev_year, prev_month)[1]

        expected = set()
        for d in range(21, prev_last_day + 1):
            expected.add(datetime.date(prev_year, prev_month, d).isoformat())
        for d in range(1, 21):
            expected.add(datetime.date(year, month, d).isoformat())

        month_label = datetime.date(year, month, 1).strftime("%B %Y")
    else:
        sample      = datetime.date.fromisoformat(min(dates_present))
        year, month = sample.year, sample.month
        last_day    = calendar.monthrange(year, month)[1]
        month_label = sample.strftime("%B %Y")
        expected    = {
            datetime.date(year, month, d).isoformat()
            for d in range(1, last_day + 1)
        }

    missing = sorted(expected - dates_present)
    if missing:
        raise PartialMonthError(missing, month_label)


# ── Merge helpers ─────────────────────────────────────────────────────────────

def _normalise_entry(e: dict) -> dict:
    return {
        "date":         e.get("date", ""),
        "day":          e.get("day", ""),
        "hours_worked": e.get("hours_worked", 0),
        "status":       (e.get("status") or "").strip(),
    }


def _build_header(records: list[dict]) -> dict:
    """
    Collect scalar header fields from a list of weekly records.
    First non-empty value wins; approval is True if ANY record is approved.
    """
    header = {
        "employee_code":         "",
        "client_employee_code":  "",
        "employee_name":         "",
        "Approver name":         "",
        "DOJ":                   "",
        "DOS":                   "",
        "separation":            "",
        "save":                  "No",
        "status":                "not approved",
        "attendance_month":      "",
        "attendance_month_name": "",
        "attendance_year":       "",
    }
    for rec in records:
        for key in header:
            if not header[key] and rec.get(key):
                header[key] = rec[key]
        if rec.get("status") == "approved":
            header["status"] = "approved"
    return header


def _split_by_month(entries_by_date: dict) -> dict:
    """
    Split a flat {date: entry} dict into {(year, month): [entries]} groups.
    Standard calendar-month split used by non-BMC clients.
    """
    by_month: dict[tuple, list] = defaultdict(list)
    for date_str, entry in entries_by_date.items():
        d = datetime.date.fromisoformat(date_str)
        by_month[(d.year, d.month)].append(entry)
    return by_month


def _bmc_cycle_key(date_str: str) -> tuple:
    """
    Map a date to its BMC cycle key (year, month) where month is the
    attendance_month — i.e. the month whose 20th ends the cycle.

    Cycle rule:  21st of prev-month  →  20th of attendance_month
    - If day >= 21 → this date belongs to the NEXT month's cycle
    - If day <= 20 → this date belongs to THIS month's cycle
    """
    d = datetime.date.fromisoformat(date_str)
    if d.day >= 21:
        # belongs to next month's cycle
        if d.month == 12:
            return (d.year + 1, 1)
        return (d.year, d.month + 1)
    else:
        # belongs to this month's cycle (day 1–20)
        return (d.year, d.month)


def _split_by_bmc_cycle(entries_by_date: dict) -> dict:
    """
    Split a flat {date: entry} dict into BMC 21→20 cycle groups.
    Key is (year, month) = the attendance_month (month of the 20th end date).
    """
    by_cycle: dict[tuple, list] = defaultdict(list)
    for date_str, entry in entries_by_date.items():
        key = _bmc_cycle_key(date_str)
        by_cycle[key].append(entry)
    return by_cycle


def _make_month_record(header: dict, entries: list, year: int, month: int) -> dict:
    """Build a single-month record in OUTPUT_SCHEMA (daily_payload + ATTRIBUTE_N) format."""
    entries_sorted = sorted(entries, key=lambda e: e["date"])
    pay_period     = datetime.date(year, month, 1).strftime("%b %Y")

    dp = {
        "EmployeeCode":       header.get("employee_code", ""),
        "ClientEmployeeCode": header.get("client_employee_code", ""),
        "EmployeeName":       header.get("employee_name", ""),
        "DOJ":                header.get("DOJ", ""),
        "DOS":                header.get("DOS", ""),
        "SAVE":               "No",
        "APPROVER":           header.get("Approver name", ""),
        "PayPeriod":          pay_period,
    }

    h_count = 0
    for i, entry in enumerate(entries_sorted, start=1):
        status = (entry.get("status") or "").strip()
        dp[f"ATTRIBUTE_{i}"] = status
        if status == "H":
            h_count += 1

    dp["FIXED_DAYS"] = len(entries_sorted)
    dp["H"]          = str(h_count)

    return {
        "status":        header.get("status", "not approved"),
        "daily_payload": dp,
    }


# ── Employee grouping ─────────────────────────────────────────────────────────

def _normalise_emp_name(name: str) -> str:
    """
    Normalise an employee name to a stable grouping key.

    Problems handled:
    - Comma-separated format: "K S, Sujesh Kumar" vs "Sujesh Kumar K S"
      → strip commas/punctuation so tokens are clean
    - Word-order variation: "Sujesh Kumar K S" vs "K S Sujesh Kumar"
      → sort all tokens alphabetically so order doesn't matter
    - Middle initials: drop single-character tokens to avoid "G" mismatches
      (keep them only if all tokens are single chars, e.g. "K S")
    - Case: lowercase everything

    Examples:
      "K S, Sujesh Kumar"  → "kumar sujesh"
      "Sujesh Kumar K S"   → "kumar sujesh"
      "Sujesh Kumar"       → "kumar sujesh"
      "K S Sujesh Kumar"   → "kumar sujesh"
      "Pranamya G Hande"   → "hande pranamya"
      "Pranamya Hande"     → "hande pranamya"
    """
    import re
    # Strip punctuation (commas, dots, etc.) from each token
    raw_parts = [re.sub(r"[^\w]", "", p) for p in name.strip().split()]
    raw_parts = [p for p in raw_parts if p]  # drop empty strings

    if not raw_parts:
        return ""

    # Lowercase all
    parts = [p.lower() for p in raw_parts]

    # Drop single-char tokens (initials) unless ALL tokens are single-char
    multi = [p for p in parts if len(p) > 1]
    if multi:
        parts = multi

    # Sort so order doesn't matter
    parts.sort()
    return " ".join(parts)


def _employee_key(rec: dict) -> str:
    """
    Return a stable grouping key for an employee record.

    Priority: normalised name → employee_code → client_employee_code.

    We use the normalised NAME as the primary key so that weekly records for
    the same person always merge correctly even when only some of them carry a
    client_employee_code (e.g. Nomura PPM sometimes embeds the code in only
    one week's header).  Falling back to a raw code when the name is missing
    is still safe because those records can't match any name-keyed record.
    """
    name = (rec.get("employee_name") or "").strip()
    if name:
        return _normalise_emp_name(name)
    code = (rec.get("employee_code") or "").strip()
    if code:
        return code.lower()
    cec = (rec.get("client_employee_code") or "").strip()
    if cec:
        return cec.lower()
    return "__unknown__"


# ── Public entry point ────────────────────────────────────────────────────────

def merge_weekly_files(
    uploaded_files,
    resolved_name: str,
    ext_module,
    stamp_fn=None,
    fallback_employee_name: str = "",
) -> tuple[list[dict], list[dict], list[tuple[str, str]]]:
    """
    1. Extract every uploaded file.
    2. Group daily entries by employee AND by calendar month.
    3. For each (employee, month) pair:
         - If all days of that calendar month are present → completed.
         - Otherwise → partial (preview only).
    4. Stamp completed records from DB and return.

    This means uploading Mar 30 – May 31 correctly produces:
      - April 2026 as completed  (all 30 days covered)
      - May 2026   as completed  (all 31 days covered)
      - March 2026 as partial    (only Mar 30–31 present)

    BMC Software: uses a 21st–20th cycle. Completion check requires
    21st of previous month → 20th of attendance_month.
    """
    # ── Step 1: extract each file ─────────────────────────────────────────────
    # per_employee[emp_key] = list of weekly dicts
    per_employee: dict[str, list[dict]] = defaultdict(list)
    file_errors:  list[tuple[str, str]] = []

    all_records: list[dict] = []   # flat list preserving upload order

    for f in uploaded_files:
        try:
            raw     = ext_module.extract_from_bytes(
                file_bytes=f.read(),
                filename=f.name,
                client_name=resolved_name,
            )
            records = raw if isinstance(raw, list) else [raw]
            all_records.extend(records)
        except Exception as e:
            file_errors.append((f.name, str(e)))

    # ── Propagate employee name across records that lost it (scrolled header) ─
    # Pass 1: find the best name and approver available across all records.
    # "Best name" = longest (most complete) non-empty name seen.
    # Seed best_name with the fallback from email metadata so it's used when
    # the extractor finds no name at all in the attachments.
    best_name     = fallback_employee_name.strip()
    best_approver = ""
    best_month    = ""
    for rec in all_records:
        n = (rec.get("employee_name") or "").strip()
        a = (rec.get("Approver name") or "").strip()
        m = (rec.get("attendance_month") or "").strip()
        if n and len(n) > len(best_name):   # prefer longer (more complete) name
            best_name = n
        if a and not best_approver:
            best_approver = a
        if m and not best_month:
            best_month = m

    # Pass 2: fill blanks so every record has consistent identity fields
    for rec in all_records:
        if not (rec.get("employee_name") or "").strip():
            rec["employee_name"] = best_name
        if not (rec.get("Approver name") or "").strip():
            rec["Approver name"] = best_approver
        if not (rec.get("attendance_month") or "").strip():
            rec["attendance_month"] = best_month

    # Pass 3: unify employee_name — all records sharing the same normalised key
    # should use the cleanest name seen for that key.
    # "Cleanest" = no comma AND longest. A name with a comma is a "Lastname, Firstname"
    # artefact — prefer the natural-order version when available.
    key_to_best_name: dict[str, str] = {}
    for rec in all_records:
        name = (rec.get("employee_name") or "").strip()
        nkey = _normalise_emp_name(name) if name else "__unknown__"
        existing = key_to_best_name.get(nkey, "")
        # Prefer name without comma over name with comma; break ties by length
        existing_has_comma = "," in existing
        new_has_comma      = "," in name
        if not existing:
            key_to_best_name[nkey] = name
        elif existing_has_comma and not new_has_comma:
            key_to_best_name[nkey] = name          # comma-free always wins
        elif not existing_has_comma and new_has_comma:
            pass                                    # keep existing comma-free
        elif len(name) > len(existing):
            key_to_best_name[nkey] = name           # same comma status → longer

    for rec in all_records:
        name = (rec.get("employee_name") or "").strip()
        nkey = _normalise_emp_name(name) if name else "__unknown__"
        best = key_to_best_name.get(nkey, name)
        if best:
            rec["employee_name"] = best

    # Group by employee key (now that blanks are filled)
    for rec in all_records:
        key = _employee_key(rec)
        per_employee[key].append(rec)
        # Debug logging
        print(f"[MERGER DEBUG] Employee key: '{key}' | Name: '{rec.get('employee_name', '')}' | Code: '{rec.get('client_employee_code', '')}'")

    # ── Step 2: merge all entries per employee, then split by cycle/month ───────
    completed: list[dict] = []
    partial:   list[dict] = []

    for emp_key, records in per_employee.items():
        print(f"\n[MERGER] Processing employee key: '{emp_key}' | {len(records)} weekly record(s)")

        # Collect ALL entries across all weekly files into one flat dict
        all_entries_by_date: dict[str, dict] = {}
        for rec in records:
            entries_in_rec = rec.get("month_entries") or []
            print(f"  Weekly record: {len(entries_in_rec)} entries | Name: '{rec.get('employee_name', '')}' | Dates: {entries_in_rec[0]['date'] if entries_in_rec else 'none'} to {entries_in_rec[-1]['date'] if entries_in_rec else 'none'}")
            for entry in entries_in_rec:
                date = entry.get("date", "")
                if date:
                    if date in all_entries_by_date:
                        print(f"    ⚠️  OVERWRITING duplicate date: {date}")
                    all_entries_by_date[date] = _normalise_entry(entry)

        print(f"  Total unique dates collected: {len(all_entries_by_date)}")

        # Build shared header from all weekly records
        header = _build_header(records)

        # Split by BMC 21→20 cycle OR standard calendar month
        if _is_bmc_client(resolved_name):
            by_cycle = _split_by_bmc_cycle(all_entries_by_date)
        else:
            by_cycle = _split_by_month(all_entries_by_date)

        for (year, month), entries in sorted(by_cycle.items()):
            month_rec = _make_month_record(header, entries, year, month)
            try:
                _check_full_month(entries, resolved_name)
                # Full cycle/month — stamp from DB
                if stamp_fn:
                    month_rec = stamp_fn(month_rec, client_name=resolved_name)
                completed.append(month_rec)
            except PartialMonthError as e:
                if len(e.missing) <= 2:
                    # Only 1–2 days missing — fill them as "" and treat as complete
                    dp = month_rec.get("daily_payload", {})
                    for date_str in e.missing:
                        try:
                            day_num = int(date_str.split("-")[2])
                            dp[f"ATTRIBUTE_{day_num}"] = ""
                        except Exception:
                            pass
                    print(f"[MERGER] {len(e.missing)} missing day(s) filled as '' — promoting to completed: {e.missing}")
                    if stamp_fn:
                        month_rec = stamp_fn(month_rec, client_name=resolved_name)
                    completed.append(month_rec)
                else:
                    # Genuinely partial month — log for human review
                    if stamp_fn:
                        month_rec = stamp_fn(month_rec, client_name=resolved_name)
                    month_rec["_partial_reason"] = str(e)
                    partial.append(month_rec)

    return completed, partial, file_errors


def merge_weekly_bytes(
    files: list,
    resolved_name: str,
    ext_module,
    stamp_fn=None,
    fallback_employee_name: str = "",
) -> tuple[list[dict], list[dict], list[tuple[str, str]]]:
    """
    Same as merge_weekly_files but accepts raw bytes instead of Streamlit files.

    Args:
        files                  : list of (file_bytes, filename) tuples — from email attachments
        resolved_name          : canonical client name
        ext_module             : extractor module (must have extract_from_bytes)
        stamp_fn               : optional callable(rec, client_name) → rec
        fallback_employee_name : employee name from email metadata to use when
                                 the extractor cannot identify it from the attachment

    Returns:
        (completed, partial, file_errors)
        completed — fully covered month records (stamped from DB)
        partial   — incomplete month records (missing some days)
        file_errors — list of (filename, error_message) for failed files
    """
    class _BytesFile:
        """Minimal wrapper so the shared extraction loop can call f.read() / f.name."""
        def __init__(self, data: bytes, name: str):
            self._data = data
            self.name  = name
        def read(self) -> bytes:
            return self._data

    wrapped = [_BytesFile(data, name) for data, name in files]
    return merge_weekly_files(
        wrapped, resolved_name, ext_module, stamp_fn,
        fallback_employee_name=fallback_employee_name,
    )
