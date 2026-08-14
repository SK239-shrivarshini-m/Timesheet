"""
email_processor.py — Processes a single Graph API message.

Every email with a timesheet attachment is:
  1. Extracted immediately
  2. Stored in DB
  3. Pushed to the Shell API right away — no approval wait
"""

import importlib
import os
import re
import requests
from employee_stramper import stamp_employee_fields
from email_parser import extract_email_metadata
from s3_helper import upload_bytes, upload_body_as_html
from weekly_merger import is_weekly_client, merge_weekly_bytes
from email_db import (
    is_seen, insert_email, update_status, update_s3path,
    update_process_json,
    insert_timesheet_record, check_and_insert_human_in_loop,
    insert_extraction_error, insert_employee_not_found,
)
from graph_client import get_attachment_bytes, get_message_mime
from bosch_allowance import is_bosch_allowance_email, process_allowance_email, stage_bosch_records, create_bosch_staging_table
from essilor_allowance import is_essilor_allowance_email, process_allowance_email as process_essilor_allowance_email, stage_essilor_records, create_essilor_staging_table

# Ensure staging tables exist
create_bosch_staging_table()
create_essilor_staging_table()

def _is_body_only(name: str) -> bool:
    return "sopra" in name

def _is_body_and_attachment(name: str) -> bool:
    return "jda" in name or "unilever" in name


# ── Extractor router ──────────────────────────────────────────────────────────

def _pick_extractor(client_name: str, files: list = None):
    n = client_name.lower()
    print(n)

    if ("hitachi" in n or "o2f" in n) and files:
        _EXCEL_EXTS = {".xlsx", ".xls"}
        if all(os.path.splitext(fname)[1].lower() in _EXCEL_EXTS for _, fname in files):
            print(f"[PROCESSOR] {client_name}: Excel attachments detected — using airtel extractor")
            return importlib.import_module("airtel")

    if "avaya" in n:                                                         return importlib.import_module("avaya")
    if "jda" in n or "blueyonder" in n or "blue yonder" in n:                return importlib.import_module("uniliver")
    if "unilever" in n:                                                      return importlib.import_module("uniliver")
    if "airtel bank" in n or "airtelbank" in n or "airtel" in n:             return importlib.import_module("airtelbank")
    if "cognizant" in n or "cts" in n:                                       return importlib.import_module("cts")
    if "consolidated analytics" in n:                                    return importlib.import_module("consolidate")
    if "schneider" in n or "quess" in n:                                     return importlib.import_module("airtel")
    if "cba" in n:                                                           return importlib.import_module("cba")
    if "loreal" in n or "l'oreal" in n:                                     return importlib.import_module("loreal")
    if "infovision" in n or "crowley" in n:                                  return importlib.import_module("infovision")
    if "essilor" in n:                                                       return importlib.import_module("essilor")
    if "gi-de" in n or "gieseck" in n:                                       return importlib.import_module("gide")
    if "honeywell" in n:                                                     return importlib.import_module("honey")
    if "hitachi" in n:                                                       return importlib.import_module("hitachi")
    if "o2f" in n:                                                           return importlib.import_module("o2f")
    if "unisys" in n:                                                        return importlib.import_module("unisys")
    if "fis" in n:                                                           return importlib.import_module("fis")
    if "jcpenney" in n or "jcp" in n or "jc penney" in n or "j c penney" in n:   return importlib.import_module("jcpenny")
    if "samsung" in n:                                                           return importlib.import_module("samsung")
    if "fca" in n or "pca automobiles" in n or "psa avtec" in n:                 return importlib.import_module("airtel")
    if "havells" in n:                                                           return importlib.import_module("havells")
    if "sagility" in n:                                                          return importlib.import_module("sagility")
    if "mufg" in n or "the bank of tokyo mitsubishi ufj ltd" in n:               return importlib.import_module("mufg")
    if "ab " in n or "kpmg" in n:                                                return importlib.import_module("airtel")
    if "shell" in n:                                                             return importlib.import_module("shell")
    if "nomura" in n:                                                            return importlib.import_module("nomura")
    if "virtusa" in n:                                                           return importlib.import_module("virtusa")
    if "vonage" in n:                                                            return importlib.import_module("vonage")
    if "greenrider" in n or "green rider" in n:                                  return importlib.import_module("green_rider")
    if "robert bosch" in n or "bosch" in n or "bgsw" in n:                      return importlib.import_module("robert_bosh")
    if "bmc" in n:                                                               return importlib.import_module("bmc")
    if "sopra" in n:                                                             return importlib.import_module("sopra")
    if "mobily" in n:                                                            return importlib.import_module("mobily")
    


def _html_to_text(html: str) -> str:
    return re.sub(r"<[^>]+>", " ", html).strip()


# ── Shell API push ────────────────────────────────────────────────────────────

def _push_to_shell_api(stamped: list, client_name: str, msg_id: str = ""):
    """Fire-and-forget push to the Shell Daily API only."""
    try:
        from main import _get_token, _post_daily, COMPANY_CODE
        token = _get_token()
        _post_daily(stamped, token, msg_id)
        print(f"[PROCESSOR] Shell API push done for {client_name} ({len(stamped)} record(s))")
    except Exception as e:
        print(f"[PROCESSOR] Shell API push failed for {client_name}: {e}")


# ── Main entry point ──────────────────────────────────────────────────────────

def process_message(message: dict):
    """Process one Graph API message. Extract and push immediately — no approval gate."""
    msg_id       = message["id"]
    conv_id      = message.get("conversationId", "")

    # Duplicate check — must be first, before any work
    if is_seen(msg_id):
        print(f"[PROCESSOR] {msg_id[:30]}… already seen, skipping.")
        return

    subject      = message.get("subject", "")
    sender       = message.get("from", {}).get("emailAddress", {}).get("address", "")
    receiver     = os.environ.get("GRAPH_MAILBOX", "")
    body_content = message.get("body", {}).get("content", "")
    body_type    = message.get("body", {}).get("contentType", "text")
    body_text    = _html_to_text(body_content) if body_type == "html" else body_content

    _ALLOWED_TYPES = {
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "application/vnd.ms-excel",
        "application/pdf",
        "application/msword",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "image/jpeg", "image/jpg", "image/png", "image/webp",
    }
    _ALLOWED_EXTS = {".xlsx", ".xls", ".pdf", ".doc", ".docx", ".jpg", ".jpeg", ".png", ".webp"}

    attachments = []
    inline_attachments = []
    for a in message.get("attachments", []):
        if a.get("@odata.type") != "#microsoft.graph.fileAttachment":
            continue
        if a.get("isInline", False):
            inline_attachments.append(a)
            continue
        ct  = (a.get("contentType") or "").lower().split(";")[0].strip()
        ext = os.path.splitext(a.get("name", ""))[1].lower()
        if ct not in _ALLOWED_TYPES and ext not in _ALLOWED_EXTS:
            print(f"[PROCESSOR] Skipping non-timesheet attachment '{a.get('name')}' (type={ct})")
            continue
        attachments.append(a)

    # Step 1 — parse metadata
    meta        = extract_email_metadata(subject, body_text, sender)
    client_name = meta["client_name"]
    month       = meta["month"] or message.get("receivedDateTime", "")[:7]
    emp_name    = meta["employee_name"]

    print(f"[PROCESSOR] Client='{client_name}', Month='{month}', Employee='{emp_name}'")
    print(f"[PROCESSOR] New request: {subject!r} from {sender}")

    client_lower = client_name.lower()

    # Step 2 — insert DB row immediately to lock msg_id and prevent reprocessing on crash
    insert_email(
        msg_id=msg_id,
        conversational_id=conv_id,
        sender=sender,
        receiver=receiver,
        s3path="",          # updated below once S3 uploads are done
        client_name=client_name,
    )

    # Step 3 — download attachments, upload to S3
    s3_paths: list[str] = []
    all_files: list[tuple[bytes, str]] = []

    # Upload the raw email as .eml first so it becomes primary_s3 in the DB
    try:
        eml_bytes = get_message_mime(msg_id)
        eml_path  = upload_bytes(eml_bytes, client_name, month, msg_id,
                                 "email.eml", "message/rfc822")
        s3_paths.append(eml_path)
        print(f"[PROCESSOR] EML stored → {eml_path}")
    except Exception as e:
        print(f"[PROCESSOR] Could not store EML for {msg_id[:30]}: {e}")

    if _is_body_only(client_lower):
        path = upload_body_as_html(body_content, client_name, month, msg_id)
        s3_paths.append(path)
        print(f"[PROCESSOR] Sopra body → {path}")

    for att in attachments:
        att_bytes = get_attachment_bytes(msg_id, att["id"])
        att_name  = att.get("name", "attachment")
        att_ext   = os.path.splitext(att_name)[1].lower()

        path = upload_bytes(att_bytes, client_name, month, msg_id,
                            att_name, att.get("contentType", "application/octet-stream"))
        s3_paths.append(path)
        all_files.append((att_bytes, att_name))
        print(f"[PROCESSOR] Attachment '{att_name}' → {path}")

    # JCPenney — inline images in the email body are the timesheet screenshots.
    # Download each one; skip small images (logos/signatures, < 10 KB); upload the
    # rest to S3 and add them to all_files so the extractor can process them.
    _INLINE_IMAGE_TYPES = {"image/jpeg", "image/jpg", "image/png", "image/webp"}
    _INLINE_MIN_BYTES   = 10 * 1024  # 10 KB threshold — below this it's a logo/signature, not a screenshot

    if ("j c penney" in client_lower or "jc penney" in client_lower or "jcpenney" in client_lower
            or "honeywell" in client_lower or "hitachi" in client_lower or "o2f" in client_lower or "mobily" in client_lower or "bmc" in client_lower) and inline_attachments:
        print(f"[PROCESSOR] {client_name}: {len(inline_attachments)} inline attachment(s) found — processing")
        for a in inline_attachments:
            ct  = (a.get("contentType") or "").lower().split(";")[0].strip()
            if ct not in _INLINE_IMAGE_TYPES:
                print(f"[PROCESSOR] {client_name} inline: skipping non-image '{a.get('name')}' (type={ct})")
                continue
            img_bytes = get_attachment_bytes(msg_id, a["id"])
            if len(img_bytes) < _INLINE_MIN_BYTES:
                print(f"[PROCESSOR] {client_name} inline: skipping small image '{a.get('name')}' ({len(img_bytes)} B < {_INLINE_MIN_BYTES} B)")
                continue
            img_name = a.get("name") or f"inline_{a['id']}.jpg"
            ext = os.path.splitext(img_name)[1].lower()
            if ext not in {".jpg", ".jpeg", ".png", ".webp"}:
                img_name += ".jpg"
                ext = ".jpg"
            path = upload_bytes(img_bytes, client_name, month, msg_id, img_name, ct)
            s3_paths.append(path)
            all_files.append((img_bytes, img_name))
            print(f"[PROCESSOR] {client_name} inline '{img_name}' ({len(img_bytes)} B) → {path}")

    if _is_body_and_attachment(client_lower):
        path = upload_body_as_html(body_content, client_name, month, msg_id)
        s3_paths.append(path)
        print(f"[PROCESSOR] Body also stored for {client_name} → {path}")

    primary_s3 = s3_paths[0] if s3_paths else ""

    # Update the DB row with the real s3path now that uploads are done
    if primary_s3:
        update_s3path(msg_id, primary_s3)

    # Step 3b — Bosch allowance email: merge allowance into staged records and push
    if is_bosch_allowance_email(subject, sender):
        print(f"[PROCESSOR] Bosch allowance email detected: {subject!r}")
        try:
            process_allowance_email(subject, body_content, msg_id)
            update_status(msg_id, "processed")
            print(f"[PROCESSOR] Done: Bosch allowance merged and pushed for {msg_id[:30]}…")
        except Exception as e:
            print(f"[PROCESSOR] Bosch allowance processing failed: {e}")
            update_status(msg_id, "failed")
            insert_extraction_error(conv_id, msg_id, primary_s3)
        return

    # Step 3c — Essilor allowance email: merge allowance into staged records and push
    if is_essilor_allowance_email(subject, sender):
        print(f"[PROCESSOR] Essilor allowance email detected: {subject!r}")
        try:
            process_essilor_allowance_email(subject, body_content, msg_id)
            update_status(msg_id, "processed")
            print(f"[PROCESSOR] Done: Essilor allowance merged and pushed for {msg_id[:30]}…")
        except Exception as e:
            print(f"[PROCESSOR] Essilor allowance processing failed: {e}")
            update_status(msg_id, "failed")
            insert_extraction_error(conv_id, msg_id, primary_s3)
        return

    # Step 4 — extract
    try:
        extractor_mod = _pick_extractor(client_name, all_files)
        if extractor_mod is None:
            print(f"[PROCESSOR] No extractor found for client '{client_name}' — cannot extract.")
            update_status(msg_id, "failed")
            insert_extraction_error(conv_id, msg_id, primary_s3)
            return

        if _is_body_only(client_lower):
            raw = extractor_mod.extract_from_bytes(
                file_bytes=body_content.encode("utf-8"),
                filename="body.html",
                client_name=client_name,
            )
            stamped = [stamp_employee_fields(r, client_name=client_name)
                       for r in (raw if isinstance(raw, list) else [raw])]

        elif all_files and is_weekly_client(client_name, client_lower):
            print(f"[PROCESSOR] {client_name}: weekly client — merging {len(all_files)} file(s)")
            completed, partial, file_errors = merge_weekly_bytes(
                files=all_files,
                resolved_name=client_name,
                ext_module=extractor_mod,
                stamp_fn=lambda rec, client_name: stamp_employee_fields(rec, client_name=client_name),
                fallback_employee_name=emp_name or "",
            )
            if file_errors:
                for fname, err in file_errors:
                    print(f"[PROCESSOR] Weekly merge error — {fname}: {err}")
            for p in partial:
                reason = p.pop("_partial_reason", "partial_month")
                insert_employee_not_found(
                    conversational_id=conv_id, msg_id=msg_id,
                    employee_name=p.get("employee_name", ""),
                    month=p.get("attendance_month", ""),
                    s3path=primary_s3, process_json=p, reason="partial_month",
                )
                print(f"[PROCESSOR] Partial month — {p.get('employee_name')} {p.get('attendance_month')}: {reason}")
            stamped = completed  # partial months are logged but never pushed to API
            if not stamped:
                print(f"[PROCESSOR] No records after weekly merge for {client_name}.")
                update_status(msg_id, "failed")
                insert_extraction_error(conv_id, msg_id, primary_s3)
                return

        elif all_files:
            print(f"[PROCESSOR] {client_name}: sending {len(all_files)} attachment(s) to LLM as one batch")
            raw = extractor_mod.extract_from_multi_bytes(files=all_files, client_name=client_name)
            stamped = [stamp_employee_fields(r, client_name=client_name)
                       for r in (raw if isinstance(raw, list) else [raw])]
            print(f"[PROCESSOR] Stamped output for {client_name} ({len(stamped)} record(s)):")
            import json as _json
            for i, rec in enumerate(stamped):
                print(f"  Record {i + 1}: {_json.dumps(rec, indent=2, ensure_ascii=False)}")

        elif _is_body_and_attachment(client_lower):
            if not primary_s3:
                path = upload_body_as_html(body_content, client_name, month, msg_id)
                s3_paths.append(path)
                primary_s3 = path
            if "unilever" in client_lower or "blueyonder" in client_lower or "blue yonder" in client_lower or "jda" in client_lower:
                raw = importlib.import_module("uniliver").extract_from_body(
                    body_text=body_content,
                    client_name=client_name,
                )
            else:
                raw = importlib.import_module("sopra").extract_from_bytes(
                    file_bytes=body_content.encode("utf-8"),
                    filename="body.html",
                    client_name=client_name,
                )
            stamped = [stamp_employee_fields(r, client_name=client_name)
                       for r in (raw if isinstance(raw, list) else [raw])]

        else:
            print(f"[PROCESSOR] No attachment for {client_name} — cannot extract.")
            update_status(msg_id, "failed")
            insert_extraction_error(conv_id, msg_id, primary_s3)
            return

        for r in stamped:
            r["client_name"] = client_name
        
        if emp_name:
            for r in stamped:
                dp = r.get("daily_payload", {})
                if not (dp.get("EmployeeName") or "").strip():
                    dp["EmployeeName"] = emp_name
                    print(f"[PROCESSOR] EmployeeName missing from LLM output — using email-parsed name: '{emp_name}'")

        # Flag employees not found in master
        not_found = [
            r.get("daily_payload", {}).get("EmployeeName")
            or r.get("employee_name") or "unknown"
            for r in stamped
            if not (
                (r.get("daily_payload", {}).get("EmployeeCode") or "").strip()
                or (r.get("employee_code") or "").strip()
            )
        ]
        if not_found:
            for emp_name_nf in not_found:
                rec = next(
                    (r for r in stamped if (
                        r.get("daily_payload", {}).get("EmployeeName")
                    ) == emp_name_nf), {},
                )
                insert_employee_not_found(
                    conversational_id=conv_id, msg_id=msg_id,
                    employee_name=emp_name_nf,
                    month=rec.get("daily_payload", {}).get("PAY_PERIOD", ""),
                    s3path=primary_s3, process_json=rec,
                )
            print(f"[PROCESSOR] {len(not_found)} employee(s) not in master → human_in_loop: {not_found}")

        final = {"records": stamped} if len(stamped) > 1 else stamped[0]

        # Step 5 — store JSON, check confidence, then push API per-employee
        update_process_json(msg_id, final)
        # Always insert placeholder timesheet_records for ALL extracted employees
        insert_timesheet_record(conversational_id=conv_id, msg_id=msg_id, process_json=final)

        low_confidence = check_and_insert_human_in_loop(conv_id, msg_id, primary_s3, final)

        # Bosch: stage records and wait for allowance email instead of pushing now
        if "robert bosch" in client_lower or "bosch" in client_lower or "bgsw" in client_lower:
            stage_bosch_records(stamped, client_name, msg_id)
            print(f"[PROCESSOR] Bosch records staged (waiting for allowance email): {msg_id[:30]}…")
        # Essilor: stage records and wait for allowance email instead of pushing now
        elif "essilor" in client_lower:
            stage_essilor_records(stamped, client_name, msg_id)
            print(f"[PROCESSOR] Essilor records staged (waiting for allowance email): {msg_id[:30]}…")
        elif low_confidence:
            print(f"[PROCESSOR] Low confidence — skipping Shell API push for {msg_id[:30]}…")
        else:
            # Push each employee individually; skip only those missing an EmployeeCode
            for rec in stamped:
                emp_code = (
                    (rec.get("daily_payload", {}).get("EmployeeCode") or "").strip()
                    or (rec.get("employee_code") or "").strip()
                )
                emp_name_rec = (
                    rec.get("daily_payload", {}).get("EmployeeName")
                    or rec.get("employee_name")
                    or "unknown"
                )
                if emp_code:
                    _push_to_shell_api([rec], client_name, msg_id)
                else:
                    print(f"[PROCESSOR] Skipping API push for '{emp_name_rec}' — no EmployeeCode")

        print(f"[PROCESSOR] Done: {msg_id[:30]}… extracted and stored.")

    except Exception as e:
        print(f"[PROCESSOR] Extraction failed for {msg_id[:30]}: {e}")
        update_status(msg_id, "failed")
        insert_extraction_error(conv_id, msg_id, primary_s3)
