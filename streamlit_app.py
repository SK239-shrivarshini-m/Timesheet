import json
import traceback
from datetime import datetime, timezone, timedelta

import streamlit as st

from email_poller import run_once
from email_db import get_processed_emails, create_shell_api_tables, get_emails_with_s3path, create_timesheet_records_table
from s3_helper import generate_presigned_url
from main import _get_token, _post_daily, COMPANY_CODE
from bosch_allowance import create_bosch_staging_table

create_shell_api_tables()
create_timesheet_records_table()
create_bosch_staging_table()

st.set_page_config(page_title="Timesheet Email Processor", layout="centered")
st.title("Timesheet Email Processor")

# ── Session state ─────────────────────────────────────────────────────────────
if "last_poll_time" not in st.session_state:
    st.session_state.last_poll_time = datetime.now(timezone.utc) - timedelta(minutes=2)

if "new_records" not in st.session_state:
    st.session_state.new_records = []

# ── Poll button ───────────────────────────────────────────────────────────────
st.caption(f"Last polled: **{st.session_state.last_poll_time.strftime('%Y-%m-%d %H:%M:%S UTC')}**")

if st.button("Check New Emails", type="primary"):
    with st.spinner("Fetching and processing new emails…"):
        try:
            poll_start = st.session_state.last_poll_time
            run_once(poll_start)
            st.session_state.last_poll_time = datetime.now(timezone.utc)

            rows = get_processed_emails(since=poll_start)

            records_for_excel = []
            for r in rows:
                pj = r.get("process_json")
                if isinstance(pj, str):
                    try:
                        pj = json.loads(pj)
                    except Exception:
                        pj = {}
                if isinstance(pj, dict) and "records" in pj:
                    records_for_excel.extend(pj["records"])
                elif isinstance(pj, dict):
                    records_for_excel.append(pj)
                elif isinstance(pj, list):
                    records_for_excel.extend(pj)

            st.session_state.new_records = records_for_excel

            if records_for_excel:
                st.success(f"Done — {len(records_for_excel)} record(s) processed. Download below.")
            else:
                st.info("No new emails found.")

        except Exception as e:
            st.error(f"Poll failed: {e}")
            with st.expander("Error details"):
                st.code(traceback.format_exc())


# ── Shell API trigger ─────────────────────────────────────────────────────────
st.divider()
st.subheader("Push to Shell API")
st.caption("Fetches all approved records from timesheet_records, groups by client, and pushes to Shell QMS API.")

if st.button("Trigger Shell API", type="primary"):
    with st.spinner("Pushing records to Shell API…"):
        try:
            from email_db import get_recent_timesheet_records
            import json as _json
            rows = get_recent_timesheet_records(limit=500)
            records = []
            for row in rows:
                pj = row.get("process_json")
                if isinstance(pj, str):
                    try:
                        pj = _json.loads(pj)
                    except Exception:
                        continue
                if isinstance(pj, dict):
                    records.append(pj)

            if not records:
                st.warning("No records found to push.")
            else:
                token = _get_token()
                ok = _post_daily(records, token)
                if ok:
                    st.success(f"Pushed {len(records)} record(s) successfully.")
                else:
                    st.error("Shell API push failed.")

        except Exception as e:
            st.error(f"Shell API push failed: {e}")
            with st.expander("Error details"):
                st.code(traceback.format_exc())

# ── Email S3 links ────────────────────────────────────────────────────────────
st.divider()
st.subheader("Processed Emails")

try:
    email_rows = get_emails_with_s3path(limit=100)
    if not email_rows:
        st.info("No emails stored yet.")
    else:
        table_data = []
        for row in email_rows:
            try:
                url = generate_presigned_url(row["s3path"])
                link = f'<a href="{url}" target="_blank">Open</a>'
            except Exception:
                link = row["s3path"]
            table_data.append({
                "Client":     row["client_name"],
                "Status":     row["status"],
                "Received":   row["created_at"].strftime("%Y-%m-%d %H:%M") if row["created_at"] else "",
                "S3 File":    link,
            })

        import pandas as pd
        df = pd.DataFrame(table_data)
        st.write(df.to_html(escape=False, index=False), unsafe_allow_html=True)
except Exception as e:
    st.error(f"Could not load email list: {e}")
