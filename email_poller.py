"""
email_poller.py — Main polling loop.

Fetches emails received since the last poll (not isRead-based),
so it works even without Mail.ReadWrite permission.
Runs every 2 minutes.

Usage:
    python email_poller.py
"""

import time
import traceback
from datetime import datetime, timezone, timedelta
from dotenv import load_dotenv

load_dotenv()

from graph_client import fetch_emails_since
from email_processor import process_message

POLL_INTERVAL_SECONDS = 120  # 2 minutes


def run_once(since: datetime) -> datetime:
    """
    Fetch emails received after `since`, process each new one.
    Returns the timestamp to use as `since` for the next poll.
    """
    try:
        messages = fetch_emails_since(since, top=50)
        if not messages:
            print("[POLLER] No new emails.")
        else:
            print(f"[POLLER] {len(messages)} new email(s) to process.")
            for msg in messages:
                try:
                    process_message(msg)
                except Exception:
                    print(f"[POLLER] Unhandled error on message {msg.get('id','?')[:30]}:")
                    traceback.print_exc()
    except Exception:
        print("[POLLER] Error fetching emails:")
        traceback.print_exc()

    # Next poll fetches only emails after right now
    return datetime.now(timezone.utc)


def main():
    print(f"[POLLER] Starting — polling every {POLL_INTERVAL_SECONDS}s.")

    # On first run: look back 2 minutes so we catch any emails that
    # arrived just before startup, but don't reprocess old history.
    since = datetime.now(timezone.utc) - timedelta(seconds=POLL_INTERVAL_SECONDS)

    while True:
        since = run_once(since)
        print(f"[POLLER] Sleeping {POLL_INTERVAL_SECONDS}s…")
        time.sleep(POLL_INTERVAL_SECONDS)


if __name__ == "__main__":
    main()

