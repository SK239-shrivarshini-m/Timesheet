"""
graph_client.py — Microsoft Graph API client.

Polls the configured mailbox for unread emails, marks them read,
and returns structured message objects.

Required env vars:
    AZURE_TENANT_ID, AZURE_CLIENT_ID, AZURE_CLIENT_SECRET, GRAPH_MAILBOX
"""

import os
import time
import base64
import requests
from datetime import datetime, timezone
from dotenv import load_dotenv

load_dotenv()

TENANT_ID     = os.environ.get("AZURE_TENANT_ID",     "")
CLIENT_ID     = os.environ.get("AZURE_CLIENT_ID",     "")
CLIENT_SECRET = os.environ.get("AZURE_CLIENT_SECRET", "")
MAILBOX       = os.environ.get("GRAPH_MAILBOX",       "")

_TOKEN_URL  = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token"
_GRAPH_BASE = "https://graph.microsoft.com/v1.0"

# Token cache — Graph tokens are valid for ~3600s; refresh 60s early
_token: str        = ""
_token_expires_at: float = 0.0


def _get_token() -> str:
    """Return a valid bearer token, fetching a new one only when expired."""
    global _token, _token_expires_at
    if _token and time.time() < _token_expires_at:
        return _token
    resp = requests.post(
        _TOKEN_URL,
        data={
            "grant_type":    "client_credentials",
            "client_id":     CLIENT_ID,
            "client_secret": CLIENT_SECRET,
            "scope":         "https://graph.microsoft.com/.default",
        },
        timeout=15,
    )
    resp.raise_for_status()
    body = resp.json()
    _token            = body["access_token"]
    _token_expires_at = time.time() + body.get("expires_in", 3600) - 60
    print("[GRAPH] New access token acquired.")
    return _token


def _headers() -> dict:
    return {
        "Authorization": f"Bearer {_get_token()}",
        "Content-Type":  "application/json",
    }


def _raise_for_graph_error(resp: requests.Response):
    """Raise with a readable Graph error message."""
    if not resp.ok:
        try:
            err = resp.json().get("error", {})
            msg = f"{err.get('code','?')}: {err.get('message','?')}"
        except Exception:
            msg = resp.text
        raise RuntimeError(f"[GRAPH] HTTP {resp.status_code} — {msg}")


def fetch_emails_since(since: datetime, top: int = 50) -> list[dict]:
    """
    Return emails received after `since` (UTC datetime).
    Does NOT rely on isRead — safe even without Mail.ReadWrite permission.
    """
    if not MAILBOX:
        raise RuntimeError("[GRAPH] GRAPH_MAILBOX env var is not set.")

    # Graph expects ISO 8601 UTC: 2026-07-26T10:00:00Z
    since_str = since.strftime("%Y-%m-%dT%H:%M:%SZ")
    url = (
        f"{_GRAPH_BASE}/users/{MAILBOX}/mailFolders/inbox/messages"
        f"?$filter=receivedDateTime ge {since_str}"
        f"&$top={top}"
        f"&$orderby=receivedDateTime asc"
        f"&$select=id,conversationId,subject,from,toRecipients,"
        f"body,hasAttachments,receivedDateTime"
        f"&$expand=attachments"
    )
    resp = requests.get(url, headers=_headers(), timeout=30)
    _raise_for_graph_error(resp)
    messages = resp.json().get("value", [])
    print(f"[GRAPH] Fetched {len(messages)} email(s) since {since_str} from {MAILBOX}.")
    return messages


def get_message_mime(message_id: str) -> bytes:
    """Return the raw RFC 2822 MIME bytes for a message (used to store as .eml)."""
    url = f"{_GRAPH_BASE}/users/{MAILBOX}/messages/{message_id}/$value"
    resp = requests.get(
        url,
        headers={**_headers(), "Accept": "message/rfc822"},
        timeout=60,
    )
    _raise_for_graph_error(resp)
    return resp.content


def get_attachment_bytes(message_id: str, attachment_id: str) -> bytes:
    """Download a single attachment and return its raw bytes."""
    url = (
        f"{_GRAPH_BASE}/users/{MAILBOX}/messages/{message_id}"
        f"/attachments/{attachment_id}"
    )
    resp = requests.get(url, headers=_headers(), timeout=60)
    _raise_for_graph_error(resp)
    return base64.b64decode(resp.json()["contentBytes"])


def mark_as_read(message_id: str):
    """Mark a message as read. Fails silently if Mail.ReadWrite is not granted."""
    url = f"{_GRAPH_BASE}/users/{MAILBOX}/messages/{message_id}"
    try:
        resp = requests.patch(url, headers=_headers(), json={"isRead": True}, timeout=15)
        _raise_for_graph_error(resp)
    except Exception as e:
        print(f"[GRAPH] Warning: could not mark message as read ({e}). "
              f"Add Mail.ReadWrite permission in Azure to enable this.")
