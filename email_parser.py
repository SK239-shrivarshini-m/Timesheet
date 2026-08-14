"""
email_parser.py — Extract client_name, month, and employee_name from a Graph API message.

Client resolution order:
  1. Sender email domain  → get_client_by_email_domain()
  2. LLM reads subject+body → raw name → resolve_client()
  3. resolve_client() on cleaned subject (when LLM returned null)
  4. Raw LLM name as-is
  5. "unknown"
"""

import re
import json
import os
import boto3
from botocore.config import Config
from email_db import get_client_by_email_domain
from client_resolver import resolve_client

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "ap-south-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL", "arn:aws:bedrock:ap-south-1:019398996451:application-inference-profile/03i5rpyxhzwt")

_bedrock = boto3.client(
    "bedrock-runtime",
    region_name=BEDROCK_REGION,
    config=Config(read_timeout=60, connect_timeout=10, retries={"max_attempts": 2}),
)


def _resolve_client_name(sender: str, raw_llm_name: str, subject: str = "") -> str:
    """Resolve client name from LLM output or subject. Domain lookup is handled upstream."""
    # Step 1 — resolve LLM name
    if raw_llm_name:
        match = resolve_client(raw_llm_name)
        if match:
            print(f"[EMAIL PARSER] Client via resolver: '{raw_llm_name}' → '{match.client_name}'")
            return match.client_name

    # Step 2 — LLM returned null, try subject directly
    if not raw_llm_name and subject:
        clean = re.sub(r"^(fw|fwd|re)\s*:\s*", "", subject.strip(), flags=re.I).strip()
        if clean:
            match = resolve_client(clean)
            if match:
                print(f"[EMAIL PARSER] Client via subject: '{clean}' → '{match.client_name}'")
                return match.client_name

    # Step 3 — use raw name as-is
    if raw_llm_name:
        print(f"[EMAIL PARSER] Client resolver no match, using raw: '{raw_llm_name}'")
        return raw_llm_name

    # Step 4 — nothing worked
    print(f"[EMAIL PARSER] Could not identify client for sender '{sender}'")
    return "unknown"


def extract_email_metadata(subject: str, body_text: str, sender: str) -> dict:
    """
    Returns:
        {
            "client_name":   str,
            "month":         "YYYY-MM",
            "employee_name": str | None,
        }

    Claude is ALWAYS called to extract month and employee_name.
    Domain lookup only overrides client_name — it never skips Claude.
    """
    # Domain lookup runs in parallel — only used to override client_name
    domain_client = get_client_by_email_domain(sender)
    if domain_client:
        print(f"[EMAIL PARSER] Client via domain: '{sender}' → '{domain_client}'")

    prompt = f"""You are parsing a timesheet-related email.
 
    Email subject: {subject}
    Sender: {sender}
    Email body (first 1500 chars):
    {body_text[:1500]}
    
    Extract the following and reply with ONLY valid JSON, no markdown:
    {{
    "client_name":   "<client/company name from the email — short codes like 'o2f', 'cba', 'fis' are valid; null only if truly absent>",
    "month":         "<YYYY-MM of the timesheet month, derived from subject/body; use most recent relative to today 2026-07-26>",
    "employee_name": "<employee full name if explicitly stated, else null>"
    }}
    """

    try:
        response = _bedrock.converse(
            modelId=BEDROCK_MODEL,
            messages=[{"role": "user", "content": [{"text": prompt}]}],
            inferenceConfig={"maxTokens": 150, "temperature": 0},
        )
        raw = response["output"]["message"]["content"][0]["text"].strip()
        raw = re.sub(r"^```[a-z]*\n?", "", raw)
        raw = re.sub(r"\n?```$", "", raw)
        result = json.loads(raw)

        month        = (result.get("month") or "").strip()
        employee_name = result.get("employee_name")

        # Domain match wins for client_name; otherwise resolve via LLM name
        if domain_client:
            client_name = domain_client
        else:
            raw_llm_name = (result.get("client_name") or "").lower().strip()
            client_name  = _resolve_client_name(sender, raw_llm_name, subject)

        print(f"[EMAIL PARSER] month='{month}', employee='{employee_name}'")
        return {
            "client_name":   client_name,
            "month":         month,
            "employee_name": employee_name,
        }

    except Exception as e:
        print(f"[EMAIL PARSER] Failed to parse email metadata: {e}")
        # Claude failed — still resolve client, month/employee unknown
        client_name = domain_client or _resolve_client_name(sender, "", subject)
        return {
            "client_name":   client_name,
            "month":         "",
            "employee_name": None,
        }
