"""
s3_helper.py — Upload attachments / email body to S3.

S3 key structure:
    {client_name}/{month}/{message_id}/{filename}

Example:
    airtel/2026-06/AAMkAbc123/timesheet_june.xlsx
    sopra/2026-06/AAMkAbc456/body.html
"""

import os
import boto3

S3_BUCKET = os.environ.get("S3_BUCKET", "timesheet-attachments")
AWS_REGION = os.environ.get("AWS_REGION", "us-east-1")

_s3 = None


def _client():
    global _s3
    if _s3 is None:
        _s3 = boto3.client("s3", region_name=AWS_REGION)
    return _s3


def upload_bytes(
    data: bytes,
    client_name: str,
    month: str,
    message_id: str,
    filename: str,
    content_type: str = "application/octet-stream",
) -> str:
    """
    Upload raw bytes to S3 and return the full S3 path (s3://bucket/key).

    Args:
        data:         File bytes to upload.
        client_name:  Canonical client name (used as top-level folder).
        month:        YYYY-MM string (e.g. "2026-06").
        message_id:   Graph message id (sanitized as S3 folder).
        filename:     Object filename within the message folder.
        content_type: MIME type for the object.

    Returns:
        S3 URI, e.g. "s3://timesheet-attachments/airtel/2026-06/AAMkAbc/file.xlsx"
    """
    # Sanitize the message_id for use in an S3 key (Graph IDs are URL-safe already)
    safe_msg_id = message_id.replace("/", "_").replace("\\", "_")[:200]
    safe_client = client_name.lower().replace(" ", "_").replace("/", "_")

    key = f"{safe_client}/{month}/{safe_msg_id}/{filename}"
    _client().put_object(
        Bucket=S3_BUCKET,
        Key=key,
        Body=data,
        ContentType=content_type,
    )
    return f"s3://{S3_BUCKET}/{key}"


def generate_presigned_url(s3_uri: str, expires_in: int = 3600) -> str:
    """Convert an s3://bucket/key URI into a pre-signed HTTPS download URL."""
    s3_uri = s3_uri.removeprefix("s3://")
    bucket, _, key = s3_uri.partition("/")
    return _client().generate_presigned_url(
        "get_object",
        Params={"Bucket": bucket, "Key": key},
        ExpiresIn=expires_in,
    )


def upload_body_as_html(
    html_body: str,
    client_name: str,
    month: str,
    message_id: str,
) -> str:
    """Convenience wrapper: save the email HTML body as 'body.html' in S3."""
    return upload_bytes(
        data=html_body.encode("utf-8"),
        client_name=client_name,
        month=month,
        message_id=message_id,
        filename="body.html",
        content_type="text/html",
    )
