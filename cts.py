import base64
import json
import logging
import os
import re
import tempfile
import winreg

import boto3
import docx  # python-docx — used to pull week-label paragraph text out of .docx uploads
import fitz  # PyMuPDF
import pythoncom
import win32com.client
from docx2pdf import convert

from botocore.config import Config

from constants import CONFIDENCE_INSTRUCTION
from schema import OUTPUT_SCHEMA
from prompt_loader import get_prompt

logger = logging.getLogger(__name__)

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "ap-south-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL", "arn:aws:bedrock:ap-south-1:019398996451:application-inference-profile/03i5rpyxhzwt")

# longer timeout — large image payloads need more time
_bedrock_client = boto3.client(
    "bedrock-runtime",
    region_name=BEDROCK_REGION,
    config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
)

# ── Prompt ────────────────────────────────────────────────────────────────────

def _build_prompt() -> str:
    return get_prompt("cts", schema=json.dumps(OUTPUT_SCHEMA, indent=2))


def _get_prompt(client_name: str) -> str:
    name = client_name.strip().lower()
    if "cognizant" in name or name == "cts":
        return _build_prompt()
    return _build_prompt()

# ── Trusted location helpers ──────────────────────────────────────────────────

def _add_trusted_location(reg_path: str, folder: str):
    try:
        root = winreg.OpenKey(winreg.HKEY_CURRENT_USER, reg_path, 0, winreg.KEY_ALL_ACCESS)
        i = 0
        while True:
            try:
                winreg.OpenKey(root, f"Location{i}")
                i += 1
            except FileNotFoundError:
                break
        sub = winreg.CreateKey(root, f"Location{i}")
        winreg.SetValueEx(sub, "Path",            0, winreg.REG_SZ,    folder.rstrip("\\") + "\\")
        winreg.SetValueEx(sub, "AllowSubFolders", 0, winreg.REG_DWORD, 1)
        winreg.SetValueEx(sub, "Description",     0, winreg.REG_SZ,    "AutoTrusted by script")
        winreg.CloseKey(sub)
        winreg.CloseKey(root)
    except Exception as e:
        logger.warning("Trusted location not set: %s", e)


def _add_trusted_location_excel(folder: str):
    _add_trusted_location(r"SOFTWARE\Microsoft\Office\16.0\Excel\Security\Trusted Locations", folder)


def _add_trusted_location_word(folder: str):
    _add_trusted_location(r"SOFTWARE\Microsoft\Office\16.0\Word\Security\Trusted Locations", folder)


# ── File conversion ───────────────────────────────────────────────────────────

def _xlsx_to_pdf(xlsx_path: str) -> str:
    abs_path = os.path.abspath(xlsx_path)
    pdf_path = os.path.splitext(abs_path)[0] + ".pdf"
    _add_trusted_location_excel(os.path.dirname(abs_path))
    pythoncom.CoInitialize()
    try:
        # DispatchEx always spawns a brand-new Excel process, avoiding stale
        # COM object reuse which causes "Property can not be set" on .Visible
        excel = win32com.client.DispatchEx("Excel.Application")
        try:
            excel.Visible = False
        except Exception:
            pass  # some versions ignore this safely
        try:
            excel.DisplayAlerts = False
        except Exception:
            pass
        try:
            excel.AutomationSecurity = 1
        except Exception:
            pass
        try:
            wb = excel.Workbooks.Open(
                abs_path, UpdateLinks=0, ReadOnly=True,
                IgnoreReadOnlyRecommended=True, Notify=False, CorruptLoad=1,
            )
            if wb is None:
                raise RuntimeError(f"Excel could not open: {abs_path}")
            wb.ExportAsFixedFormat(0, pdf_path)
            wb.Close(False)
        finally:
            excel.Quit()
    finally:
        pythoncom.CoUninitialize()
    logger.info("Excel → PDF: %s", pdf_path)
    return pdf_path


def _docx_to_pdf(docx_path: str) -> str:
    abs_path = os.path.abspath(docx_path)
    pdf_path = os.path.splitext(abs_path)[0] + ".pdf"
    _add_trusted_location_word(os.path.dirname(abs_path))
    pythoncom.CoInitialize()
    try:
        convert(abs_path, pdf_path)
    finally:
        pythoncom.CoUninitialize()
    logger.info("DOCX → PDF: %s", pdf_path)
    return pdf_path


def _extract_docx_week_labels(docx_path: str) -> list:
    """Pull the non-empty paragraph text out of the source .docx (e.g.
    "Week 1: 27th Jun to 3rd July"). These labels are the ONLY reliable signal
    for which calendar month a week's screenshot belongs to when the week
    straddles a month boundary — the screenshot's own day-number column
    headers (27, 28, 29, 30, 1, 2, 3) never show the month. Returns [] on
    any read failure — callers treat that as "no labels available."
    """
    try:
        d = docx.Document(docx_path)
        labels = [p.text.strip() for p in d.paragraphs if p.text.strip()]
        logger.info("Extracted %d week-label paragraph(s) from '%s': %s",
                    len(labels), os.path.basename(docx_path), labels)
        return labels
    except Exception as e:
        logger.warning("Could not extract paragraph text from '%s': %s", docx_path, e)
        return []


# ── PDF → images ──────────────────────────────────────────────────────────────

def _pdf_to_rendered_images(pdf_path: str) -> list:
    """Render each page as JPEG — lower scale to keep payload under Bedrock limits."""
    doc = fitz.open(pdf_path)
    mat = fitz.Matrix(2.0, 2.0)
    result = []
    for i, page in enumerate(doc):
        pix = page.get_pixmap(matrix=mat, alpha=False)
        b64 = base64.standard_b64encode(pix.tobytes("jpeg", jpg_quality=88)).decode("utf-8")
        result.append((b64, "image/jpeg"))
        logger.info("Rendered page %d: %dx%d px (%.1f KB)",
                    i + 1, pix.width, pix.height, len(b64) * 0.75 / 1024)
    doc.close()
    if not result:
        raise RuntimeError(f"No pages found in PDF: {pdf_path}")
    return result


def _pdf_to_embedded_images(pdf_path: str) -> list:
    """Extract the ORIGINAL embedded images (e.g. pasted SAP screenshots) straight
    out of the PDF, with no page re-rasterization and no re-compression. This
    preserves the exact pixels of the source screenshot, which matters a lot for
    reading fine grid lines and telling empty vs. filled cells apart."""
    doc = fitz.open(pdf_path)
    result = []
    for page in doc:
        for img in page.get_images(full=True):
            base_img = doc.extract_image(img[0])
            b64 = base64.standard_b64encode(base_img["image"]).decode("utf-8")
            result.append((b64, f"image/{base_img['ext']}"))
    doc.close()
    return result


def _get_page_images(pdf_path: str, prefer_embedded: bool) -> list:
    """Pick the highest-fidelity image source available. For files that are
    just pasted screenshots (typically .docx timesheets), the embedded originals
    are far sharper than a re-rasterized page and should be preferred. Falls
    back to full-page rendering if no embedded images are found."""
    if prefer_embedded:
        embedded = _pdf_to_embedded_images(pdf_path)
        if embedded:
            logger.info("Using %d embedded (original-quality) image(s) instead of page rasterization", len(embedded))
            return embedded
        logger.info("No embedded images found — falling back to page rasterization")
    return _pdf_to_rendered_images(pdf_path)


# ── Bedrock call ──────────────────────────────────────────────────────────────

def _call_bedrock(page_images: list, prompt: str, source_filename: str = "", page_labels: list = None) -> dict:
    """page_labels, if provided, should be a list of text strings the same
    length as page_images (or shorter — missing entries fall back to the
    generic "[Image N of M]" marker). Each label is sent as its own text
    block immediately before its corresponding image, so the model can anchor
    that image's columns to the correct calendar month instead of guessing
    from bare day-number headers alone."""
    import time
    content = []
    for i, (b64, media_type) in enumerate(page_images):
        label = None
        if page_labels and i < len(page_labels) and page_labels[i]:
            label = page_labels[i]
        content.append({"text": label if label else f"[Image {i + 1} of {len(page_images)}]"})
        content.append({
            "image": {
                "format": media_type.split("/")[1],
                "source": {"bytes": base64.standard_b64decode(b64)},
            }
        })
    content.append({"text": prompt + CONFIDENCE_INSTRUCTION})

    logger.info("Sending %d image(s) to Bedrock converse (%s) for '%s' (labels=%s)",
                len(page_images), BEDROCK_MODEL, source_filename, bool(page_labels))

    last_err = None
    for attempt in range(1, 4):
        try:
            response = _bedrock_client.converse(
                modelId=BEDROCK_MODEL,
                messages=[{"role": "user", "content": content}],
                inferenceConfig={"maxTokens": 8192},
            )
            raw = response["output"]["message"]["content"][0]["text"]
            break
        except Exception as e:
            last_err = e
            wait = attempt * 10
            logger.warning("Bedrock attempt %d failed: %s — retrying in %ds", attempt, e, wait)
            time.sleep(wait)
    else:
        raise RuntimeError(f"Bedrock failed after 3 attempts: {last_err}") from last_err

    if "```json" in raw:
        raw = raw.split("```json")[1].split("```")[0].strip()
    elif "```" in raw:
        raw = raw.split("```")[1].split("```")[0].strip()

    parsed = json.loads(raw)

    # ── Traceability: log identity extracted for THIS specific file right away.
    daily = parsed.get("daily_payload", {})
    logger.info(
        "Bedrock result for '%s' → EmployeeName=%r, PayPeriod=%r, ClientEmployeeCode=%r",
        source_filename,
        daily.get("EmployeeName"),
        daily.get("PayPeriod"),
        daily.get("ClientEmployeeCode"),
    )

    if not (daily.get("EmployeeName") or "").strip():
        logger.warning("Bedrock returned an EMPTY EmployeeName for '%s' — treat this result with suspicion.", source_filename)

    # ── Print every PL/H/CO ATTRIBUTE_N entry the model returned with its reason.
    pl_reasons = parsed.get("pl_reasons") or {}
    pl_entries = [
        (key, val) for key, val in daily.items()
        if key.startswith("ATTRIBUTE_") and re.match(r"^(PL|H|CO)", (val or "").upper())
    ]
    # Map ATTRIBUTE_N index to attendance_month to derive dates for logging
    if pl_entries:
        print(f"[CTS] Model returned {len(pl_entries)} PL/H/CO ATTRIBUTE_N entries for '{source_filename}':")
        for attr_key, attr_val in pl_entries:
            reason = pl_reasons.get(attr_key) or "no reason provided by model"
            print(f"  [CTS] {attr_key}={attr_val}  reason: {reason}")
    else:
        print(f"[CTS] No PL/H/CO entries returned by model for '{source_filename}'")

    # ── Auto-correct ATTRIBUTE_N when pl_reasons reveals a contradiction.
    _REVISE_RE = re.compile(r"(?:I revise|revised?|correct(?:ion)?|actually)[^\d]*(\d+(?:\.\d+)?)\s*hours?", re.IGNORECASE)
    _HOURS_RE  = re.compile(r"\b(\d+(?:\.\d+)?)\s*hours?\s*worked\b", re.IGNORECASE)

    for attr_key, reason in pl_reasons.items():
        if not attr_key.startswith("ATTRIBUTE_"):
            continue
        current_val = daily.get(attr_key, "")
        current_status = (current_val or "").strip().upper()
        if not re.match(r"^(PL|H|CO)", current_status):
            continue  # only fix PL/H/CO entries

        corrected_hours = None
        for pattern in (_REVISE_RE, _HOURS_RE):
            m = pattern.search(reason)
            if m:
                corrected_hours = float(m.group(1))
                break

        if corrected_hours and corrected_hours > 0:
            old_val = daily[attr_key]
            daily[attr_key] = str(int(corrected_hours) if corrected_hours == int(corrected_hours) else corrected_hours)
            print(
                f"  [CTS AUTO-CORRECT] {attr_key}: pl_reasons says {corrected_hours}h worked → "
                f"changed {old_val!r} → {daily[attr_key]!r}"
            )

    return parsed


# ── Public entry points ───────────────────────────────────────────────────────

def extract_from_path(file_path: str, client_name: str) -> dict:
    """Extract timesheet from a file path. Used for direct script execution."""
    ext = os.path.splitext(file_path)[1].lower()
    if ext not in (".xlsx", ".xls", ".docx", ".pdf"):
        raise ValueError(f"Unsupported file type '{ext}'")

    prompt = _get_prompt(client_name)
    filename = os.path.basename(file_path)
    page_labels = None

    if ext in (".xlsx", ".xls"):
        pdf_path    = _xlsx_to_pdf(file_path)
        page_images = _pdf_to_rendered_images(pdf_path)
    elif ext == ".docx":
        pdf_path    = _docx_to_pdf(file_path)
        page_images = _get_page_images(pdf_path, prefer_embedded=True)
        page_labels = _extract_docx_week_labels(file_path)
    else:
        page_images = _pdf_to_rendered_images(file_path)

    output = _call_bedrock(page_images, prompt, source_filename=filename, page_labels=page_labels)
    output["_source_filename"] = filename
    return output


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str) -> dict:
    """Extract timesheet from raw bytes. Used from Streamlit or other callers."""
    ext = os.path.splitext(filename)[1].lower()
    if ext not in (".xlsx", ".xls", ".docx", ".pdf"):
        raise ValueError(f"Unsupported file type '{ext}'")

    prompt = _get_prompt(client_name)

    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name

    pdf_path = None
    page_labels = None
    try:
        if ext in (".xlsx", ".xls"):
            pdf_path    = _xlsx_to_pdf(tmp_path)
            page_images = _pdf_to_rendered_images(pdf_path)
        elif ext == ".docx":
            pdf_path    = _docx_to_pdf(tmp_path)
            page_images = _get_page_images(pdf_path, prefer_embedded=True)
            page_labels = _extract_docx_week_labels(tmp_path)
        else:
            page_images = _pdf_to_rendered_images(tmp_path)

        # ── Save a copy of the PDF next to the original upload name ──────
        if pdf_path and os.path.exists(pdf_path):
            import shutil
            save_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "converted_pdfs")
            os.makedirs(save_dir, exist_ok=True)
            saved_name = os.path.splitext(filename)[0] + ".pdf"
            saved_path = os.path.join(save_dir, saved_name)
            shutil.copy2(pdf_path, saved_path)
            logger.info("PDF saved → %s", saved_path)

        output = _call_bedrock(page_images, prompt, source_filename=filename, page_labels=page_labels)
        output["_source_filename"] = filename

        try:
            import datetime
            out_dir  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "claude_outputs")
            os.makedirs(out_dir, exist_ok=True)
            ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            safe_name = re.sub(r"[^A-Za-z0-9_.-]", "_", os.path.splitext(filename)[0])
            out_path = os.path.join(out_dir, f"claude_{ts}_{safe_name}.json")
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(output, f, indent=2, ensure_ascii=False)
            logger.info("Output saved → %s", out_path)
        except Exception as e:
            logger.warning("Could not save output: %s", e)

        return output
    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass
        if pdf_path and os.path.exists(pdf_path):
            try:
                os.unlink(pdf_path)
            except Exception:
                pass


def extract_from_multi_bytes(
    files: list,
    client_name: str = "",
) -> list:
    """Process each attachment separately (one Bedrock call per file) and return a list of records."""
    prompt  = _get_prompt(client_name)
    results = []

    for file_bytes, filename in files:
        ext = os.path.splitext(filename)[1].lower()
        if ext not in (".xlsx", ".xls", ".docx", ".pdf"):
            logger.warning("[APP] Skipping unsupported attachment '%s'", filename)
            continue

        tmp_path = None
        pdf_path = None
        page_labels = None
        try:
            with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
                tmp.write(file_bytes)
                tmp_path = tmp.name

            if ext in (".xlsx", ".xls"):
                pdf_path    = _xlsx_to_pdf(tmp_path)
                page_images = _pdf_to_rendered_images(pdf_path)
            elif ext == ".docx":
                pdf_path    = _docx_to_pdf(tmp_path)
                page_images = _get_page_images(pdf_path, prefer_embedded=True)
                page_labels = _extract_docx_week_labels(tmp_path)
            else:
                page_images = _pdf_to_rendered_images(tmp_path)

            logger.info("[APP] '%s' → %d image(s), calling Bedrock", filename, len(page_images))
            output = _call_bedrock(page_images, prompt, source_filename=filename, page_labels=page_labels)
            output["_source_filename"] = filename
            results.append(output)

        except Exception as e:
            logger.error("[APP] Failed to process '%s': %s", filename, e)
        finally:
            for p in [tmp_path, pdf_path]:
                if p:
                    try:
                        os.unlink(p)
                    except Exception:
                        pass

    return results
