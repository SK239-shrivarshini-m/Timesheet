import base64
import json
import logging
import os
import tempfile
import winreg

import boto3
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


def _build_airtel_prompt() -> str:
    """Build the Airtel Bank prompt with the previous calendar month injected."""
    from datetime import date, timedelta

    today = date.today()
    target_month = today.month - 1 or 12
    target_year = today.year if today.month != 1 else today.year - 1

    target_month_name = date(target_year, target_month, 1).strftime("%B")

    if target_month == 12:
        next_month_first_day = date(target_year + 1, 1, 1)
    else:
        next_month_first_day = date(target_year, target_month + 1, 1)
    last_day = (next_month_first_day - timedelta(days=1)).day

    target_start = f"{target_year}-{target_month:02d}-01"
    target_end   = f"{target_year}-{target_month:02d}-{last_day:02d}"

    return get_prompt(
        "airtelbank",
        schema=json.dumps(OUTPUT_SCHEMA, indent=2),
        target_month_name=target_month_name,
        target_year=target_year,
        target_month=f"{target_month:02d}",
        target_start=target_start,
        target_end=target_end,
        fixed_days=last_day,
    )


def _get_prompt(client_name: str) -> str:
    return _build_airtel_prompt()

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


# ── PDF → images ──────────────────────────────────────────────────────────────

def _pdf_to_rendered_images(pdf_path: str) -> list:
    """Render each page as JPEG — lower scale to keep payload under Bedrock limits."""
    doc = fitz.open(pdf_path)
    mat = fitz.Matrix(1.5, 1.5)   # was 2.5 — reduces payload ~64%
    result = []
    for i, page in enumerate(doc):
        pix = page.get_pixmap(matrix=mat, alpha=False)
        b64 = base64.standard_b64encode(pix.tobytes("jpeg", jpg_quality=75)).decode("utf-8")
        result.append((b64, "image/jpeg"))
        logger.info("Rendered page %d: %dx%d px (%.1f KB)",
                    i + 1, pix.width, pix.height, len(b64) * 0.75 / 1024)
    doc.close()
    if not result:
        raise RuntimeError(f"No pages found in PDF: {pdf_path}")
    return result


def _pdf_to_embedded_images(pdf_path: str) -> list:
    """Extract embedded images — used for Word files."""
    doc = fitz.open(pdf_path)
    result = []
    for i, page in enumerate(doc):
        for img in page.get_images(full=True):
            base_img = doc.extract_image(img[0])
            b64 = base64.standard_b64encode(base_img["image"]).decode("utf-8")
            result.append((b64, f"image/{base_img['ext']}"))
    doc.close()
    return result


# ── Bedrock call ──────────────────────────────────────────────────────────────

def _call_bedrock(page_images: list, prompt: str) -> dict:
    import time
    content = []
    for i, (b64, media_type) in enumerate(page_images):
        content.append({
            "image": {
                "format": media_type.split("/")[1],
                "source": {"bytes": base64.standard_b64decode(b64)},
            }
        })
        content.append({"text": f"[Image {i + 1} of {len(page_images)}]"})
    content.append({"text": prompt + CONFIDENCE_INSTRUCTION})

    logger.info("Sending %d image(s) to Bedrock converse (%s)", len(page_images), BEDROCK_MODEL)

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

    return json.loads(raw)


# ── Public entry points ───────────────────────────────────────────────────────

def extract_from_path(file_path: str, client_name: str) -> dict:
    """Extract timesheet from a file path. Used for direct script execution."""
    ext = os.path.splitext(file_path)[1].lower()
    if ext not in (".xlsx", ".xls", ".docx", ".pdf"):
        raise ValueError(f"Unsupported file type '{ext}'")

    prompt = _get_prompt(client_name)

    if ext in (".xlsx", ".xls"):
        pdf_path    = _xlsx_to_pdf(file_path)
        page_images = _pdf_to_rendered_images(pdf_path)
    elif ext == ".docx":
        pdf_path    = _docx_to_pdf(file_path)
        page_images = _pdf_to_rendered_images(pdf_path)
    else:
        # .pdf — render directly, no conversion needed
        page_images = _pdf_to_rendered_images(file_path)

    output = _call_bedrock(page_images, prompt)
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
    try:
        if ext in (".xlsx", ".xls"):
            pdf_path    = _xlsx_to_pdf(tmp_path)
            page_images = _pdf_to_rendered_images(pdf_path)
        elif ext == ".docx":
            pdf_path    = _docx_to_pdf(tmp_path)
            page_images = _pdf_to_rendered_images(pdf_path)
        else:
            # .pdf — render directly, no conversion needed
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

        output = _call_bedrock(page_images, prompt)

        # ── Save final output ─────────────────────────────────────────────
        try:
            import datetime
            out_dir  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "claude_outputs")
            os.makedirs(out_dir, exist_ok=True)
            ts       = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            out_path = os.path.join(out_dir, f"claude_{ts}.json")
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
        try:
            with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
                tmp.write(file_bytes)
                tmp_path = tmp.name

            if ext in (".xlsx", ".xls"):
                pdf_path   = _xlsx_to_pdf(tmp_path)
                page_images = _pdf_to_rendered_images(pdf_path)
            elif ext == ".docx":
                pdf_path   = _docx_to_pdf(tmp_path)
                page_images = _pdf_to_rendered_images(pdf_path)
            else:
                page_images = _pdf_to_rendered_images(tmp_path)

            logger.info("[APP] '%s' → %d image(s), calling Bedrock", filename, len(page_images))
            output = _call_bedrock(page_images, prompt)

            # LLM may return a list (multi-employee sheet) or a single dict
            if isinstance(output, list):
                for rec in output:
                    if isinstance(rec, dict):
                        results.append(rec)
            else:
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
