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
from botocore.config import Config


from constants import CONFIDENCE_INSTRUCTION
from schema import OUTPUT_SCHEMA
from prompt_loader import get_prompt

logger = logging.getLogger(__name__)

BEDROCK_REGION = os.environ.get("BEDROCK_REGION", "ap-south-1")
BEDROCK_MODEL  = os.environ.get("BEDROCK_MODEL", "arn:aws:bedrock:ap-south-1:019398996451:application-inference-profile/03i5rpyxhzwt")



def _build_unilever_prompt() -> str:
    return get_prompt("unilever", schema=json.dumps(OUTPUT_SCHEMA, indent=2))


def _get_prompt(client_name: str) -> str:
    return get_prompt(client_name, schema=json.dumps(OUTPUT_SCHEMA, indent=2))
    
    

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





# ── File conversion ───────────────────────────────────────────────────────────

def _xlsx_to_pdf(xlsx_path: str) -> str:
    abs_path = os.path.abspath(xlsx_path)
    pdf_path = os.path.splitext(abs_path)[0] + ".pdf"
    _add_trusted_location_excel(os.path.dirname(abs_path))
    pythoncom.CoInitialize()
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        try:
            excel.Visible = False
        except Exception:
            pass
        try:
            excel.DisplayAlerts = False
        except Exception:
            pass
        excel.AutomationSecurity = 1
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





# ── PDF → images ──────────────────────────────────────────────────────────────

def _pdf_to_rendered_images(pdf_path: str) -> list:
    """Render each page as JPEG."""
    doc = fitz.open(pdf_path)
    mat = fitz.Matrix(1.5, 1.5)
    result = []
    for i, page in enumerate(doc):
        pix = page.get_pixmap(matrix=mat, alpha=False)
        b64 = base64.standard_b64encode(pix.tobytes("jpeg", jpg_quality=75)).decode("utf-8")
        result.append((b64, "image/jpeg"))
        logger.info("Rendered page %d: %dx%d px", i + 1, pix.width, pix.height)
    doc.close()
    if not result:
        raise RuntimeError(f"No pages found in PDF: {pdf_path}")
    return result





# ── Bedrock call ──────────────────────────────────────────────────────────────

_bedrock_client = boto3.client(
    "bedrock-runtime",
    region_name=BEDROCK_REGION,
    config=Config(read_timeout=300, connect_timeout=10, retries={"max_attempts": 2}),
)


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
    if ext not in (".xlsx", ".xls", ".pdf"):
        raise ValueError(f"Unsupported file type '{ext}'")

    prompt = _get_prompt(client_name)

    if ext in (".xlsx", ".xls"):
        pdf_path    = _xlsx_to_pdf(file_path)
        page_images = _pdf_to_rendered_images(pdf_path)
    else:
        page_images = _pdf_to_rendered_images(file_path)

    output = _call_bedrock(page_images, prompt)
    return output


def extract_from_bytes(file_bytes: bytes, filename: str, client_name: str) -> dict:
    """Extract timesheet from raw bytes."""
    ext = os.path.splitext(filename)[1].lower()
    if ext not in (".xlsx", ".xls", ".pdf"):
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
        else:
            page_images = _pdf_to_rendered_images(tmp_path)

        output = _call_bedrock(page_images, prompt)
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


def extract_from_multi_bytes(files: list, client_name: str = "") -> list:
    """Process each attachment separately and return combined results."""
    all_results = []
    for file_bytes, filename in files:
        result = extract_from_bytes(file_bytes, filename, client_name)
        if isinstance(result, list):
            all_results.extend(result)
        else:
            all_results.append(result)
    return all_results


def extract_from_body(body_text: str, client_name: str, holidays: list[str] = None) -> dict | list:
    """
    Two-step extraction from email body:
      Step 1: LLM reads body → returns employee names
      Step 2: Fetch holidays per employee from DB
      Step 3: LLM reads body + holidays → returns attendance JSON
    """
    import time
    from holidays_date import get_employee_holidays

    # ── Step 1: Extract employee names from body ──────────────────────────────
    step1_prompt = (
        "Read the email body below and extract ALL employee names mentioned.\n"
        "Return ONLY a JSON array of strings, e.g. [\"John Doe\", \"Jane Smith\"].\n"
        "No markdown, no explanation — just the JSON array."
    )

    content_step1 = [
        {"text": body_text},
        {"text": step1_prompt},
    ]

    logger.info("Step 1: Extracting employee names from body")
    last_err = None
    for attempt in range(1, 4):
        try:
            resp = _bedrock_client.converse(
                modelId=BEDROCK_MODEL,
                messages=[{"role": "user", "content": content_step1}],
                inferenceConfig={"maxTokens": 2048},
            )
            raw_names = resp["output"]["message"]["content"][0]["text"]
            break
        except Exception as e:
            last_err = e
            time.sleep(attempt * 10)
    else:
        raise RuntimeError(f"Step 1 failed after 3 attempts: {last_err}") from last_err

    if "```json" in raw_names:
        raw_names = raw_names.split("```json")[1].split("```")[0].strip()
    elif "```" in raw_names:
        raw_names = raw_names.split("```")[1].split("```")[0].strip()

    employee_names = json.loads(raw_names)
    if not isinstance(employee_names, list):
        employee_names = []
    logger.info("Step 1 result: %d employee(s) found: %s", len(employee_names), employee_names)

    # ── Step 2: Fetch holidays for each employee ──────────────────────────────
    emp_holidays = {}
    if employee_names:
        emp_holidays = get_employee_holidays(
            employee_names=employee_names,
            client_name=client_name,
        )
    logger.info("Step 2: Fetched holidays for %d employee(s)", len(emp_holidays))

    # ── Step 3: Send body + holidays to LLM for final extraction ──────────────
    all_results = []
    for emp_name in employee_names:
        holiday_dates = emp_holidays.get(emp_name, {}).get("holidays", [])
        holidays_str = "\n".join(holiday_dates) if holiday_dates else "No holidays provided"

        prompt = get_prompt(
            "unilever_body",
            schema=json.dumps(OUTPUT_SCHEMA, indent=2),
            holidays=holidays_str,
        )

        content_step3 = [
            {"text": body_text},
            {"text": f"Extract attendance ONLY for employee: {emp_name}\n\n" + prompt + CONFIDENCE_INSTRUCTION},
        ]

        print(f"\n[DEBUG] Employee: {emp_name} | Holiday Dates: {holiday_dates}\n")
        logger.info("Step 3: Extracting attendance for '%s' (%d holidays)", emp_name, len(holiday_dates))
        last_err = None
        for attempt in range(1, 4):
            try:
                resp = _bedrock_client.converse(
                    modelId=BEDROCK_MODEL,
                    messages=[{"role": "user", "content": content_step3}],
                    inferenceConfig={"maxTokens": 16384},
                )
                raw = resp["output"]["message"]["content"][0]["text"]
                break
            except Exception as e:
                last_err = e
                time.sleep(attempt * 10)
        else:
            logger.error("Step 3 failed for '%s': %s", emp_name, last_err)
            continue

        if "```json" in raw:
            raw = raw.split("```json")[1].split("```")[0].strip()
        elif "```" in raw:
            raw = raw.split("```")[1].split("```")[0].strip()

        result = json.loads(raw)
        if isinstance(result, list):
            all_results.extend(result)
        else:
            all_results.append(result)

    return all_results if len(all_results) != 1 else all_results[0]
