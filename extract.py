import os
import re
import json
import pandas as pd
import ollama
import time
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─── Configuration ───────────────────────────────────────────────────────────
IMAGE_DIR    = "images"
EXCEL_OUTPUT = "hiring_data.xlsx"
MODEL_NAME   = "llava"

COLUMNS = [
    "Company Name",
    "Poster Name",
    "Position",
    "Required Experience",
    "Hiring Location",
    "Budget / Salary",
    "HR Name",
    "HR Email",
    "HR Phone",
    "Skills Required",
    "Company Info",
    "Other Useful Info",
    "Raw LLM Output",
    "Source File",
]

COL_WIDTHS = {
    "Company Name":       24,
    "Poster Name":        22,
    "Position":           28,
    "Required Experience":20,
    "Hiring Location":    20,
    "Budget / Salary":    22,
    "HR Name":            22,
    "HR Email":           32,
    "HR Phone":           18,
    "Skills Required":    38,
    "Company Info":       38,
    "Other Useful Info":  38,
    "Raw LLM Output":     50,
    "Source File":        38,
}
# ─────────────────────────────────────────────────────────────────────────────

PROMPT = """
You are extracting data from a LinkedIn hiring post screenshot. Read every pixel of text carefully.

Return a JSON array where each element is ONE job position from this post.
If there are multiple roles, create one JSON object per role.

JSON structure (use EXACTLY these keys):
[
  {
    "Company Name": "<The organisation doing the hiring. Look for company name in the post body, e.g. 'at XYZ Corp', 'join ABC Ltd', 'we are XYZ'. Must NOT be a job title. null if truly absent>",
    "Poster Name": "<The full name of the LinkedIn user at the very top of this post, shown next to their profile photo. This is a person's name, not a job title>",
    "Position": "<Exact job role being hired for, e.g. 'Flutter Developer', 'Full Stack Engineer'>",
    "Required Experience": "<Years or level, e.g. '2-4 years', 'Fresher', '5+ years'. null if not stated>",
    "Hiring Location": "<City, state, or 'Remote' or 'Hybrid'. null if not stated>",
    "HR Name": "<Name of recruiter/HR/contact person to reach. null if not present>",
    "HR Email": "<COPY the EXACT email address from the image including all characters. Look for the @ symbol. Do NOT redact, mask, or paraphrase. null if no email visible>",
    "HR Phone": "<COPY the EXACT phone/WhatsApp number from the image. Do NOT redact or mask digits. null if not visible>",
    "Budget / Salary": "<Salary, CTC, stipend, pay range. null if not mentioned>",
    "Skills Required": "<Comma-separated skills/tools/technologies. null if none>",
    "Company Info": "<Industry, company size, website, type. null if none>",
    "Other Useful Info": "<Work mode, application deadline, benefits. null if none>"
  }
]

CRITICAL RULES — READ CAREFULLY:
1. Return ONLY raw JSON. Zero markdown. Zero code fences. Zero explanations outside the JSON.
2. NEVER redact, censor, mask or partially hide any email, phone, or name. Copy them EXACTLY.
3. NEVER use placeholder text like "<full name...>" in values — those are instructions for you, not values.
4. NEVER invent data. If a field is not visible, use null.
5. Company Name = the employer organisation, NOT a job title, NOT the poster's name.
6. Poster Name = the LinkedIn profile name shown at the top of the post (a real person's name).
7. HR Email: look for any text containing @ anywhere in the image. Extract the full email exactly.
8. HR Phone: look for any sequence of digits (10+ digits, or starting with +91 / 0). Extract all digits + hyphens.
9. Remove brackets () [] <> from email and phone values only.
10. If one position, still return an array with one element.
"""


# ─── Helpers ─────────────────────────────────────────────────────────────────

def clean_json(raw: str) -> str:
    raw = raw.strip()
    raw = re.sub(r"^```(?:json)?\s*", "", raw, flags=re.IGNORECASE)
    raw = re.sub(r"\s*```$", "", raw)
    return raw.strip()


def clean_email(value) -> str:
    """Remove brackets, angle brackets, parens from email strings."""
    if not value or not isinstance(value, str):
        return value
    # Remove surrounding/embedded bracket types
    value = re.sub(r"[<>()\[\]]", "", value)
    return value.strip()


def clean_phone(value) -> str:
    """Remove brackets from phone numbers."""
    if not value or not isinstance(value, str):
        return value
    value = re.sub(r"[()<>\[\]]", "", value)
    return value.strip()


# Patterns that indicate the model redacted / hallucinated instead of extracting
_JUNK_PATTERNS = re.compile(
    r"(redacted|xxxxxx|\[hidden\]|\*+|<.*?>|not visible|not mentioned|not present|n/a)",
    re.IGNORECASE
)
# Null-like string values
_NULL_STRINGS = {"null", "none", "n/a", "not visible", "not mentioned",
                 "not present", "not available", "na", ""}


def clean_email(value) -> str:
    if not value or not isinstance(value, str):
        return None
    # Strip mailto: prefix (e.g. from markdown links)
    value = re.sub(r'mailto:', '', value, flags=re.IGNORECASE)
    # Remove brackets
    value = re.sub(r'[<>()\[\]]', '', value)
    value = value.strip()
    # If after cleaning it has no @, or looks redacted, return None
    if '@' not in value or _JUNK_PATTERNS.search(value):
        return None
    return value


def clean_phone(value) -> str:
    if not value or not isinstance(value, str):
        return None
    value = re.sub(r'[()<>\[\]]', '', value).strip()
    if _JUNK_PATTERNS.search(value):
        return None
    return value


def sanitise(col: str, val) -> object:
    """Return None for junk/placeholder values, otherwise return the cleaned value."""
    if val is None:
        return None
    if not isinstance(val, str):
        return val
    stripped = val.strip()
    if stripped.lower() in _NULL_STRINGS:
        return None
    if _JUNK_PATTERNS.search(stripped):
        return None
    # Catch prompt template leakage: values that still contain < > angle brackets
    if re.match(r'^<.+>$', stripped):
        return None
    return stripped or None


def process_image(image_path: str, index: int, total: int) -> list[dict]:
    filename = os.path.basename(image_path)
    print(f"[{index}/{total}] Processing: {filename} ...", end="", flush=True)
    t_start = time.time()

    try:
        response = ollama.chat(
            model=MODEL_NAME,
            messages=[{
                "role": "user",
                "content": PROMPT,
                "images": [image_path],
            }]
        )
        content = clean_json(response["message"]["content"])
        raw_output = content  # save for Raw LLM Output column
        parsed  = json.loads(content)
        if isinstance(parsed, dict):
            parsed = [parsed]

        rows = []
        for item in parsed:
            row = {}
            for col in COLUMNS:
                if col == "Source File":
                    row[col] = filename
                elif col == "Raw LLM Output":
                    row[col] = raw_output
                elif col == "HR Email":
                    row[col] = clean_email(item.get(col))
                elif col == "HR Phone":
                    row[col] = clean_phone(item.get(col))
                else:
                    row[col] = sanitise(col, item.get(col))
            rows.append(row)

        elapsed = time.time() - t_start
        print(f" ✓  ({len(rows)} position(s) found) [{elapsed:.1f}s]")
        return rows

    except json.JSONDecodeError:
        elapsed = time.time() - t_start
        print(f" ✗  JSON parse error [{elapsed:.1f}s]")
        try:
            print(f"   Raw: {content[:400]}")
        except Exception:
            pass
        return []
    except Exception as e:
        elapsed = time.time() - t_start
        print(f" ✗  Error: {e} [{elapsed:.1f}s]")
        return []



# ─── Excel helpers ────────────────────────────────────────────────────────────

HEADER_FILL   = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
HEADER_FONT   = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
EVEN_FILL     = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
ODD_FILL      = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
ROW_FONT      = Font(name="Calibri", size=10)
THIN_BORDER   = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"),  bottom=Side(style="thin"),
)


def style_header_row(ws):
    for col_idx, col_name in enumerate(COLUMNS, 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.value     = col_name
        cell.fill      = HEADER_FILL
        cell.font      = HEADER_FONT
        cell.border    = THIN_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def style_data_rows(ws, from_row: int):
    for row_idx in range(from_row, ws.max_row + 1):
        fill = EVEN_FILL if row_idx % 2 == 0 else ODD_FILL
        for col_idx in range(1, len(COLUMNS) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.fill      = fill
            cell.font      = ROW_FONT
            cell.border    = THIN_BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=True)


def set_col_widths(ws):
    for col_idx, col_name in enumerate(COLUMNS, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = COL_WIDTHS.get(col_name, 20)


def save_to_excel(new_rows: list[dict]):
    df_new = pd.DataFrame(new_rows, columns=COLUMNS)

    if os.path.exists(EXCEL_OUTPUT):
        # ── APPEND mode ───────────────────────────────────────────────────
        print(f"  Existing file found — appending {len(new_rows)} new row(s).")
        wb = load_workbook(EXCEL_OUTPUT)
        ws = wb.active

        # Find where existing data ends
        first_new_row = ws.max_row + 1

        # Write new data rows
        for row_data in new_rows:
            ws.append([row_data.get(col, "") or "" for col in COLUMNS])

        # Style only the newly added rows
        style_data_rows(ws, from_row=first_new_row)
        set_col_widths(ws)
        wb.save(EXCEL_OUTPUT)

    else:
        # ── CREATE mode ───────────────────────────────────────────────────
        print(f"  Creating new file with {len(new_rows)} row(s).")
        with pd.ExcelWriter(EXCEL_OUTPUT, engine="openpyxl") as writer:
            df_new.to_excel(writer, index=False, sheet_name="Hiring Data")
            wb = writer.book
            ws = wb.active

        # Re-open to apply full formatting
        wb = load_workbook(EXCEL_OUTPUT)
        ws = wb.active
        ws.title = "Hiring Data"
        style_header_row(ws)
        style_data_rows(ws, from_row=2)
        set_col_widths(ws)
        ws.freeze_panes = "A2"
        wb.save(EXCEL_OUTPUT)


# ─── Main ─────────────────────────────────────────────────────────────────────

def main():
    if not os.path.exists(IMAGE_DIR):
        os.makedirs(IMAGE_DIR)
        print(f"Created '{IMAGE_DIR}' folder. Place your screenshots there and re-run.")
        return

    image_files = sorted([
        os.path.join(IMAGE_DIR, f) for f in os.listdir(IMAGE_DIR)
        if f.lower().endswith(('.png', '.jpg', '.jpeg', '.webp'))
    ])

    if not image_files:
        print(f"No images found in '{IMAGE_DIR}' folder.")
        return

    total = len(image_files)
    print(f"\n{'='*60}")
    print(f"  LinkedIn Hiring Data Extractor")
    print(f"  Model  : {MODEL_NAME}")
    print(f"  Images : {total}")
    mode = "APPEND to existing" if os.path.exists(EXCEL_OUTPUT) else "CREATE new"
    print(f"  Output : {EXCEL_OUTPUT}  [{mode}]")
    print(f"{'='*60}\n")

    all_rows = []

    for i, img_path in enumerate(image_files, 1):
        rows = process_image(img_path, i, total)
        all_rows.extend(rows)
        time.sleep(0.5)

    print(f"\n{'='*60}")
    print(f"  Extracted : {len(all_rows)} total rows from {total} images")
    print(f"{'='*60}\n")

    if all_rows:
        save_to_excel(all_rows)
        print(f"\n  Saved → {EXCEL_OUTPUT}\n")
    else:
        print("  No data extracted. Check Ollama is running and llava is installed.\n")


if __name__ == "__main__":
    main()
