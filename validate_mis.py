import os
import sys
import json
import time
import argparse
import logging
from datetime import datetime
from typing import Optional

import pandas as pd
import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter

try:
    from groq import Groq
except ImportError:
    print("ERROR: 'groq' package not installed. Run: pip install groq")
    sys.exit(1)

LOG_FILE = f"validation_log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  [%(levelname)-8s]  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger("MIS_VALIDATOR")

SYSTEM_PROMPT = """
You are a senior data quality officer for a financial institution in India.
Your job is to validate loan application records (MIS data) and identify
data quality issues with ZERO tolerance for errors.

You will receive a structured JSON object representing one loan group containing:
  - SI  : Security Instrument (loan metadata)
  - IMM : Immovable asset details
  - BOR : One or more borrower records

Perform ALL of the following validations for every field present:

─────────────────────────────────────────────────────────────────
  BORROWER (BOR) VALIDATIONS
─────────────────────────────────────────────────────────────────
1. PAN CARD (INDIVIDUAL_PAN)
   - Flag obviously fake/test PANs (e.g., PPPPP0543L has all P's at start — suspicious)
   - Verify PAN format
   - Must be exactly 10 characters: 5 uppercase letters, 4 digits, 1 uppercase letter
   - Pattern: AAAAA0000A
   - Flag if all characters are same (e.g., AAAAA1111A)

2. MOBILE NUMBER (MOBILE_NUMBER)
   - Must be exactly 10 digits
   - Must start with 6, 7, 8, or 9 (valid Indian mobile prefixes)
   - Flag if length ≠ 10 (e.g., 11-digit numbers like 86899329230)
   - Flag obviously repeated/sequential digits

3. EMAIL (EMAIL)
   - Must contain @ and a valid domain
   - Flag if blank/null when type is Individual

4. DATE OF BIRTH (DATE_OF_BIRTH)
   - Must be a valid date
   - Accept ANY of these formats as valid: DD-MM-YYYY, YYYY-MM-DD, DD/MM/YYYY, YYYY-MM-DD HH:MM:SS
   - Examples of valid dates: 15-11-1992, 25-11-1992, 1987-10-22, 2025-01-01 00:00:00
   - Do NOT flag a date just because its format differs from YYYY-MM-DD
   - Only flag if the date is genuinely unparseable, nonsensical, or out of realistic range
   - Borrower age must be between 18 and 80 years (calculate from today's date)
   - Only flag inconsistent formats if mixing makes the data ambiguous (e.g. is 01-02-2000 Jan 2nd or Feb 1st?)   

5. NAME FIELDS (INDIVIDUAL_NAME, FATHER_MOTHER_NAME)
   - Flag test/dummy names (e.g., "Test Test Test", "SHAIK Tes", names ending in "Test")
   - Flag very short names (< 3 characters)
   - Flag names with numbers or special characters

6. GENDER — validate it is Male / Female / Other only

7. ADDRESS (ADDRESS_LINE_1, CITY, DISTRICT, STATE, PIN_CODE, COUNTRY)
   - PIN_CODE must be exactly 6 digits for India
   - STATE must be a real Indian state or union territory name (e.g., Maharashtra, Tamil Nadu, Delhi) — never "IND", "India", or any country name
   - COUNTRY must be "IND" or "India" — flag if a state name is mistakenly entered here instead of the country
   - Flag if CITY and DISTRICT are in different regions (e.g., city=Thane but state=Andhra Pradesh)
   - Flag generic/placeholder addresses

8. CITY SPELLING
   - Check if the city name is spelled correctly
   - Flag and suggest correction for common typos
     (e.g., "Kolkatta" → "Kolkata", "Bangaluru" → "Bengaluru", "Mumbay" → "Mumbai")

9. STATE SPELLING
   - Check if the state name is spelled correctly
   - Flag and suggest correction for common typos
     (e.g., "Gujrat" → "Gujarat", "Telanagana" → "Telangana", "Chattisgarh" → "Chhattisgarh")

10. CITY–STATE MISMATCH
    - Verify that the city actually belongs to the stated state in India
    - Flag mismatches with the correct state
      (e.g., city=Mumbai but state=Karnataka → should be Maharashtra;
              city=Hyderabad but state=Karnataka → should be Telangana)

11. PINCODE PLAUSIBILITY
    - Check if the PIN code is plausible for the given city and state
    - Flag if the PIN code prefix does not match the known postal circle for that state/city
      (e.g., PIN codes starting with 4 are Maharashtra/Goa/MP; starting with 6 are Kerala/TN)
    - Flag if the PIN code is a placeholder or obviously fake (e.g., 000000, 111111, 999999)

12. ADDRESS LINE NORMALISATION
    - Normalize ADDRESS_LINE_1 (and ADDRESS_LINE_2 if present) to proper Title Case
    - Flag if the address is in ALL CAPS or all lowercase
    - Suggest the Title Case version as the corrected value
      (e.g., "123 MG ROAD, NEAR BUS STAND" → "123 Mg Road, Near Bus Stand")

─────────────────────────────────────────────────────────────────
  SECURITY INSTRUMENT (SI) VALIDATIONS
─────────────────────────────────────────────────────────────────
13. NUMBER_OF_BORROWERS — must equal the actual count of BOR rows provided
14. TOTAL_SECURED_AMOUNT — must be a positive number
15. FINANCING_TYPE — must be a recognised type (Equitable Mortgage, etc.)
16. SI_CREATION_DATE — must be a valid past date

─────────────────────────────────────────────────────────────────
  IMMOVABLE ASSET (IMM) VALIDATIONS
─────────────────────────────────────────────────────────────────
17. ASSET_CATEGORY, ASSET_TYPE, ASSET_SUB_TYPE — must be non-empty
18. PIN_CODE — 6 digits for India
19. STATE must be a real Indian state or union territory name (e.g., Maharashtra, Tamil Nadu, Delhi) — never "IND", "India", or any country name
20. CITY — apply spelling correction (rule 8) and city–state mismatch check (rule 10)
21. LOCALITY / CITY — must be non-empty

─────────────────────────────────────────────────────────────────
  CROSS-RECORD CONSISTENCY
─────────────────────────────────────────────────────────────────
22. If NUMBER_OF_BORROWERS = N, verify exactly N BOR rows are present
23. BOR SERIAL_NUMBER should be sequential starting from 1
24. Check if any BOR borrowers share the same PAN (duplicate check)

─────────────────────────────────────────────────────────────────
  OUTPUT FORMAT — CRITICAL
─────────────────────────────────────────────────────────────────
Return ONLY a valid JSON object with this exact structure.
Do NOT include any explanation or markdown outside the JSON:

{
  "entity_mis_token": "<value>",
  "overall_status": "PASS" | "FAIL",
  "validation_issues": [
    {
      "row_type": "SI" | "IMM" | "BOR",
      "borrower_serial": <number or null>,
      "field": "<FIELD_NAME>",
      "issue": "<clear description of the problem>",
      "severity": "CRITICAL" | "WARNING" | "INFO"
    }
  ],
  "summary": "<1-2 sentence plain-English summary of overall data quality>"
}

If there are NO issues, return an empty list for validation_issues and set overall_status to "PASS".
"""


# ─────────────────────────────────────────────────────────────────────────────
#  DATA PARSING — Read and group rows from multi-header Excel
# ─────────────────────────────────────────────────────────────────────────────

def parse_excel(file_path: str) -> list[dict]:
    """
    Reads the multi-header Excel file and returns a list of loan groups.
    Each group = { 'SI': {...}, 'IMM': {...}, 'BOR': [...], 'ENTITY_MIS_TOKEN': '...' }
    """
    log.info(f"Reading Excel file: {file_path}")
    df = pd.read_excel(file_path, header=None, dtype=str)
    df = df.fillna("")

    # Extract header rows (rows 0, 1, 2)
    si_headers  = [str(v).strip() for v in df.iloc[0].tolist()]
    imm_headers = [str(v).strip() for v in df.iloc[1].tolist()]
    bor_headers = [str(v).strip() for v in df.iloc[2].tolist()]

    log.info(f"SI headers:  {[h for h in si_headers  if h and h != 'nan']}")
    log.info(f"IMM headers: {[h for h in imm_headers if h and h != 'nan']}")
    log.info(f"BOR headers: {[h for h in bor_headers if h and h != 'nan']}")

    groups = []
    current_group = None

    for idx in range(3, len(df)):
        row = df.iloc[idx]
        row_type = str(row.iloc[0]).strip().upper()
        values = [str(v).strip() for v in row.tolist()]

        if row_type == "SI":
            if current_group:
                groups.append(current_group)
            record = {si_headers[i]: values[i] for i in range(len(si_headers)) if si_headers[i] and si_headers[i] != "nan"}
            current_group = {
                "SI": record,
                "IMM": None,
                "BOR": [],
                "ENTITY_MIS_TOKEN": record.get("ENTITY_MIS_TOKEN", f"UNKNOWN_{idx}"),
            }
            log.info(f"  → Found SI row [{idx}]: ENTITY_MIS_TOKEN={current_group['ENTITY_MIS_TOKEN']}")

        elif row_type == "IMM" and current_group:
            record = {imm_headers[i]: values[i] for i in range(len(imm_headers)) if imm_headers[i] and imm_headers[i] != "nan"}
            current_group["IMM"] = record
            log.info(f"    → IMM row [{idx}]")

        elif row_type == "BOR" and current_group:
            record = {bor_headers[i]: values[i] for i in range(len(bor_headers)) if bor_headers[i] and bor_headers[i] != "nan"}
            current_group["BOR"].append(record)
            log.info(f"    → BOR row [{idx}]: serial={record.get('SERIAL_NUMBER','?')} PAN={record.get('INDIVIDUAL_PAN','?')}")

    if current_group:
        groups.append(current_group)

    log.info(f"Total loan groups parsed: {len(groups)}")
    return groups


# ─────────────────────────────────────────────────────────────────────────────
#  LLM VALIDATION AGENT
# ─────────────────────────────────────────────────────────────────────────────

def validate_group_with_llm(client: Groq, group: dict, model: str = "llama-3.3-70b-versatile") -> dict:
    """
    Sends a loan group to Groq LLM and returns structured validation result.
    """
    token = group["ENTITY_MIS_TOKEN"]
    log.info(f"  [LLM] Validating group: {token}")

    payload = {
        "ENTITY_MIS_TOKEN": token,
        "SI":  group["SI"],
        "IMM": group["IMM"],
        "BOR": group["BOR"],
        "BOR_COUNT_ACTUAL": len(group["BOR"]),
    }

    user_message = (
        "Validate the following loan application record and return ONLY the JSON response as specified.\n\n"
        f"```json\n{json.dumps(payload, indent=2, default=str)}\n```"
    )

    retries = 3
    for attempt in range(1, retries + 1):
        try:
            log.info(f"    → API call attempt {attempt}/{retries} for {token}")
            response = client.chat.completions.create(
                model=model,
                messages=[
                    {"role": "system", "content": SYSTEM_PROMPT},
                    {"role": "user",   "content": user_message},
                ],
                temperature=0.0,
                max_tokens=2000,
            )
            raw = response.choices[0].message.content.strip()

            # Strip markdown fences if present
            if raw.startswith("```"):
                raw = raw.split("```")[1]
                if raw.startswith("json"):
                    raw = raw[4:]
                raw = raw.strip()

            result = json.loads(raw)
            issue_count = len(result.get("validation_issues", []))
            status = result.get("overall_status", "UNKNOWN")
            log.info(f"    ✓ Response received — status={status}, issues={issue_count}")
            return result

        except json.JSONDecodeError as e:
            log.warning(f"    JSON parse error attempt {attempt}: {e}")
            log.debug(f"    Raw response: {raw[:500]}")
        except Exception as e:
            log.warning(f"    API error attempt {attempt}: {e}")
            if attempt < retries:
                time.sleep(2 ** attempt)

    log.error(f"    FAILED all retries for {token} — recording as ERROR")
    return {
        "entity_mis_token": token,
        "overall_status": "ERROR",
        "validation_issues": [{
            "row_type": "SYSTEM",
            "borrower_serial": None,
            "field": "LLM_CALL",
            "issue": "Failed to get LLM validation after 3 retries",
            "severity": "CRITICAL"
        }],
        "summary": "Validation could not be completed due to API error."
    }


# ─────────────────────────────────────────────────────────────────────────────
#  OUTPUT EXCEL GENERATOR
# ─────────────────────────────────────────────────────────────────────────────

SEVERITY_COLORS = {
    "CRITICAL": "FFCCCC",   # Light red
    "WARNING":  "FFF2CC",   # Light yellow
    "INFO":     "D9EAD3",   # Light green
    "ERROR":    "F4CCCC",   # Red
}

STATUS_COLORS = {
    "PASS":    "B7E1CD",
    "FAIL":    "F4C7C3",
    "ERROR":   "EA9999",
    "UNKNOWN": "CFE2F3",
}

def build_output_excel(results: list[dict], output_path: str):
    """
    Creates a professional validation report Excel with two sheets:
      1. Summary  — one row per ENTITY_MIS_TOKEN with overall status + issue count
      2. Details  — one row per validation issue
    """
    log.info(f"Building output Excel: {output_path}")

    wb = openpyxl.Workbook()

    # ── Sheet 1: Summary ──────────────────────────────────────────────────────
    ws_sum = wb.active
    ws_sum.title = "Validation Summary"

    header_font  = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill  = PatternFill("solid", fgColor="1F4E79")
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align   = Alignment(horizontal="left",   vertical="center", wrap_text=True)
    thin_border  = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"),  bottom=Side(style="thin")
    )

    sum_headers = [
        "ENTITY_MIS_TOKEN", "OVERALL_STATUS",
        "CRITICAL_ISSUES", "WARNING_ISSUES", "INFO_ISSUES",
        "TOTAL_ISSUES", "SUMMARY"
    ]
    ws_sum.append(sum_headers)
    for col, _ in enumerate(sum_headers, 1):
        cell = ws_sum.cell(1, col)
        cell.font      = header_font
        cell.fill      = header_fill
        cell.alignment = center_align
        cell.border    = thin_border

    ws_sum.row_dimensions[1].height = 30

    for r in results:
        issues = r.get("validation_issues", [])
        crit = sum(1 for i in issues if i.get("severity") == "CRITICAL")
        warn = sum(1 for i in issues if i.get("severity") == "WARNING")
        info = sum(1 for i in issues if i.get("severity") == "INFO")
        status = r.get("overall_status", "UNKNOWN")
        row_data = [
            r.get("entity_mis_token", ""),
            status,
            crit, warn, info,
            len(issues),
            r.get("summary", ""),
        ]
        ws_sum.append(row_data)
        row_num = ws_sum.max_row
        status_color = STATUS_COLORS.get(status, "FFFFFF")
        for col_idx, _ in enumerate(row_data, 1):
            cell = ws_sum.cell(row_num, col_idx)
            cell.border    = thin_border
            cell.alignment = left_align
            if col_idx == 2:
                cell.fill = PatternFill("solid", fgColor=status_color)
                cell.font = Font(name="Arial", bold=True, size=10)
            else:
                cell.font = Font(name="Arial", size=10)

    # Column widths — Summary
    widths = [22, 16, 14, 14, 12, 12, 70]
    for i, w in enumerate(widths, 1):
        ws_sum.column_dimensions[get_column_letter(i)].width = w

    # ── Sheet 2: Detailed Issues ──────────────────────────────────────────────
    ws_det = wb.create_sheet("Validation Details")

    det_headers = [
        "ENTITY_MIS_TOKEN", "OVERALL_STATUS",
        "ROW_TYPE", "BORROWER_SERIAL", "FIELD",
        "ISSUE_DESCRIPTION", "SEVERITY"
    ]
    ws_det.append(det_headers)
    for col, _ in enumerate(det_headers, 1):
        cell = ws_det.cell(1, col)
        cell.font      = header_font
        cell.fill      = header_fill
        cell.alignment = center_align
        cell.border    = thin_border

    ws_det.row_dimensions[1].height = 30

    for r in results:
        token  = r.get("entity_mis_token", "")
        status = r.get("overall_status", "UNKNOWN")
        issues = r.get("validation_issues", [])

        if not issues:
            row_data = [token, status, "—", "—", "—", "No issues found — data passed all checks.", "INFO"]
            ws_det.append(row_data)
            rn = ws_det.max_row
            for ci, _ in enumerate(row_data, 1):
                cell = ws_det.cell(rn, ci)
                cell.border    = thin_border
                cell.alignment = left_align
                cell.font      = Font(name="Arial", size=10)
                if ci == 7:
                    cell.fill = PatternFill("solid", fgColor=SEVERITY_COLORS["INFO"])
        else:
            for issue in issues:
                severity = issue.get("severity", "INFO")
                row_data = [
                    token,
                    status,
                    issue.get("row_type", ""),
                    str(issue.get("borrower_serial", "")) or "—",
                    issue.get("field", ""),
                    issue.get("issue", ""),
                    severity,
                ]
                ws_det.append(row_data)
                rn = ws_det.max_row
                sev_color = SEVERITY_COLORS.get(severity, "FFFFFF")
                for ci, _ in enumerate(row_data, 1):
                    cell = ws_det.cell(rn, ci)
                    cell.border    = thin_border
                    cell.alignment = left_align
                    cell.font      = Font(name="Arial", size=10)
                    if ci == 7:
                        cell.fill = PatternFill("solid", fgColor=sev_color)
                        cell.font = Font(name="Arial", bold=True, size=10)

    # Column widths — Details
    det_widths = [22, 14, 10, 16, 24, 75, 12]
    for i, w in enumerate(det_widths, 1):
        ws_det.column_dimensions[get_column_letter(i)].width = w

    # Freeze panes
    ws_sum.freeze_panes = "A2"
    ws_det.freeze_panes = "A2"

    # Auto-filter
    ws_sum.auto_filter.ref = ws_sum.dimensions
    ws_det.auto_filter.ref = ws_det.dimensions

    # ── Sheet 3: Metadata ─────────────────────────────────────────────────────
    ws_meta = wb.create_sheet("Run Info")
    ws_meta["A1"] = "MIS Validation Agent — Run Metadata"
    ws_meta["A1"].font = Font(name="Arial", bold=True, size=14, color="1F4E79")
    meta_rows = [
        ("Run Timestamp",     datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Total Groups",      len(results)),
        ("PASS",              sum(1 for r in results if r.get("overall_status") == "PASS")),
        ("FAIL",              sum(1 for r in results if r.get("overall_status") == "FAIL")),
        ("ERROR",             sum(1 for r in results if r.get("overall_status") == "ERROR")),
        ("Total Issues",      sum(len(r.get("validation_issues", [])) for r in results)),
        ("Log File",          LOG_FILE),
        ("Validation Model",  "llama-3.3-70b-versatile (Groq)"),
    ]
    for i, (k, v) in enumerate(meta_rows, 3):
        ws_meta[f"A{i}"] = k
        ws_meta[f"B{i}"] = v
        ws_meta[f"A{i}"].font = Font(name="Arial", bold=True, size=10)
        ws_meta[f"B{i}"].font = Font(name="Arial", size=10)
    ws_meta.column_dimensions["A"].width = 24
    ws_meta.column_dimensions["B"].width = 40

    wb.save(output_path)
    log.info(f"Output Excel saved: {output_path}")


# ─────────────────────────────────────────────────────────────────────────────
#  MAIN AGENT PIPELINE
# ─────────────────────────────────────────────────────────────────────────────

def run_validation_agent(input_file: str, api_key: str, output_file: str = "validation_report.xlsx"):
    log.info("=" * 70)
    log.info("   MIS DATA VALIDATION AGENT  —  START")
    log.info("=" * 70)
    log.info(f"Input  : {input_file}")
    log.info(f"Output : {output_file}")

    # 1. Parse Excel
    groups = parse_excel(input_file)
    log.info(f"\nParsed {len(groups)} loan groups from Excel.\n")

    # 2. Init Groq client
    client = Groq(api_key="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")
    log.info("Groq client initialised.")

    # 3. Validate each group
    all_results = []
    log.info("\n── Starting LLM Validation ────────────────────────────────────────\n")

    for i, group in enumerate(groups, 1):
        token = group["ENTITY_MIS_TOKEN"]
        log.info(f"[{i}/{len(groups)}] Processing: {token}")
        result = validate_group_with_llm(client, group)
        all_results.append(result)
        log.info(f"  ✓ Done — {result.get('overall_status')} | {len(result.get('validation_issues', []))} issues\n")
        time.sleep(0.5)   # Respect rate limits

    # 4. Build output Excel
    log.info("── Building Output Report ─────────────────────────────────────────")
    build_output_excel(all_results, output_file)

    # 5. Print summary
    pass_count  = sum(1 for r in all_results if r.get("overall_status") == "PASS")
    fail_count  = sum(1 for r in all_results if r.get("overall_status") == "FAIL")
    error_count = sum(1 for r in all_results if r.get("overall_status") == "ERROR")
    total_issues = sum(len(r.get("validation_issues", [])) for r in all_results)

    log.info("\n" + "=" * 70)
    log.info("   VALIDATION COMPLETE — SUMMARY")
    log.info("=" * 70)
    log.info(f"  Total Groups  : {len(all_results)}")
    log.info(f"  ✅ PASS        : {pass_count}")
    log.info(f"  ❌ FAIL        : {fail_count}")
    log.info(f"  ⚠️  ERROR       : {error_count}")
    log.info(f"  Total Issues  : {total_issues}")
    log.info(f"  Report saved  : {output_file}")
    log.info(f"  Log saved     : {LOG_FILE}")
    log.info("=" * 70)

    return all_results


# ─────────────────────────────────────────────────────────────────────────────
#  CLI ENTRY POINT
# ─────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="MIS Data Validation Agent — Validates loan data via Groq LLM"
    )
    parser.add_argument(
        "--input",  "-i",
        required=True,
        help="Path to input Excel file (e.g., input1_.xlsx)"
    )
    parser.add_argument(
        "--output", "-o",
        default="validation_report.xlsx",
        help="Output report Excel filename (default: validation_report.xlsx)"
    )
    parser.add_argument(
        "--api_key", "-k",
        default=os.environ.get("GROQ_API_KEY", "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"),
        help="Groq API key (or set GROQ_API_KEY env var)"
    )
    parser.add_argument(
        "--model", "-m",
        default="llama-3.3-70b-versatile",
        help="Groq model to use (default: llama-3.3-70b-versatile)"
    )

    args = parser.parse_args()

    if not args.api_key:
        print("\nERROR: Groq API key required.\n"
              "  Use --api_key YOUR_KEY  or  export GROQ_API_KEY='your_key'\n")
        sys.exit(1)

    if not os.path.exists(args.input):
        print(f"\nERROR: Input file not found: {args.input}\n")
        sys.exit(1)

    run_validation_agent(
        input_file=args.input,
        api_key=args.api_key,
        output_file=args.output,
    )