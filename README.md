python validate_mis.py --input input/input.xlsx --api_key sk_TGYHV9HFWdBDJVVYZnlrWGdyb3FYeq1PsJTPZ64nrBsSwkvTRILG


pip install groq pandas openpyxl



Parsing — Reads the 3-row multi-header structure, groups rows by SI → IMM → BOR blocks, and uses NUMBER_OF_BORROWERS to know how many BOR rows belong to each SI group.
Validation via Groq LLM — Each group is sent as a structured JSON payload with a detailed prompt covering: PAN format & fake patterns, mobile number length (your data has 11-digit numbers!), email presence, date of birth & age range, test/dummy names, city-state geographic consistency, PIN codes, address completeness, and cross-record checks (BOR count vs declared number, duplicate PANs).
Output Excel — 3 sheets: Validation Summary (one row per group, color-coded PASS/FAIL), Validation Details (one row per issue with CRITICAL/WARNING/INFO color coding), and Run Info (metadata). A timestamped log file is also written.



Input layer
input1_.xlsx — multi-header SI / IMM / BOR grouped rows
Excel parser — parse_excel()
Reads 3-row multi-headers · groups SI → IMM → BOR · yields loan group dicts
Agent orchestrator — run_validation_agent()
Iterates every group · manages retries · rate-limit sleep · collects results
LLM validation agent — validate_group_with_llm()
Groq API call · structured JSON prompt · 3-retry logic · parses response
Report builder
build_output_excel() → .xlsx
Logger
logging module → .txt file
Summary
sheet
Details
sheet
Run info
sheet
validation_log_*.txt
timestamped full trace



The five internal components inside validate_mis.py:
parse_excel() is the ingestion layer. It reads the file header-less and uses row 0/1/2 as separate header maps for SI, IMM, and BOR respectively. Every time it encounters a row with type SI it starts a new group, accumulates the following IMM and all BOR rows into that group, then closes it when the next SI appears.
run_validation_agent() is the orchestrator. It drives the loop, calls the parser, calls the LLM validator for each group, collects all results, and triggers the report builder. It also enforces a 0.5s sleep between groups to respect Groq's rate limits.
validate_group_with_llm() is the intelligence core. It serialises the group into a JSON payload, passes it to Groq with the system prompt, handles JSON parsing of the response, and retries up to 3 times with exponential backoff on failure.
SYSTEM_PROMPT is the validation ruleset. It instructs the LLM to validate PAN format, mobile number length, email presence, name quality, date of birth validity, geographic consistency (city vs state), PIN codes, declared borrower count vs actual BOR rows, and duplicate PANs — returning a structured JSON object every time.
build_output_excel() writes three sheets: Validation Summary (one row per group, color-coded status), Validation Details (one row per issue, severity color-coded red/yellow/green), and Run Info (timestamp, counts, model used).


"""
=============================================================================
  MIS DATA VALIDATION AGENT  —  Powered by Groq LLM
  Validates SI / IMM / BOR grouped rows from multi-header Excel input
  Outputs: validation_report.xlsx  +  validation_log.txt
=============================================================================
  USAGE:
      python validate_mis.py --input input1_.xlsx --api_key YOUR_GROQ_KEY
  OR set env var:
      export GROQ_API_KEY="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"
      python validate_mis.py --input input1_.xlsx
=============================================================================
"""
