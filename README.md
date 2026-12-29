LLM-Powered QA Test Case Generator

Automates QA test-case authoring from plain-English workflow descriptions. Enter a feature workflow once, and the CLI uses Groq (llama-3.3-70b-versatile) to generate structured Functional, Positive, Negative, UI/UX, Validation, and Security test cases—then exports them directly to Google Sheets or a formatted Excel (.xlsx) workbook with dropdowns and conditional formatting.

Features
Structured LLM Generation: Prompts Groq (llama-3.3-70b-versatile, configurable via GROQ_MODEL) to output pipe-delimited test cases covering TC_ID, Module, Test Scenario, Test Steps, Expected Result, Test Case Type, and Priority.
Two Output Targets:
Google Sheets (qa_test_generator.py): Authenticates via a Google Service Account (Sheets-only scope — no Drive API required), enforces a 13-column QA tracker header, adds Pass / Fail / NS and Test Case Type dropdown validations, applies pastel conditional formatting, and writes in rate-limit-safe batches (20 rows/call with retries & backoff).
Excel Workbook (generate_excel.py): Generates a styled test_cases_YYYYMMDD.xlsx file using openpyxl with pill-style conditional formatting, dropdown menus, frozen headers, and auto-filters.
Sanitization & Validation: Normalizes AI-generated Test Case Type and Priority values (High / Medium / Low) before writing.
API & Sheet Diagnostics: Includes test_sheets.py and inspect_sheets.py utilities for quick Google Sheets connection and data-validation checks.
Repository Structure
text
TestCaseGeneration/
├── qa_test_generator.py   # Main CLI: workflow -> Groq LLM -> Google Sheets
├── generate_excel.py      # Standalone CLI: workflow -> Groq LLM -> formatted .xlsx
├── test_sheets.py         # Quick Google Sheets service-account connectivity check
└── inspect_sheets.py      # Inspects sheet data-validation rules via Sheets API v4
Setup
1. Install Dependencies
bash
pip install groq gspread google-auth python-dotenv openpyxl
2. Configure Environment Variables

Create a .env file in the project root (never commit .env or your service-account JSON):

env
GROQ_API_KEY=your_groq_api_key
GROQ_MODEL=llama-3.3-70b-versatile
GOOGLE_SERVICE_ACCOUNT_JSON=service_account.json
GOOGLE_SHEET_ID=your_google_sheet_id

Note: Find GOOGLE_SHEET_ID in your sheet URL between /d/ and /edit, and share the sheet with your service account email as an Editor.

Usage
Export to Google Sheets
bash
python qa_test_generator.py
Verifies Groq API connectivity.
Connects to Google Sheets and configures headers, dropdowns, and conditional formatting.
Paste your feature/workflow description and press Enter twice.
Test cases are parsed, sanitized, and appended in batches to your sheet.
Export to Excel (.xlsx)
bash
python generate_excel.py

Generates test_cases_YYYYMMDD.xlsx in the repository directory with dropdowns (Test Case Type, Priority, Status), color-coded pills, frozen header row, and auto-filter enabled.

Test Google Sheets Connection
bash
python test_sheets.py
Output Schema (Google Sheets — 13 Columns)
Col	Field	Source
A	Test Case ID	AI-generated
B	Module	AI-generated
C	Test Scenario	AI-generated
D	Test Steps	AI-generated
E	Expected Result	AI-generated
F	Actual Result	Blank (for QA execution)
G	Test Case Type	AI-generated + dropdown (Functional / Positive / Negative / UI/UX / Security)
H	Priority	AI-generated (High / Medium / Low)
I	Status	Blank + dropdown (Pass / Fail / NS)
J	Date	Auto-filled generation date
K–M	Completed Date, Tested By, Comments	Blank (for QA execution)
Notes
Keep .env, service_account.json, and generated .xlsx files out of version control (listed in .gitignore).
For reproducible QA runs, double-check generated edge cases before marking them ready for test execution.
