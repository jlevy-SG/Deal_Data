# Deal_Data — Automated Deal Fact Extraction

Windows desktop workflow that extracts deal facts from emails, spreadsheets, and Offering Memorandums and populates the deal sizing model.

## What this does

- **Sources**: scans Outlook emails, broker spreadsheets (.xlsx/.xls/.xlsm/.csv), and PDF OMs
- **Priority**: spreadsheet → OM → email (most structured wins per field)
- **Extraction**: regex-first on PDFs; OpenAI API called only when regex can't resolve a field
- **Conflicts**: when the same field has different values across sources, the winning value is written and a cell comment is added flagging the discrepancy
- **Output**: writes directly to the `Sum. Pg` sheet of the `.xlsm` sizing model; also produces `result.json` and `conflicts.json` in the run folder

## Repository layout

```
Deal_Data/
├── Deal_Data.py                   CLI entry point
├── run_deal_data.ps1              PowerShell launcher
├── requirements.txt
├── deal_data/
│   ├── constants.py               Source priority, file extensions, defaults
│   ├── schemas.py                 DealDataRequest, DealDataResult, ExtractedField
│   ├── io_utils.py                JSON helpers, coerce_numeric
│   ├── logging_utils.py           Run logger
│   ├── ingest.py                  Deal folder discovery, file discovery, PDF text
│   ├── resolver.py                Source priority + conflict flagging
│   ├── writer.py                  openpyxl write-back to .xlsm
│   ├── pipeline.py                Main orchestration (6 stages)
│   └── extractors/
│       ├── spreadsheet.py         Keyword-scan Excel/CSV files
│       ├── om_extractor.py        Regex + OpenAI fallback on PDF OMs
│       └── email_extractor.py     Outlook COM email scraping
├── templates/
│   └── sumpage_mapping_v1.json    Cell mapping: field_key → Sum. Pg cell
├── vba/
│   └── DealDataAutomation.bas     Excel VBA module
└── examples/
    └── run_request.sample.json    Sample request payload
```

## Target cells — `Sum. Pg` sheet

| Field | Cell | Notes |
|---|---|---|
| Deal Name | C7 | |
| Address | C8 | |
| City | C9 | |
| State | C10 | |
| Zip | C11 | |
| Hillcrest Position | C12 | |
| Property Type | C13 | |
| Yr Built/Reno | C15 | |
| Loan Purpose | C16 | |
| Source | C17 | Lender/capital source |
| Source Type | C18 | Bank, debt fund, etc. |
| Sponsor | C19 | |
| Capital Account | C20 | |
| Loan Type (Fixed/Floating) | C21 | |
| Term (Yr) | C22 | |
| Benchmark Index | C23 | SOFR, Treasury, etc. |
| Senior Loan Initial / Future | G6 / H6 | |
| Mezzanine Initial / Future | G7 / H7 | |
| Junior Mezz Initial / Future | G8 / H8 | |
| Purchase Price Initial / Future | G13 / H13 | |
| Architecture/Soft Costs Initial / Future | G14 / H14 | |
| CapEx Initial / Future | G15 / H15 | |
| Estimated Costs Initial / Future | G16 / H16 | |
| Closing & Financing Initial / Future | G17 / H17 | |
| Title/Recording Initial / Future | G18 / H18 | |
| SOFR Cap Initial / Future | G19 / H19 | |
| Other Initial / Future | G20 / H20 | |

## Quick start

1. Install Python 3.10+.
2. Install dependencies:
   ```powershell
   pip install -r requirements.txt
   ```
3. Store your OpenAI API key (optional — only needed for OM AI fallback):
   ```powershell
   python -c "import keyring; keyring.set_password('OPENAI_DEAL_DATA', 'api_key', 'sk-...')"
   ```
4. Copy and edit the sample request:
   ```powershell
   copy examples\run_request.sample.json examples\my_deal.json
   # Edit my_deal.json: set deal_id and model_file_path
   ```
5. Run:
   ```powershell
   .\run_deal_data.ps1 -RequestPath examples\my_deal.json
   ```

## VBA setup (Excel trigger)

1. Open your `.xlsm` sizing model.
2. Press `Alt+F11` → File → Import File → select `vba\DealDataAutomation.bas`.
3. Create a sheet named `DD Control` with these cells:

| Cell | Content |
|---|---|
| B3 | Deal ID (text — defaults to workbook name if blank) |
| B4 | Run Email (TRUE/FALSE) |
| B5 | Run OM (TRUE/FALSE) |
| B6 | Run Spreadsheet (TRUE/FALSE) |
| B7 | Overwrite Existing (TRUE/FALSE) |
| B9 | Status (written by macro) |
| B10 | Last Run (written by macro) |

4. Insert a button and assign `DealDataAutomation.RunDealData` to it.

## Run outputs

Each run creates a folder under `runs/<timestamp>_<run_id>/`:

```
runs/20260309_143022_atria-001/
├── deal_data.log      Full debug log
├── result.json        All extracted fields with source/confidence attribution
├── conflicts.json     Only fields where sources disagreed (if any)
└── temp_request.json  The request used for this run
```

## Request format

```json
{
  "deal_id": "Atria at Prestonwood",
  "model_file_path": "C:\\...\\Atria at Prestonwood.xlsm",
  "mapping_file_path": null,
  "deal_folder_path": null,
  "om_folder_path": null,
  "spreadsheet_paths": [],
  "run_email": true,
  "run_om": true,
  "run_spreadsheet": true,
  "email_folder_name": "Inbox",
  "email_max_results": 10,
  "overwrite_existing": false,
  "openai_model": null
}
```

## Environment variables

| Variable | Default | Purpose |
|---|---|---|
| `DD_DEALS_ROOT` | `C:\Users\JonahLevy\...\Deals` | Root for auto deal folder discovery |
| `OPENAI_API_KEY` | (from keyring) | OpenAI key for OM AI fallback |
| `OPENAI_MODEL` | `gpt-4.1-mini` | Model for AI extraction |
