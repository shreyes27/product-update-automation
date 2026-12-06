# Product Update Automation

A local Windows application that matches Farmer Extract products to catalogue variants, applies validated Sale Price and MRP values, adds Delivered Qnty to stock when the configured units are compatible, and reports manual-review and unmatched records separately.

## Matching and update approach

The matcher uses RapidFuzz name similarity together with product category/subcategory, pack size, and unit evidence. Configurable confidence and margin thresholds determine automatic matches; unresolved variants require manual review, and unmatched products are not updated. Only approved price, MRP, and stock cells are written to a copy of the catalogue. Workbook namespace declarations and unrelated package parts are preserved and verified.

Stock additions use `Delivered Qnty`, never `Count of Pack`. The public example configuration contains fictional `DEMO-001`, `DEMO-002`, and `DEMO-003` item identifiers for demonstrating unit mappings. They are placeholders, not real catalogue identifiers. Existing-stock unit compatibility must be confirmed for your own catalogue before use; missing or incompatible mappings remain blocked, and conversions apply only when explicitly configured.

## Tools

- Python 3.10 or newer
- FastAPI and Uvicorn for the local API/server
- HTML, CSS, and JavaScript for the browser dashboard
- openpyxl for workbook reading and cell-level updates
- RapidFuzz for product matching
- pytest, FastAPI TestClient, and HTTPX for automated tests

## Initial installation

Install Python 3.10 or newer. In PowerShell, open the project folder and run:

```powershell
py -3 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m pytest -q
```

If `py -3` cannot find the installed interpreter, use `python -m venv .venv` for the first command instead. Ensure that command selects Python 3.10 or newer.

## One-click browser execution

After initial installation, double-click **Start PUA.bat**. It checks the virtual environment, starts the server on `127.0.0.1:8765`, and opens the dashboard. Keep the launcher window open; press **Ctrl+C** there to stop the local server. No VS Code or separate frontend server is required.

In the browser, upload your Product Catalogue workbook with a `Products` worksheet and your Farmer Extract workbook with a `Product Orders` worksheet, then select **Run Automation**. Review match decisions, manual-review and unmatched groups, update statuses, and download the reports. Each upload must be an `.xlsx` workbook no larger than 10 MB.

## Command-line execution

The CLI accepts workbook and output paths. For example:

```powershell
.\.venv\Scripts\python.exe src\product_update.py `
  --catalogue "C:\path\to\your\Product.xlsx" `
  --farmer "C:\path\to\your\Farmer_Extract.xlsx" `
  --output-dir "C:\path\to\your\results" `
  --config config.json
```

Replace those example paths with locations on your computer. The original workbooks are read as inputs and are not overwritten. The default CLI paths expect private files under `input\` and write reports under `output\`.

## Generated reports

Each run creates:

- `Updated_Product.xlsx` — updated catalogue copy
- `Matching_Report.xlsx` — match decisions, candidates, and separate unmatched/manual-review sheets
- `Update_Audit_Report.xlsx` — old and proposed values with update/block reasons

Browser runs are stored under `output/web_runs/<run-id>/`. Identical workbook/configuration pairs restore prior results; generated catalogue files are rejected as fresh inputs to prevent cumulative stock additions.

## Supplying workbooks

Use your own workbooks in the browser upload areas or pass their paths to the CLI. For the CLI defaults, put private copies in `input\`; generated reports go in `output\`. The regression suite creates fictional workbooks in temporary directories and does not require company files.

The root `.gitignore` excludes `input/`, `output/`, Excel workbooks, virtual environments, caches, secrets, temporary files, and local IDE settings.

## Data Privacy and Confidentiality

This `PUA-Public` portfolio copy is maintained separately from the assignment version as an intentional engineering decision to protect company-provided data while allowing the automation's technical capabilities to be showcased publicly. The companion assignment version remains separate and is not copied into this directory.

This copy contains no `input/` or `output/` folders, workbook files, Git metadata, or virtual environment. The configuration uses fictional `DEMO-001`–`DEMO-003` item identifiers, and the regression tests generate fictional product names, identifiers, quantities, and prices in temporary directories. The automation source files were verified byte-identical to the assignment version. A privacy scan found none of the identified company product names/item codes, credential patterns, personal information patterns, or machine-specific absolute paths in this copy. The full test suite passed with 35 tests.

Company workbooks and generated reports are ignored by `.gitignore` and must not be added to the public repository without explicit approval. Review the repository file list before publishing; this directory has not been committed or pushed.
