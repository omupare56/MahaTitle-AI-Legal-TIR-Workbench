# MahaTitle AI – Legal TIR Workbench

MahaTitle AI is a local-first legal Title Investigation Report (TIR) workbench and Maharashtra property portal verification suite built with FastAPI, PyMuPDF, `python-docx`, and Playwright. It ingests digital or scanned property agreement PDFs, extracts structured legal/property particulars, runs forensic and public-portal verification checks, and generates bank-ready `.docx` and HTML Title Investigation Reports (SBI and LIC HFL formats).

---

## Key Features

- **Agreement PDF Parsing & Local OCR**: Extracts embedded PDF text with PyMuPDF (`core/extractor.py`) and falls back to zero-cost local OCR (`core/ocr.py` via Windows WinRT OCR on Windows or Tesseract OCR on macOS/POSIX) for scanned deeds.
- **Forensic & Public Portal Verification (`core/verifier.py`)**:
  - Mathematical & format validation (UIDAI Verhoeff Aadhaar checksum, PAN format, Maharashtra Stamp Duty & GRAS challan checks).
  - Open public checks (MahaRERA project certificates, Panvel Municipal Corporation CC/OC records, India Post PIN lookup, OpenStreetMap Nominatim).
- **IGR Smart Filter & Index-II Cross-Check (`core/igr_filter.py`, `core/igr_portal_workflow.py`)**: Scores and filters IGR Maharashtra search rows to separate direct chain matches, conveyances, bank Notices of Intimation (NOI), and potential title conflicts, and cross-checks Index-II extracts against the agreement PDF.
- **Guided Browser Automation & Watch-Mode Autopilot (`core/browser_verifier.py`, `core/autopilot.py`)**:
  - Automates non-CAPTCHA public lookups (Bombay High Court, CIDCO NIAMS) in Playwright.
  - Pre-fills CAPTCHA-gated portals (`freesearchigrservice.maharashtra.gov.in`, GRAS, eCourts, MahaBhulekh) in a visible browser window so the user can solve the CAPTCHA directly, then extracts and logs results to `output/verified_portals.json` and `output/igr_logs/`.
- **Bank-Standard Report Generation (`core/report_generator.py`)**: Produces formatted `.docx` and HTML Title Investigation Reports (SBI TIR and LIC HFL formats) with per-case archival in `output/cases/`.
- **Optional Multi-Provider AI Audit (`core/ai_auditor.py`)**: Supports optional Anthropic Claude, OpenAI ChatGPT, and Google Gemini enhancement/review passes as well as optional Serper, KYC, eCourts, and Bhulekh API integrations.

---

## Technologies Used

- **Backend & Web UI**: Python 3, FastAPI, Uvicorn, Pydantic
- **Document & Report Processing**: PyMuPDF (`pymupdf`), `python-docx`, Pillow, NumPy
- **Fuzzy Matching & Scraping**: RapidFuzz, Requests, BeautifulSoup4, `urllib3`
- **Browser Automation**: Playwright (Chromium / Chrome / Edge)
- **Desktop Packaging (Windows)**: PyInstaller (`packaging/MahaTitleAI.spec`), Inno Setup 6 (`packaging/MahaTitleAI_Setup.iss`)

---

## Project Structure

```text
Mahatitle_clean_code/
├── RUN_WORKBENCH.py            # Main desktop/web workbench entry point (free-port launcher + Uvicorn)
├── app.py                      # FastAPI application, API routes, and embedded web dashboard UI
├── RUN_IGR_SEARCH_NOW.py       # Interactive CLI pre-fill & post-CAPTCHA IGR search/report script
├── verify_agreement.py         # CLI verification & DOCX generation script for PDF agreements
├── IGR_INDEX2_FETCHER.py       # Standalone IGR Index-II fetcher and cross-checker
├── IGR_VISIBLE_OCR.py          # Standalone visible-browser IGR script
├── igr_form_inspect.py         # Utility to inspect Maharashtra IGR form fields
├── igr_scraper_test.py         # Standalone IGR scraper utility
├── MahaTitle_Start.command     # macOS double-click launcher for RUN_WORKBENCH.py
├── MahaTitle_Start.vbs         # Windows silent launcher for RUN_WORKBENCH.py
├── START_WORKBENCH.bat         # Windows batch launcher for RUN_WORKBENCH.py
├── OPEN_IGR_SCRIPT.bat         # Windows batch launcher for RUN_IGR_SEARCH_NOW.py
├── requirements.txt            # Python package dependencies
├── .gitignore                  # Excludes secrets, customer PDFs, generated reports, caches, and venvs
├── core/
│   ├── app_paths.py            # Dev vs frozen-bundle data and resource path resolution
│   ├── models.py               # Pydantic schemas (PropertyDetails, RegistrationDetails, etc.)
│   ├── extractor.py            # PDF text/OCR extraction & agreement field parsing
│   ├── ocr.py                  # Local Windows WinRT / macOS Tesseract OCR helper
│   ├── verifier.py             # Forensic checks, free public API verification, and portal overrides
│   ├── igr_filter.py           # IGRSmartFilter fuzzy matching & conflict detection
│   ├── igr_portal_workflow.py  # IGR grid/Index-II parser, cross-checker, and CSV/JSON audit logger
│   ├── browser_verifier.py     # Playwright portal automation & guided pre-fill browser window
│   ├── autopilot.py            # Sequential Watch-Mode Autopilot & case folder management
│   ├── client_downloads.py     # Per-case downloaded_data artifact manager
│   ├── portal_links.py         # Maharashtra property/land-record portal directory links
│   ├── report_generator.py     # SBI / LIC HFL Word (.docx) & HTML TIR generator
│   └── ai_auditor.py           # Optional LLM (Claude / OpenAI / Gemini) & paid API integrations
├── assets/                     # Application logo and Windows icon
├── packaging/                  # PyInstaller spec, PowerShell build script, and Inno Setup script
└── tests/
    ├── test_full_accuracy.py   # Automated unit and integration test suite
    └── benchmark_manual_reports.py  # Benchmark script against manual advocate TIR reports
```

---

## Installation

1. **Clone the repository and enter the project directory**:
   ```bash
   git clone <your-repo-url>
   cd Mahatitle_clean_code
   ```

2. **Create and activate a Python virtual environment**:
   - **macOS / Linux**:
     ```bash
     python3 -m venv .venv
     source .venv/bin/activate
     ```
   - **Windows (PowerShell)**:
     ```powershell
     python -m venv .venv
     .venv\Scripts\Activate.ps1
     ```

3. **Install Python dependencies**:
   ```bash
   pip install --upgrade pip
   pip install -r requirements.txt
   ```

4. **Install Playwright Chromium browser**:
   ```bash
   playwright install chromium
   ```

5. **Optional OCR engine (macOS / Linux)**:
   On macOS/POSIX, install Tesseract (`brew install tesseract` on macOS) if processing scanned PDFs without embedded text. On Windows, the built-in WinRT OCR engine is used automatically.

---

## Running the Workbench (`RUN_WORKBENCH.py`)

Start the MahaTitle AI Legal TIR Workbench using the main entry point:

```bash
python RUN_WORKBENCH.py
```

What `RUN_WORKBENCH.py` does:
- Automatically selects the first available localhost port (`8000`, `8050`, `8051`, `8052`, `8080`, `8088`, `8090`).
- Starts the FastAPI server (`app:app`) via Uvicorn on `127.0.0.1:<port>`.
- Automatically opens the workbench web UI in your browser.
- Supports additional flags:
  - `python RUN_WORKBENCH.py --check` — Verify free port selection without starting the server.
  - `python RUN_WORKBENCH.py --self-test` — Verify imports, Playwright driver, and live `/api/health` HTTP serving.
  - `python RUN_WORKBENCH.py --data-dir /path/to/workspace` — Use a custom writable workspace for `uploads/`, `output/`, and `customer_documents/`.

**OS Launchers**:
- **macOS**: Double-click `MahaTitle_Start.command`
- **Windows**: Run `START_WORKBENCH.bat` or `MahaTitle_Start.vbs`

### Other CLI Tools

- **Guided IGR Search (`RUN_IGR_SEARCH_NOW.py`)**:
  ```bash
  python RUN_IGR_SEARCH_NOW.py
  python RUN_IGR_SEARCH_NOW.py --pdf "path/to/agreement.pdf" --mode property
  ```
- **CLI Agreement Verification (`verify_agreement.py`)**:
  ```bash
  python verify_agreement.py "path/to/agreement.pdf" --offline
  ```

---

## Configuration Requirements

MahaTitle AI runs out of the box in **zero-cost local mode** without requiring any API keys.

### Optional Environment Variables

If you want to enable optional AI extraction/audit passes or external screening APIs, set environment variables locally (never commit keys to Git) or configure them through the web UI Settings modal (stored locally in `output/api_settings.json`, which is git-ignored):

| Variable | Purpose |
|---|---|
| `MAHATITLE_DATA_DIR` | Custom writable root directory for `uploads/`, `output/`, and `customer_documents/` |
| `MAHATITLE_AI_EFFICIENCY` | AI efficiency mode (`smart`, `gaps_only`, `full`) |
| `ANTHROPIC_API_KEY` / `ANTHROPIC_MODEL` | Optional Anthropic Claude audit/extraction |
| `OPENAI_API_KEY` / `OPENAI_MODEL` | Optional OpenAI ChatGPT audit/extraction |
| `GEMINI_API_KEY` or `GOOGLE_API_KEY` / `GEMINI_MODEL` | Optional Google Gemini audit/extraction |
| `SERPER_API_KEY` | Optional Serper web litigation/builder screening |
| `KYC_API_KEY` / `KYC_API_URL` | Optional corporate/PAN KYC API |
| `ECOURTS_API_KEY` / `ECOURTS_API_URL` | Optional eCourts API integration |
| `BHULEKH_API_KEY` / `BHULEKH_API_URL` | Optional Bhulekh 7/12 API integration |

---

## Running Tests

```bash
python -m unittest tests/test_full_accuracy.py
```

---

## Data Privacy & Repository Hygiene

Customer agreement PDFs (`uploads/`, `customer_documents/`), generated `.docx`/HTML reports, Index-II logs, screenshots, browser temp state, and `output/api_settings.json` are excluded via `.gitignore` so private client data and credentials are never committed to version control.
