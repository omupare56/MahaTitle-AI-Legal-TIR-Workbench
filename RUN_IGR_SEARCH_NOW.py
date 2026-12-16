"""
RUN_IGR_SEARCH_NOW.py
=====================
Standalone 1-click guided script patterned after RBSK_SCREENING_ONLY_TYPE:
  1. Loads the selected Customer Case or Property Agreement PDF immediately.
  2. Opens a visible Chrome/Edge window directly on freesearchigrservice.maharashtra.gov.in.
  3. Automatically fills District, SRO / Area, Year, Document No. / Plot No.
  4. Pauses cleanly for YOU to enter the CAPTCHA and click Search.
  5. Automatically detects results, extracts Index-II details, cross-checks against the PDF,
     writes CSV/JSON audit logs under output/igr_logs/, saves to output/verified_portals.json,
     and regenerates the customer's SBI Word (.docx) report!

Usage:
  python RUN_IGR_SEARCH_NOW.py
  python RUN_IGR_SEARCH_NOW.py --case demo_1 --mode doc
  python RUN_IGR_SEARCH_NOW.py --pdf "Sample_Agreement_Demo.pdf" --mode property
"""

import argparse
import os
import sys
import time

# Ensure Windows cmd.exe (cp1252/cp437) never crashes when printing Devanagari / Rupee symbols
for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

from core.app_paths import get_bundle_dir

BASE_DIR = get_bundle_dir()
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from app import OUTPUT_DIR, _build_case_payload, _case_json_payload
from core.browser_verifier import get_portal_session_status, launch_prefilled_portal_window
from core.verifier import save_manual_portal_override

# Synthetic demonstration lookup parameters (replace with your local PDF via --pdf)
_FAST_PRESET_PARAMS = {
    "demo_1": {
        "doc_key": "TNN6-00002-2024",
        "district": "Thane",
        "taluka": "Thane",
        "node": "CBD Belapur",
        "plot_no": "98",
        "sector_no": "99",
        "flat_no": "C-101",
        "consideration_amount": 12100000.0,
        "doc_no": "TNN6-00002-2024",
        "reg_date": "12/02/2024",
        "gras_grn": "MH010000002202425P",
        "party_name": "Mr. Sunita Verma Demo",
        "vendors": "Mr. R. K. Sharma (Demo)",
        "society_name": "Demo Heights Co-Operative Housing Society Limited",
        "rera_no": "N/A",
        "rera_proj_id": "",
    },
    "demo_2": {
        "doc_key": "P52000000001",
        "district": "Raigad",
        "taluka": "Panvel",
        "node": "New Panvel (East)",
        "plot_no": "99",
        "sector_no": "99",
        "flat_no": "101",
        "consideration_amount": 8000000.0,
        "doc_no": "PNL3-00001-2026",
        "reg_date": "13/10/2026",
        "gras_grn": "MH010000001202627E",
        "party_name": "Mr. Rajesh Kumar Demo",
        "vendors": "M/s. DEMO BUILDERS LLP",
        "society_name": "DEMO RESIDENCY",
        "rera_no": "P52000000001",
        "rera_proj_id": "00001",
    },
    "demo_3": {
        "doc_key": "P51700000002",
        "district": "Thane",
        "taluka": "Kalyan",
        "node": "Samplegaon, Kalyan",
        "plot_no": "101",
        "sector_no": "Sample Node",
        "flat_no": "202",
        "consideration_amount": 4500000.0,
        "doc_no": "KLN-4/00002/2026",
        "reg_date": "24/07/2026",
        "gras_grn": "",
        "party_name": "Mr. Amitabh V. Kulkarni",
        "vendors": "M/s. Demo Urban Projects Pvt. Ltd.",
        "society_name": "DEMO GREENS",
        "rera_no": "P51700000002",
        "rera_proj_id": "",
    },
}


def _pick_case_interactively(args: argparse.Namespace) -> tuple[str, str | None, str, str]:
    presets = {
        "1": ("demo_1", "Demo Case 1 — Sunita Verma Demo (Flat C-101, TNN6-00002-2024)"),
        "2": ("demo_2", "Demo Case 2 — Rajesh Kumar Demo (Flat 101, PNL3-00001-2026)"),
        "3": ("demo_3", "Demo Case 3 — Amitabh V. Kulkarni (Flat 202, P51700000002)"),
    }
    case_key = args.case
    pdf_path = args.pdf
    mode = args.mode
    browser = args.browser

    if not pdf_path and not case_key:
        print("=" * 68)
        print("   MahaTitle AI -- Automated IGR Pre-Fill & Report Checker Script")
        print("=" * 68)
        for k, (_, desc) in presets.items():
            print(f"  [{k}] {desc}")
        print("  [4] Enter custom PDF path")
        choice = input("\nSelect Demo Case or Custom PDF [1-4] (default=1): ").strip() or "1"
        if choice == "4":
            pdf_path = input("Enter PDF file path: ").strip().strip('"')
            case_key = "upload"
        else:
            case_key = presets.get(choice, presets["1"])[0]

    if not mode:
        m_in = input("Search Mode? [1] Document Number  [2] Property/Plot (default=1): ").strip()
        mode = "igr_property" if m_in == "2" else "igr"
    else:
        mode = "igr_property" if mode in ("property", "igr_property") else "igr"

    if not browser:
        b_in = input("Browser? [1] Chromium (Fast)  [2] Chrome  [3] Edge (default=1): ").strip()
        browser = {"2": "chrome", "3": "msedge"}.get(b_in, "")

    return case_key or "demo_1", pdf_path, mode, browser


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Interactive IGR portal pre-fill & post-CAPTCHA extractor.")
    parser.add_argument("--case", help="Preset demo case key (demo_1, demo_2, demo_3)")
    parser.add_argument("--pdf", help="Path to property PDF")
    parser.add_argument("--mode", choices=["doc", "property", "igr", "igr_property"], help="IGR tab mode")
    parser.add_argument("--browser", choices=["chromium", "chrome", "msedge"], default="", help="Browser engine")
    parser.add_argument("--format", choices=["sbi", "lic"], default="sbi", help="Output Word report format")
    args = parser.parse_args(argv)

    case_key, pdf_path, portal_kind, browser_ch = _pick_case_interactively(args)

    if pdf_path:
        pdf_path = os.path.abspath(os.path.expanduser(pdf_path))
        if not os.path.isfile(pdf_path):
            print(f"ERROR: PDF file not found: {pdf_path}")
            return 1

    if not pdf_path and case_key in _FAST_PRESET_PARAMS:
        sp = dict(_FAST_PRESET_PARAMS[case_key])
        doc_key = sp["doc_key"]
        print(f"\n[1/4] Loaded fast preset ({case_key}) cleanly in <1s!")
    else:
        print(f"\n[1/4] Parsing agreement PDF ({pdf_path or case_key})...")
        data, meta, out_filename, doc_key, rera_no, rera_id = _build_case_payload(
            case_key=case_key if not pdf_path else "upload",
            pdf_path=pdf_path,
            report_format=args.format,
            live_api=False,
            allow_external_pdf=bool(pdf_path),
        )
        payload = _case_json_payload(data, meta, out_filename, doc_key, rera_no, rera_id)
        sp = dict(payload["search_params"])

    if browser_ch in ("chrome", "msedge"):
        sp["browser_channel"] = browser_ch

    print(f"      Buyer: {sp.get('party_name')} | Doc: {sp.get('doc_no')} | District: {sp.get('district')} | Plot: {sp.get('plot_no')}")
    print(f"\n[2/4] Launching visible browser & pre-filling {portal_kind.upper()} fields...")
    out = launch_prefilled_portal_window(portal_kind, sp)
    if not out.get("launched"):
        print("ERROR:", out.get("message") or out.get("error"))
        return 1

    print("     ", out.get("message"))
    token = out.get("token")
    check_name = (
        "IGR Notice of Intimation (Bank Mortgage Check)"
        if portal_kind == "igr_property"
        else "IGR Maharashtra Index II & Encumbrance Search (13 Yrs)"
    )

    print("\n[3/4] Solve the CAPTCHA in the opened Chrome window and click Search.")
    print("      Waiting automatically for results table & Index-II pages (Ctrl+C to exit)...")
    last_stage = ""
    last_captcha_status = ""
    while True:
        time.sleep(1.5)
        st = get_portal_session_status(token)
        stage = st.get("stage", "")
        captcha_status = st.get("captcha_status", "")
        if stage == "prefilled" and captcha_status == "retry" and last_captcha_status != "retry":
            print("      -> IGR rejected the CAPTCHA. Enter the code currently shown in Chrome and click Search again.")
        last_captcha_status = captcha_status
        if stage != last_stage:
            if stage == "extracting":
                print("      -> Results detected! Extracting table rows & Index-II details...")
            last_stage = stage

        if stage == "extracted":
            comp = st.get("comparison") or {}
            ext = st.get("extracted") or {}
            logs = st.get("log_files") or {}
            verdict = (comp.get("verdict") or "VERIFIED").upper()
            summary = comp.get("summary") or ""
            print("\n[4/4] IGR Extraction & Cross-Check Complete!")
            print(f"      VERDICT : {verdict}")
            print(f"      ROWS    : {comp.get('total_rows', 0)} found ({comp.get('actionable_count', 0)} actionable)")
            print(f"      INDEX-II: {len(ext.get('index2_records') or [])} parsed")
            for chk in comp.get("checks") or []:
                mark = "PASS" if chk.get("ok") else "FLAG"
                print(f"        [{mark}] {chk.get('item')}: {chk.get('note')}")
            if logs.get("csv_path"):
                print(f"      CSV LOG : {logs['csv_path']}")

            save_manual_portal_override(
                doc_key=doc_key,
                check_name=check_name,
                status=verdict,
                details=summary,
                source="freesearchigrservice.maharashtra.gov.in (Live Script Auto-Extracted)",
                evidence_url=st.get("url") or "https://freesearchigrservice.maharashtra.gov.in/",
                extra_data={
                    "igr_rows": (ext.get("rows") or [])[:25],
                    "index2_records": (ext.get("index2_records") or [])[:10],
                    "log_files": logs,
                },
            )
            print("      Regenerating verified SBI Word (.docx) report...")
            _, _, final_docx, _, _, _ = _build_case_payload(
                case_key=case_key if not pdf_path else "upload",
                pdf_path=pdf_path,
                report_format=args.format,
                live_api=True,
                allow_external_pdf=bool(pdf_path),
            )
            print(f"      REPORT  : {os.path.join(OUTPUT_DIR, final_docx)}")
            print("\nDone! You may close the Chrome window or run another search there anytime.")
            break
        if stage == "closed":
            print("\nChrome window was closed before search submission.")
            break
        if stage == "error":
            print("ERROR:", st.get("error"))
            return 1

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
