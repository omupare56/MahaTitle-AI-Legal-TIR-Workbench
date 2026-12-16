"""
MahaTitle AI — CLI Agreement Verification Script

Verifies any Maharashtra property agreement PDF (digital or scanned via built-in Windows OCR)
using free public APIs (MahaRERA, Panvel Municipal Corp, India Post PINs, OSM Nominatim),
cryptographic/math validators (UIDAI Verhoeff Aadhaar, PAN rules, Maharashtra Stamp Act),
and any saved human-CAPTCHA portal overrides in output/verified_portals.json, then writes
a formatted Word (.docx) Verification Report in output/.

Usage:
    python verify_agreement.py "Sample_Agreement_Demo.pdf"
    python verify_agreement.py "Sample_Agreement_Demo.pdf" --json
    python verify_agreement.py --all
"""

import argparse
import glob
import json
import os
import re
import sys

from core.extractor import build_data_from_upload_with_meta
from core.report_generator import generate_title_report_docx


def verify_single_pdf(pdf_path: str, live_api: bool = True, output_dir: str = "output", report_format: str = "sbi") -> dict:
    if not os.path.exists(pdf_path):
        raise FileNotFoundError(f"PDF not found: {pdf_path}")

    data, meta = build_data_from_upload_with_meta(pdf_path, live_api=live_api, report_format=report_format)
    raw_slug = f"{data.purchasers[0].name}_{data.property.flat_no}"
    safe_slug = re.sub(r"[^A-Za-z0-9_\-]+", "_", raw_slug.replace("Mr. ", "").replace("Mrs. ", "")).strip("_") or "Agreement"
    prefix = "SBI_TIR_" if report_format == "sbi" else "Verification_Report_"
    out_filename = f"{prefix}{safe_slug}.docx"
    out_path = os.path.abspath(os.path.join(output_dir, out_filename))
    generate_title_report_docx(data, out_path)

    return {
        "input_pdf": os.path.abspath(pdf_path),
        "output_docx": out_path,
        "meta": meta,
        "overall_verdict": data.overall_verdict,
        "property": data.property.model_dump(),
        "registration": data.registration.model_dump(),
        "promoter": data.promoter.model_dump(),
        "purchasers": [p.model_dump() for p in data.purchasers],
        "verification_checks": [c.model_dump() for c in data.verification_checks],
        "audit_findings": [f.model_dump() for f in data.audit_findings],
        "missing_documents": data.missing_documents,
    }


def _print_summary(report: dict) -> None:
    reg = report["registration"]
    prop = report["property"]
    meta = report["meta"]
    print("=" * 72)
    print(f"FILE: {os.path.basename(report['input_pdf'])} ({meta.get('total_pages')} pages, {'Windows OCR' if meta.get('ocr_used') else 'Embedded Text'})")
    print(f"VERDICT: {report['overall_verdict']}")
    print(f"PROPERTY: Flat {prop['flat_no']} ({prop['floor']} Floor), {prop['building_name']}, Plot {prop['plot_no']}, Sector {prop['sector_no']}, {prop['taluka']}, {prop['district']}")
    print(f"DOC / REG: {reg['document_no']} | Date: {reg['registration_date']} | Consideration: Rs. {reg['consideration_amount']:,.0f} | SD: Rs. {reg['stamp_duty_paid']:,.0f} | GRN: {reg.get('gras_challan_grn') or 'N/A'}")
    print("\n--- FREE API & PORTAL CHECKS ---")
    for chk in report["verification_checks"]:
        print(f"  [{chk['status']:15s}] {chk['check_name']}: {chk['details']}")
    print(f"\n--- AUDIT FINDINGS ({len(report['audit_findings'])}) ---")
    for f in report["audit_findings"]:
        print(f"  [{f['severity']:6s}] {f['title']} ({f.get('page_ref') or '-'})")
    print(f"\n--- MISSING / PENDING DOCUMENTS ({len(report['missing_documents'])}) ---")
    for idx, m in enumerate(report["missing_documents"], 1):
        print(f"  {idx}. {m}")
    print(f"\nREPORT SAVED: {report['output_docx']}")
    print("=" * 72)


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify Maharashtra property agreement PDFs via free APIs & OCR.")
    parser.add_argument("pdf", nargs="?", default="Sample_Agreement_Demo.pdf", help="Path to agreement PDF")
    parser.add_argument("--all", action="store_true", help="Verify all PDF files in current directory")
    parser.add_argument("--offline", action="store_true", help="Skip live HTTP API calls (offline forensic/crypto checks only)")
    parser.add_argument("--format", choices=["sbi", "lic"], default="sbi", help="Output report format (default: sbi)")
    parser.add_argument("--json", action="store_true", help="Output structured JSON instead of formatted report")
    args = parser.parse_args()

    targets = sorted(glob.glob("*.pdf")) if args.all else [args.pdf]
    if not targets:
        print("No PDF files found.", file=sys.stderr)
        return 1

    reports = [verify_single_pdf(p, live_api=not args.offline, report_format=args.format) for p in targets]
    if args.json:
        print(json.dumps(reports if args.all else reports[0], indent=2, ensure_ascii=False))
    else:
        for rep in reports:
            _print_summary(rep)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
