import asyncio
import base64
import json
import os
import re
import shutil
import threading
import time
import uuid
from typing import Any, Callable, Dict, List, Optional, Tuple
from urllib.parse import quote, quote_plus

from fastapi import FastAPI, File, Form, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, Response

from core.app_paths import get_bundle_dir, get_data_dir, get_resource_path, is_frozen, is_vercel_or_serverless
from core.autopilot import control_autopilot, get_autopilot_status, pop_autopilot_result_data, start_autopilot_job
from core.browser_verifier import (
    get_portal_session_status,
    get_runtime_desktop_info,
    launch_igr_console_script,
    launch_prefilled_portal_window,
    open_url_in_system_browser,
    verify_open_portals_in_browser,
)
from core.extractor import (
    _extract_sbi_compiled_details,
    build_data_from_folder_or_files,
    build_data_from_upload_with_meta,
    build_demo_secondary_data,
    build_demo_primary_data,
)
from core.igr_filter import IGRSmartFilter
from core.models import TitleInvestigationData
from core.portal_links import get_portal_directories
from core.report_generator import generate_title_report_docx, render_sbi_report_html
from core.verifier import resolve_doc_key, run_full_verification, save_manual_portal_override

app = FastAPI(title="MahaTitle AI - SBI Title Investigation & Portal Verification")

BASE_DIR = get_data_dir()
BUNDLE_DIR = get_bundle_dir()
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
OUTPUT_DIR = os.path.join(BASE_DIR, "output")
ASSETS_DIR = get_resource_path("assets")
CUSTOMER_DOCS_DIR = os.path.join(BASE_DIR, "customer_documents")
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(CUSTOMER_DOCS_DIR, exist_ok=True)


def _resolve_project_file(path_str: Optional[str], *, check_exists: bool = True) -> Optional[str]:
    """Resolve a user-space or bundle file safely within allowed root directories."""
    raw = (path_str or "").strip()
    if not raw:
        return None
    roots = [os.path.realpath(BASE_DIR)]
    b_real = os.path.realpath(BUNDLE_DIR)
    if b_real not in roots:
        roots.append(b_real)
    candidates = [raw] if os.path.isabs(raw) else [os.path.join(r, raw) for r in roots]
    for cand in candidates:
        real_c = os.path.realpath(cand)
        if any(real_c.startswith(r + os.sep) for r in roots):
            if not check_exists or os.path.isfile(real_c):
                return real_c
    return None

_MAHATITLE_BUILD = "2026-12-09-watch-v25"
_ACTIVE_CASE_FILE = os.path.join(OUTPUT_DIR, ".active_case.json")
_HOME_MEM_CACHE: Dict[str, Any] = {}
_default_docx = os.path.join(OUTPUT_DIR, "Title_Investigation_Report_Demo_Case.docx")
_UPLOAD_JOBS: Dict[str, Dict[str, Any]] = {}
_UPLOAD_JOBS_LOCK = threading.Lock()

def _ensure_demo_docx(target_name: str) -> Optional[str]:
    """Generate built-in demo DOCX files on demand when missing (e.g. cold serverless container)."""
    safe_name = os.path.basename(target_name or "")
    out_path = os.path.join(OUTPUT_DIR, safe_name)
    if os.path.isfile(out_path):
        return out_path
    if safe_name == "Title_Investigation_Report_Demo_Case.docx":
        d = build_demo_primary_data()
        run_full_verification(d, live_api=False)
        generate_title_report_docx(d, out_path)
        return out_path
    if safe_name == "Verification_Report_Demo_Case_Flat_101.docx":
        d = build_demo_primary_data()
        d.report_format = "lic"
        run_full_verification(d, live_api=False)
        generate_title_report_docx(d, out_path)
        return out_path
    if safe_name == "TIR_Demo_Secondary_202.docx":
        d = build_demo_secondary_data()
        run_full_verification(d, live_api=False)
        generate_title_report_docx(d, out_path)
        return out_path
    return None


# Keep default demo DOCXs present on desktop startup; on serverless, generate lazily on demand
if not is_vercel_or_serverless():
    if not os.path.exists(_default_docx):
        _ensure_demo_docx("Title_Investigation_Report_Demo_Case.docx")
    _legacy_demo_lic_docx = os.path.join(OUTPUT_DIR, "Verification_Report_Demo_Case_Flat_101.docx")
    if not os.path.exists(_legacy_demo_lic_docx):
        _ensure_demo_docx("Verification_Report_Demo_Case_Flat_101.docx")

# Optional display metadata overrides for local folders under customer_documents/
_CUSTOMER_FOLDER_META: Dict[str, Dict[str, str]] = {}


def _preset_pdf_path(case_key: str) -> Optional[str]:
    candidates = {
        "demo_primary": [
            os.path.join(BASE_DIR, "Sample_Agreement_Demo.pdf"),
            get_resource_path("Sample_Agreement_Demo.pdf"),
        ],
        "demo_secondary": [
            os.path.join(BASE_DIR, "Sample_Reference_Demo.docx"),
            get_resource_path("Sample_Reference_Demo.docx"),
        ],
    }
    for p in candidates.get(case_key, []):
        if os.path.exists(p):
            return p
    return None


def _scan_project_workspace() -> Dict[str, Any]:
    """Build a clean, unified inventory of customer folders, presets, generated reports, and root docs."""
    customers: List[Dict[str, Any]] = []

    # Built-in synthetic demonstration case
    _demo_primary_pdf = _resolve_project_file("Sample_Agreement_Demo.pdf")
    customers.append({
        "id": "preset_demo_primary",
        "preset_key": "demo_primary",
        "name": "Rajesh Kumar Demo & Priya Demo",
        "property": "Flat 101, Demo Residency, Plot 99, Sec-99, New Panvel",
        "doc_ref": "PNL3-00001-2026 | P52000000001",
        "primary_pdf": "Sample_Agreement_Demo.pdf" if _demo_primary_pdf else None,
        "files": [
            {
                "name": "Sample_Agreement_Demo.pdf",
                "ext": "PDF",
                "size_kb": round(os.path.getsize(_demo_primary_pdf) / 1024, 1),
                "rel_path": "Sample_Agreement_Demo.pdf",
                "is_pdf": True,
            }
        ] if _demo_primary_pdf else [],
    })

    if os.path.isdir(CUSTOMER_DOCS_DIR):
        for folder in sorted(os.listdir(CUSTOMER_DOCS_DIR)):
            if folder.startswith((".", "_")):
                continue
            folder_path = os.path.join(CUSTOMER_DOCS_DIR, folder)
            if not os.path.isdir(folder_path):
                continue
            meta_info = _CUSTOMER_FOLDER_META.get(folder, {})
            file_items: List[Dict[str, Any]] = []
            primary_pdf: Optional[str] = None
            for fname in sorted(os.listdir(folder_path)):
                fpath = os.path.join(folder_path, fname)
                if not os.path.isfile(fpath):
                    continue
                ext = os.path.splitext(fname)[1].lstrip(".").upper() or "FILE"
                rel = os.path.relpath(fpath, BASE_DIR).replace("\\", "/")
                is_pdf = ext == "PDF"
                is_img = ext in ("PNG", "JPG", "JPEG")
                if is_pdf:
                    low_pn = fname.lower()
                    if primary_pdf is None:
                        primary_pdf = rel
                    elif (
                        "current" in low_pn
                        or ("draft" in low_pn and "agreement" in low_pn)
                        or ("registered_agreement" in low_pn and "chain" not in low_pn)
                    ):
                        primary_pdf = rel
                file_items.append({
                    "name": fname,
                    "ext": ext,
                    "size_kb": round(os.path.getsize(fpath) / 1024, 1),
                    "rel_path": rel,
                    "is_pdf": is_pdf,
                    "is_image": is_img,
                    "is_reference_tir": fname.lower().startswith("01_tir_"),
                })
            from core.client_downloads import scan_downloaded_data_dir as _scan_dl_dir

            cust_dl_items: List[Dict[str, Any]] = []
            for dl_i in _scan_dl_dir(folder_path):
                dl_rel = os.path.relpath(dl_i["path"], BASE_DIR).replace("\\", "/")
                cust_dl_items.append({
                    "name": dl_i["name"],
                    "label": dl_i.get("label") or dl_i["name"],
                    "portal": dl_i.get("portal") or "",
                    "ext": dl_i.get("ext") or "FILE",
                    "size_kb": dl_i.get("size_kb") or 0.0,
                    "download_url": f"/api/download-project-file?rel={quote(dl_rel)}",
                })
            customers.append({
                "id": folder,
                "folder_rel": folder,
                "preset_key": meta_info.get("preset_key") or folder,
                "name": meta_info.get("label") or re.sub(r"^\d+_", "", folder).replace("_", " "),
                "property": meta_info.get("property") or "Customer Document Folder",
                "doc_ref": meta_info.get("doc_ref") or f"{len(file_items)} file(s)",
                "primary_pdf": primary_pdf,
                "files": file_items,
                "downloaded_count": len(cust_dl_items),
                "downloaded_files": cust_dl_items,
            })

    _demo_secondary_doc = _resolve_project_file("Sample_Reference_Demo.docx")
    customers.append({
        "id": "preset_demo_secondary",
        "preset_key": "demo_secondary",
        "name": "Amitabh V. Kulkarni (Demo)",
        "property": "Flat 202, Demo Greens, Kalyan",
        "doc_ref": "P51700000002 | LIC HFL Reference",
        "primary_pdf": None,
        "files": [
            {
                "name": "Sample_Reference_Demo.docx",
                "ext": "DOCX",
                "size_kb": round(os.path.getsize(_demo_secondary_doc) / 1024, 1),
                "rel_path": "Sample_Reference_Demo.docx",
                "is_pdf": False,
            }
        ] if _demo_secondary_doc else [],
    })

    output_reports: List[Dict[str, Any]] = []
    if os.path.isdir(OUTPUT_DIR):
        raw_out = []
        for fname in os.listdir(OUTPUT_DIR):
            fpath = os.path.join(OUTPUT_DIR, fname)
            if os.path.isfile(fpath) and fname.lower().endswith(".docx") and not fname.startswith("~$"):
                st = os.stat(fpath)
                raw_out.append((
                    st.st_mtime,
                    {
                        "name": fname,
                        "size_kb": round(st.st_size / 1024, 1),
                        "modified": time.strftime("%d/%m/%Y %H:%M", time.localtime(st.st_mtime)),
                        "download_url": f"/download-report?filename={fname}",
                    },
                ))
        output_reports = [item for _, item in sorted(raw_out, key=lambda x: x[0], reverse=True)]

    reference_docs: List[Dict[str, Any]] = []
    _seen_refs: set = set()
    _ref_roots = [BASE_DIR] + ([BUNDLE_DIR] if os.path.realpath(BUNDLE_DIR) != os.path.realpath(BASE_DIR) else [])
    for _rr in _ref_roots:
        if not os.path.isdir(_rr):
            continue
        for fname in sorted(os.listdir(_rr)):
            if fname in _seen_refs:
                continue
            fpath = os.path.join(_rr, fname)
            if os.path.isfile(fpath) and fname.lower().endswith(".docx") and not fname.startswith("~$"):
                _seen_refs.add(fname)
                reference_docs.append({
                    "name": fname,
                    "size_kb": round(os.path.getsize(fpath) / 1024, 1),
                    "rel_path": fname,
                })

    search_folders: List[Dict[str, Any]] = []
    cases_root = os.path.join(OUTPUT_DIR, "cases")
    if os.path.isdir(cases_root):
        raw_folders = []
        for folder_name in os.listdir(cases_root):
            cdir = os.path.join(cases_root, folder_name)
            if not os.path.isdir(cdir):
                continue
            st_dir = os.stat(cdir)
            shots: List[Dict[str, Any]] = []
            sdir = os.path.join(cdir, "screenshots")
            if os.path.isdir(sdir):
                for sf in sorted(os.listdir(sdir)):
                    if sf.lower().endswith((".png", ".jpg", ".jpeg")):
                        sp = os.path.join(sdir, sf)
                        shots.append({
                            "name": sf,
                            "path": sp,
                            "url": f"/api/proof-image?path={quote(sp)}",
                        })
            case_files: List[Dict[str, Any]] = []
            docx_url = ""
            html_url = ""
            for cf in sorted(os.listdir(cdir)):
                cfp = os.path.join(cdir, cf)
                if os.path.isfile(cfp):
                    ext = os.path.splitext(cf)[1].lower()
                    rel_c = f"cases/{folder_name}/{cf}"
                    dl_u = f"/api/download-case-file?rel={quote(rel_c)}"
                    if ext == ".docx" and not docx_url:
                        docx_url = dl_u
                    elif ext == ".html" and not html_url:
                        html_url = dl_u
                    case_files.append({
                        "name": cf,
                        "ext": ext.lstrip(".").upper() or "FILE",
                        "size_kb": round(os.path.getsize(cfp) / 1024, 1),
                        "download_url": dl_u,
                    })
            dl_case_items: List[Dict[str, Any]] = []
            dl_sub = os.path.join(cdir, "downloaded_data")
            if os.path.isdir(dl_sub):
                for dfn in sorted(os.listdir(dl_sub)):
                    if dfn.lower() == "manifest.json" or dfn.startswith("~$"):
                        continue
                    dfp = os.path.join(dl_sub, dfn)
                    if os.path.isfile(dfp):
                        ext_d = os.path.splitext(dfn)[1].lstrip(".").upper() or "FILE"
                        dl_case_items.append({
                            "name": dfn,
                            "ext": ext_d,
                            "size_kb": round(os.path.getsize(dfp) / 1024, 1),
                            "download_url": f"/api/download-case-file?rel={quote(f'cases/{folder_name}/downloaded_data/{dfn}')}",
                        })
            raw_folders.append((
                st_dir.st_mtime,
                {
                    "folder_name": folder_name,
                    "case_folder": cdir,
                    "modified": time.strftime("%d/%m/%Y %H:%M", time.localtime(st_dir.st_mtime)),
                    "screenshot_count": len(shots),
                    "screenshots": shots,
                    "downloaded_count": len(dl_case_items),
                    "downloaded_files": dl_case_items,
                    "docx_url": docx_url,
                    "html_url": html_url,
                    "files": case_files,
                },
            ))
        search_folders = [item for _, item in sorted(raw_folders, key=lambda x: x[0], reverse=True)]

    from core.autopilot import list_inbox_dossiers

    return {
        "customers": customers,
        "inbox_cases": list_inbox_dossiers(),
        "output_reports": output_reports,
        "reference_docs": reference_docs,
        "search_folders": search_folders,
    }


def _safe_mtime_ns(path: Optional[str]) -> int:
    try:
        return os.stat(path).st_mtime_ns if path and os.path.exists(path) else 0
    except Exception:
        return 0


def _home_cache_signature(case_key: str, pdf_path: Optional[str], report_format: str, file_paths: Optional[List[str]] = None) -> str:
    """Build an invalidation signature covering active case, files, overrides, and output paths."""
    from core import verifier as _ver_mod

    resolved_pdf = pdf_path
    if not resolved_pdf and case_key:
        resolved_pdf = _preset_pdf_path(case_key)
    elif resolved_pdf and not os.path.isabs(resolved_pdf):
        cand = os.path.join(BASE_DIR, resolved_pdf)
        if os.path.exists(cand):
            resolved_pdf = cand
    desktop_iso = bool(get_runtime_desktop_info().get("isolated"))
    ov_path = getattr(_ver_mod, "VERIFIED_PORTALS_PATH", os.path.join(OUTPUT_DIR, "verified_portals.json"))
    sig_parts = [
        _MAHATITLE_BUILD,
        BASE_DIR,
        OUTPUT_DIR,
        _ACTIVE_CASE_FILE,
        str(desktop_iso),
        str(case_key or ""),
        str(resolved_pdf or ""),
        str(_safe_mtime_ns(resolved_pdf)),
        str(len(file_paths or [])),
        str(report_format or "sbi"),
        str(_safe_mtime_ns(_ACTIVE_CASE_FILE)),
        str(_safe_mtime_ns(ov_path)),
    ]
    return "|".join(sig_parts)


def _read_home_payload_cache(sig: str) -> Optional[Dict[str, Any]]:
    mem = _HOME_MEM_CACHE.get(sig)
    if isinstance(mem, dict):
        rep_fn = mem.get("report_filename") or ""
        if rep_fn and os.path.exists(os.path.join(OUTPUT_DIR, rep_fn)):
            return mem
    cache_path = os.path.join(OUTPUT_DIR, ".home_payload_cache.json")
    if os.path.exists(cache_path):
        try:
            with open(cache_path, "r", encoding="utf-8") as cf:
                raw = json.load(cf)
            if isinstance(raw, dict) and raw.get("sig") == sig and isinstance(raw.get("payload"), dict):
                payload = raw["payload"]
                rep_fn = payload.get("report_filename") or ""
                if rep_fn and os.path.exists(os.path.join(OUTPUT_DIR, rep_fn)):
                    _HOME_MEM_CACHE.clear()
                    _HOME_MEM_CACHE[sig] = payload
                    return payload
        except Exception:
            pass
    return None


def _write_home_payload_cache(sig: str, payload: Dict[str, Any]) -> None:
    try:
        _HOME_MEM_CACHE.clear()
        _HOME_MEM_CACHE[sig] = payload
        cache_path = os.path.join(OUTPUT_DIR, ".home_payload_cache.json")
        with open(cache_path, "w", encoding="utf-8") as cf:
            json.dump({"sig": sig, "payload": payload}, cf, ensure_ascii=False)
    except Exception:
        pass


def _save_active_case(
    case_key: str,
    pdf_path: Optional[str],
    report_format: str,
    payload: Optional[Dict[str, Any]] = None,
    file_paths: Optional[List[str]] = None,
) -> None:
    try:
        clean_fps = [p for p in (file_paths or []) if p]
        rec_case: Dict[str, Any] = {
            "case_key": case_key,
            "pdf_path": pdf_path,
            "report_format": report_format,
        }
        if len(clean_fps) > 1:
            rec_case["file_paths"] = clean_fps
        with open(_ACTIVE_CASE_FILE, "w", encoding="utf-8") as f:
            json.dump(rec_case, f, indent=2)
        if payload is not None:
            _write_home_payload_cache(_home_cache_signature(case_key, pdf_path, report_format, clean_fps), payload)
        else:
            _HOME_MEM_CACHE.clear()
    except Exception:
        pass


def _load_active_case_meta() -> dict:
    if os.path.exists(_ACTIVE_CASE_FILE):
        try:
            with open(_ACTIVE_CASE_FILE, "r", encoding="utf-8") as f:
                raw = json.load(f)
                if isinstance(raw, dict):
                    return raw
        except Exception:
            pass
    return {"case_key": "demo_primary", "pdf_path": None if (is_frozen() or os.environ.get("MAHATITLE_DATA_DIR")) else _preset_pdf_path("demo_primary"), "report_format": "sbi"}


def _build_case_payload(
    case_key: Optional[str] = None,
    pdf_path: Optional[str] = None,
    report_format: str = "sbi",
    live_api: bool = False,
    auto_browser: bool = False,
    progress_cb: Optional[Callable[[int, str], None]] = None,
    file_paths: Optional[List[str]] = None,
    use_project_cache: bool = False,
    run_ai_qa: bool = True,
    allow_cold_pdf_fallback: bool = True,
    allow_external_pdf: bool = False,
) -> Tuple[TitleInvestigationData, Dict[str, Any], str, str, str, str]:
    """Build TitleInvestigationData, run verification, save DOCX, and package UI response fields."""
    fmt = (report_format or "sbi").strip().lower()
    if fmt not in ("sbi", "lic"):
        fmt = "sbi"

    resolved_batch: List[str] = []
    for fp in (file_paths or []):
        res_fp = _resolve_project_file(fp)
        if res_fp:
            resolved_batch.append(res_fp)

    resolved_pdf: Optional[str] = _resolve_project_file(pdf_path)
    if not resolved_pdf and pdf_path and allow_external_pdf:
        cand_ext = os.path.realpath(os.path.expanduser(str(pdf_path).strip()))
        if os.path.isfile(cand_ext):
            resolved_pdf = cand_ext
    if not resolved_pdf and case_key and allow_cold_pdf_fallback:
        resolved_pdf = _preset_pdf_path(case_key)

    if resolved_batch:
        data, meta = build_data_from_folder_or_files(
            resolved_batch,
            live_api=live_api,
            report_format=fmt,
            auto_open_browser=auto_browser,
            progress_cb=progress_cb,
            use_project_cache=use_project_cache,
            run_ai_qa=run_ai_qa,
        )
        meta["case_key"] = case_key or "upload"
        meta["pdf_path"] = meta.get("primary_pdf") or resolved_pdf or resolved_batch[0]
    elif resolved_pdf:
        data, meta = build_data_from_upload_with_meta(
            resolved_pdf,
            live_api=live_api,
            report_format=fmt,
            auto_open_browser=auto_browser,
            progress_cb=progress_cb,
            use_project_cache=use_project_cache,
            run_ai_qa=run_ai_qa,
        )
        meta["case_key"] = case_key or "upload"
        meta["pdf_path"] = resolved_pdf
    elif case_key in ("demo_secondary", "demo_2"):
        data = build_demo_secondary_data()
        data.report_format = fmt
        if fmt == "sbi":
            sbi_meta = _extract_sbi_compiled_details(
                "",
                {"society_name": "", "area_kind": "Carpet Area", "rera_no": "P51700000002", "has_cc": True, "has_oc": False, "has_poa": False},
                data.property, data.registration, data.promoter, data.purchasers, data.approvals,
            )
            for k, v in sbi_meta.items():
                if v is not None and hasattr(data, k) and k != "devolution_chain":
                    setattr(data, k, v)
        run_full_verification(data, live_api=live_api, auto_open_browser=auto_browser, progress_cb=progress_cb, run_ai_qa=run_ai_qa)
        meta = {"ocr_used": False, "total_pages": 42, "matched_profile": f"Demo Secondary ({fmt.upper()})", "case_key": "demo_secondary", "pdf_path": None}
    else:
        data = build_demo_primary_data()
        data.report_format = fmt
        if fmt == "sbi":
            sbi_meta = _extract_sbi_compiled_details(
                "",
                {"society_name": "", "area_kind": "Carpet Area", "rera_no": "P52000000001", "has_cc": True, "has_oc": False, "has_poa": True},
                data.property, data.registration, data.promoter, data.purchasers, data.approvals,
            )
            for k, v in sbi_meta.items():
                if v is not None and hasattr(data, k) and k != "devolution_chain":
                    setattr(data, k, v)
        run_full_verification(data, live_api=live_api, auto_open_browser=auto_browser, progress_cb=progress_cb, run_ai_qa=run_ai_qa)
        meta = {"ocr_used": False, "total_pages": 74, "matched_profile": f"Demo Primary ({fmt.upper()})", "case_key": "demo_primary", "pdf_path": None}

    if progress_cb:
        progress_cb(94, "Generating formatted Word (.docx) & printable report...")
    raw_slug = f"{data.purchasers[0].name}_{data.property.flat_no}" if data.purchasers else "Title_Report"
    safe_slug = re.sub(r"[^A-Za-z0-9_\-]+", "_", raw_slug.replace("Mr. ", "").replace("Mrs. ", "")).strip("_") or "Agreement"
    prefix = "SBI_TIR_" if fmt == "sbi" else "Verification_Report_"
    out_filename = f"{prefix}{safe_slug}.docx"
    out_path = os.path.join(OUTPUT_DIR, out_filename)
    generate_title_report_docx(data, out_path)
    if progress_cb:
        progress_cb(98, "Finalizing results...")

    rera_no = next((a.reference_no for a in data.approvals if "rera" in a.authority.lower() or "rera" in a.document_type.lower()), "N/A")
    doc_key = resolve_doc_key(data, rera_no=rera_no)

    rera_id = ""
    for c in data.verification_checks:
        m_id = re.search(r"ID #(\d+)", c.details or "")
        if m_id:
            rera_id = m_id.group(1)
            break

    return data, meta, out_filename, doc_key, rera_no, rera_id


def _case_json_payload(
    data: TitleInvestigationData,
    meta: Dict[str, Any],
    out_filename: str,
    doc_key: str,
    rera_no: str,
    rera_id: str,
    extra: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    purchaser_0 = data.purchasers[0].name if data.purchasers else ""
    news_terms = " ".join(
        t for t in (
            data.society_name or data.property.building_name,
            data.promoter.name,
            data.property.node_village,
        ) if t and t != "Not Detected"
    ).strip()
    google_news_url = (
        f"https://www.google.com/search?q={quote_plus(news_terms + ' fraud OR RERA OR complaint OR dispute')}"
        if news_terms else "https://www.google.com/"
    )
    from core.client_downloads import scan_downloaded_data_dir

    cf_path = getattr(data, "case_folder", None) or ""
    dl_items_raw = list(getattr(data, "downloaded_files", None) or [])
    if cf_path:
        scanned_dl = scan_downloaded_data_dir(cf_path)
        if scanned_dl:
            seen_dn = {x.get("name") for x in dl_items_raw if x.get("name")}
            for sd_i in scanned_dl:
                if sd_i.get("name") not in seen_dn:
                    dl_items_raw.append(sd_i)
                    seen_dn.add(sd_i.get("name"))
    dl_items_ui: List[Dict[str, Any]] = []
    cases_root_real = os.path.realpath(os.path.join(OUTPUT_DIR, "cases"))
    base_real_dl = os.path.realpath(BASE_DIR)
    for item in dl_items_raw:
        fpath = str(item.get("path") or "")
        fname = str(item.get("name") or os.path.basename(fpath))
        if not fname:
            continue
        dl_u = ""
        if fpath:
            fp_real = os.path.realpath(fpath)
            if fp_real.startswith(cases_root_real + os.sep):
                rel_dl = os.path.relpath(fp_real, os.path.realpath(OUTPUT_DIR)).replace("\\", "/")
                dl_u = f"/api/download-case-file?rel={quote_plus(rel_dl)}"
            elif fp_real.startswith(base_real_dl + os.sep):
                rel_dl = os.path.relpath(fp_real, base_real_dl).replace("\\", "/")
                dl_u = f"/api/download-project-file?rel={quote_plus(rel_dl)}"
        dl_items_ui.append({
            "name": fname,
            "label": str(item.get("label") or fname),
            "portal": str(item.get("portal") or "Portal Search"),
            "ext": str(item.get("ext") or os.path.splitext(fname)[1].lstrip(".").upper() or "FILE"),
            "size_kb": float(item.get("size_kb") or 0.0),
            "source_url": str(item.get("source_url") or ""),
            "download_url": dl_u,
        })

    desk_info = get_runtime_desktop_info()
    is_serverless = bool(desk_info.get("serverless") or is_vercel_or_serverless())
    report_docx_b64: Optional[str] = None
    if is_serverless and out_filename:
        docx_path = os.path.join(OUTPUT_DIR, os.path.basename(out_filename))
        if os.path.isfile(docx_path) and os.path.getsize(docx_path) <= 2 * 1024 * 1024:
            try:
                with open(docx_path, "rb") as df:
                    report_docx_b64 = base64.b64encode(df.read()).decode("ascii")
            except Exception:
                report_docx_b64 = None

    payload: Dict[str, Any] = {
        "success": True,
        "desktop_isolated": bool(desk_info.get("isolated")),
        "serverless": is_serverless,
        "base_dir": BASE_DIR,
        "filename": os.path.basename(meta.get("pdf_path") or out_filename),
        "case_key": meta.get("case_key") or "upload",
        "pdf_path": meta.get("pdf_path"),
        "report_format": data.report_format,
        "doc_key": doc_key,
        "meta": meta,
        "overall_verdict": data.overall_verdict,
        "title_certificate_text": data.title_certificate_text,
        "case_folder": cf_path,
        "proof_screenshots": list(getattr(data, "proof_screenshots", None) or []),
        "downloaded_files": dl_items_ui,
        "verification_checks": [c.model_dump() for c in data.verification_checks],
        "audit_findings": [f.model_dump() for f in data.audit_findings],
        "missing_documents": data.missing_documents,
        "parsed": {
            "purchasers": [p.name for p in data.purchasers],
            "promoter": data.promoter.name,
            "flat_no": data.property.flat_no,
            "floor": data.property.floor,
            "building": data.property.building_name,
            "society": data.society_name,
            "plot": data.property.plot_no,
            "sector": data.property.sector_no,
            "location": f"{data.property.node_village}, Taluka {data.property.taluka}, Dist. {data.property.district}",
            "doc_no": data.registration.document_no,
            "registration_date": data.registration.registration_date,
            "consideration": f"₹{data.registration.consideration_amount:,.0f}" if data.registration.consideration_amount else "Not Detected",
            "stamp_duty": f"₹{data.registration.stamp_duty_paid:,.0f}" if data.registration.stamp_duty_paid else "Not Detected",
            "gras_grn": data.registration.gras_challan_grn or "Not Detected",
            "rera": rera_no,
            "devolution_count": len(data.devolution_chain),
            "search_years": len(data.search_years),
        },
        "search_params": {
            "doc_key": doc_key,
            "district": data.property.district,
            "taluka": data.property.taluka,
            "node": data.property.node_village,
            "plot_no": data.property.plot_no,
            "sector_no": data.property.sector_no,
            "flat_no": data.property.flat_no,
            "consideration_amount": data.registration.consideration_amount,
            "doc_no": data.registration.document_no,
            "reg_date": data.registration.registration_date,
            "gras_grn": data.registration.gras_challan_grn or "",
            "gras_bank": data.registration.gras_bank_name or "",
            "amount": int((data.registration.stamp_duty_paid or 0) + (data.registration.registration_fee_paid or 0)),
            "party_name": purchaser_0,
            "vendors": data.promoter.name,
            "society_name": data.society_name or data.property.building_name,
            "rera_no": rera_no,
            "rera_proj_id": rera_id,
            "google_news_url": google_news_url,
            "case_folder": cf_path,
        },
        "report_filename": out_filename,
        "download_url": f"/download-report?filename={out_filename}",
        **({"report_docx_b64": report_docx_b64} if report_docx_b64 else {}),
        "report_html": render_sbi_report_html(data),
    }
    if extra:
        payload.update(extra)
    return payload


def _attach_autopilot_case_payload(out: Dict[str, Any]) -> Dict[str, Any]:
    """Attach full case_payload onto synchronous serverless autopilot responses."""
    tok = out.get("token")
    if tok:
        cached = pop_autopilot_result_data(tok)
        if cached is not None:
            data, meta, out_filename, doc_key, rera_no, rera_id = cached
            out["case_payload"] = _case_json_payload(data, meta, out_filename, doc_key, rera_no, rera_id)
    return out


@app.get("/api/health")
async def api_health():
    """Lightweight millisecond health probe for RUN_WORKBENCH launcher (never triggers PDF parsing)."""
    desk_info = get_runtime_desktop_info()
    return JSONResponse({
        "ok": True,
        "build": _MAHATITLE_BUILD,
        "desktop_isolated": bool(desk_info.get("isolated")),
        "serverless": bool(desk_info.get("serverless") or is_vercel_or_serverless()),
    })


@app.get("/favicon.ico")
async def favicon():
    return Response(status_code=204)


@app.get("/api/settings")
async def api_get_settings():
    """Return masked AI & external paid API configuration status (never returns raw keys)."""
    from core.ai_auditor import get_masked_api_settings

    return JSONResponse(get_masked_api_settings())


@app.post("/api/settings")
async def api_save_settings(request: Request):
    """Save optional Anthropic / Serper / eCourts / Bhulekh / KYC API configuration cleanly."""
    from core.ai_auditor import save_api_settings

    body = await request.json()
    if not isinstance(body, dict):
        return JSONResponse({"error": "Invalid JSON body"}, status_code=400)
    masked = save_api_settings(body)
    return JSONResponse({"success": True, "settings": masked})


@app.post("/api/settings/test")
async def api_test_settings():
    """Live connectivity check across configured Claude, ChatGPT, Gemini, Serper, eCourts, Bhulekh & KYC APIs."""
    from core.ai_auditor import test_api_connections

    connections = await asyncio.to_thread(test_api_connections)
    return JSONResponse({"success": True, "connections": connections})


@app.post("/api/review-finalize-draft")
async def api_review_finalize_draft(request: Request):
    """Run AI Draft Review & Finalizing (Gemini / ChatGPT / Claude) on the active TIR draft and regenerate Word/HTML."""
    from core.ai_auditor import review_and_finalize_draft_with_ai
    from core.verifier import recompute_overall_verdict

    try:
        body = await request.json()
    except Exception:
        body = {}
    if not isinstance(body, dict):
        body = {}

    active = _load_active_case_meta()
    case_key = (body.get("case_key") or active.get("case_key") or "demo_primary").strip()
    pdf_path = body.get("pdf_path") or active.get("pdf_path")
    fmt = (body.get("report_format") or active.get("report_format") or "sbi").strip().lower()
    if fmt not in ("sbi", "lic"):
        fmt = "sbi"
    prov_req = (body.get("review_provider") or "auto").strip().lower()
    explicit_prov = prov_req in ("gemini", "openai", "anthropic")

    folder_files: Optional[List[str]] = None
    act_fps = [fp for fp in (active.get("file_paths") or []) if fp and os.path.isfile(fp)]
    if len(act_fps) > 1 and (not pdf_path or pdf_path == active.get("pdf_path") or pdf_path in act_fps):
        folder_files = act_fps
    if folder_files is None and pdf_path:
        real_cand = _resolve_project_file(pdf_path)
        if real_cand:
            parent_dir = os.path.dirname(real_cand)
            docs_real = os.path.realpath(CUSTOMER_DOCS_DIR)
            ups_real = os.path.realpath(UPLOAD_DIR)
            if (
                (parent_dir.startswith(docs_real + os.sep) and parent_dir != docs_real)
                or (parent_dir.startswith(ups_real + os.sep) and "_upload_batch_" in os.path.basename(parent_dir).lower())
            ):
                allowed_exts = (".pdf", ".docx", ".png", ".jpg", ".jpeg")
                cands = [
                    os.path.join(parent_dir, fn)
                    for fn in sorted(os.listdir(parent_dir))
                    if os.path.isfile(os.path.join(parent_dir, fn))
                    and os.path.splitext(fn)[1].lower() in allowed_exts
                    and not fn.lower().startswith(("01_tir_", "~$"))
                    and "manual_report" not in fn.lower()
                ]
                if len(cands) > 1:
                    folder_files = cands

    def _run_review():
        data, meta, out_filename, doc_key, rera_no, rera_id = _build_case_payload(
            case_key=case_key,
            pdf_path=pdf_path,
            report_format=fmt,
            live_api=True,
            auto_browser=False,
            file_paths=folder_files,
            use_project_cache=True,
            run_ai_qa=False,
        )
        res = review_and_finalize_draft_with_ai(
            data,
            provider_override=prov_req if explicit_prov else None,
            strict_provider=explicit_prov,
            apply_draft_updates=True,
        )
        if not res.get("used"):
            return None, {"error": res.get("error") or "No AI API key (Gemini / ChatGPT / Claude) configured or funded."}

        chk = res.get("check")
        if chk is not None:
            data.verification_checks = [
                c for c in (data.verification_checks or [])
                if "ai legal cross-audit" not in (c.check_name or "").lower()
                and "ai draft review" not in (c.check_name or "").lower()
            ] + [chk]
        existing_titles = {f.title.lower() for f in (data.audit_findings or [])}
        for qf in (res.get("findings") or []):
            if qf.title.lower() not in existing_titles:
                data.audit_findings.append(qf)
                existing_titles.add(qf.title.lower())
        recompute_overall_verdict(data)

        out_path = os.path.join(OUTPUT_DIR, out_filename)
        generate_title_report_docx(data, out_path)
        if getattr(data, "case_folder", None) and os.path.isdir(data.case_folder):
            try:
                generate_title_report_docx(data, os.path.join(data.case_folder, out_filename))
                case_html = os.path.join(data.case_folder, os.path.splitext(out_filename)[0] + ".html")
                with open(case_html, "w", encoding="utf-8") as hf:
                    hf.write(f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>{out_filename}</title></head><body>{render_sbi_report_html(data)}</body></html>")
            except Exception:
                pass

        review_summary = {
            "provider": res.get("provider"),
            "provider_key": res.get("provider_key"),
            "model": res.get("model"),
            "verdict": res.get("verdict"),
            "score": res.get("score"),
            "summary": res.get("summary"),
            "flow_updated": bool(res.get("flow_updated")),
            "opinion_updated": bool(res.get("opinion_updated")),
            "estimated_usd": (res.get("usage") or {}).get("estimated_usd", 0.0),
            "cached": bool(res.get("cached")),
        }
        return _case_json_payload(data, meta, out_filename, doc_key, rera_no, rera_id, {"review_result": review_summary}), None

    payload, err_info = await asyncio.to_thread(_run_review)
    if err_info:
        return JSONResponse({"success": False, "error": err_info["error"]}, status_code=400)
    return JSONResponse(payload)


@app.post("/api/inbox-scan")
async def api_inbox_scan(request: Request):
    """Pre-extract and verify all newly dropped customer folders under customer_documents/_INBOX/."""
    from core.autopilot import scan_inbox_dossiers

    try:
        body = await request.json()
    except Exception:
        body = {}
    fmt = (body.get("report_format") or "sbi").strip().lower() if isinstance(body, dict) else "sbi"
    if fmt not in ("sbi", "lic"):
        fmt = "sbi"
    force_recheck = bool(body.get("force_recheck", False)) if isinstance(body, dict) else False
    out = await asyncio.to_thread(scan_inbox_dossiers, report_format=fmt, force_recheck=force_recheck)
    out["workspace"] = _scan_project_workspace()
    return JSONResponse(out)


@app.post("/api/inbox-start-case")
async def api_inbox_start_case(request: Request):
    """Launch Watch-Mode Autopilot Chrome on a specific customer_documents/_INBOX/<Case>/ folder."""
    body = await request.json()
    folder_rel = (body.get("folder_rel") or "").strip().replace("\\", "/").strip("/")
    clean_sub = folder_rel[len("_INBOX/"):] if folder_rel.startswith("_INBOX/") else folder_rel
    fmt = (body.get("report_format") or "sbi").strip().lower()
    if fmt not in ("sbi", "lic"):
        fmt = "sbi"
    p_mode = _normalize_portal_mode(body.get("portal_mode"))
    force_recheck = bool(body.get("force_recheck", False))

    inbox_real = os.path.realpath(os.path.join(CUSTOMER_DOCS_DIR, "_INBOX"))
    sub_real = os.path.realpath(os.path.join(inbox_real, clean_sub))
    if not clean_sub or not sub_real.startswith(inbox_real + os.sep) or not os.path.isdir(sub_real):
        return JSONResponse({"success": False, "error": "Inbox case folder not found"}, status_code=404)

    allowed_exts = (".pdf", ".docx", ".png", ".jpg", ".jpeg")
    folder_files = [
        os.path.join(sub_real, fn)
        for fn in sorted(os.listdir(sub_real))
        if os.path.isfile(os.path.join(sub_real, fn))
        and os.path.splitext(fn)[1].lower() in allowed_exts
        and not fn.lower().startswith(("01_tir_", "~$"))
        and "manual_report" not in fn.lower()
    ]
    pdfs = [p for p in folder_files if p.lower().endswith(".pdf")]
    if not pdfs and not [p for p in folder_files if p.lower().endswith(".docx")]:
        return JSONResponse({"success": False, "error": "Inbox subfolder contains no PDF or DOCX agreement."}, status_code=400)

    primary_pdf = (pdfs[0] if pdfs else folder_files[0])
    _save_active_case("upload", primary_pdf, fmt)
    out = start_autopilot_job(
        case_key="upload",
        pdf_path=primary_pdf,
        report_format=fmt,
        force_recheck=force_recheck,
        portal_mode=p_mode,
        file_paths=folder_files,
    )
    out.update({
        "mode": "autopilot",
        "case_key": "upload",
        "pdf_path": primary_pdf,
        "report_format": fmt,
        "folder_rel": f"_INBOX/{clean_sub}",
        "file_count": len(folder_files),
    })
    return JSONResponse(out)


@app.post("/api/inbox-mark-done")
async def api_inbox_mark_done(request: Request):
    """Mark a completed _INBOX case folder done and return updated workspace inventory."""
    from core.autopilot import mark_inbox_dossier_completed

    body = await request.json()
    res = mark_inbox_dossier_completed((body.get("folder_rel") or "").strip())
    if not res.get("success"):
        return JSONResponse(res, status_code=404)
    return JSONResponse({"success": True, "entry": res.get("entry"), "workspace": _scan_project_workspace()})


@app.get("/assets/{filename}")
async def serve_asset(filename: str):
    path = os.path.join(ASSETS_DIR, os.path.basename(filename))
    if not os.path.exists(path):
        return JSONResponse({"error": "Asset not found"}, status_code=404)
    return FileResponse(path)


@app.get("/download-report")
async def download_report(filename: str = "Title_Investigation_Report_Demo_Case.docx"):
    safe_name = os.path.basename(filename)
    path = os.path.join(OUTPUT_DIR, safe_name)
    if not os.path.exists(path):
        rebuilt = _ensure_demo_docx(safe_name)
        if rebuilt and os.path.exists(rebuilt):
            path = rebuilt
        else:
            return JSONResponse({"error": "File not found"}, status_code=404)
    return FileResponse(
        path=path,
        filename=safe_name,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.get("/api/project-files")
async def project_files():
    return JSONResponse(_scan_project_workspace())


@app.get("/api/download-project-file")
async def download_project_file(rel: str):
    clean_rel = (rel or "").replace("\\", "/").lstrip("/")
    target = _resolve_project_file(clean_rel)
    ext = os.path.splitext(target or "")[1].lower()
    allowed_p_exts = (".pdf", ".docx", ".doc", ".html", ".htm", ".csv", ".json", ".png", ".jpg", ".jpeg", ".xlsx", ".txt")
    if not target or ext not in allowed_p_exts:
        return JSONResponse({"error": "Project document not found"}, status_code=404)
    return FileResponse(path=target, filename=os.path.basename(target))


@app.get("/api/proof-image")
async def serve_proof_image(path: str):
    """Serve proof screenshots stored strictly inside OUTPUT_DIR."""
    if not path:
        return JSONResponse({"error": "Missing path"}, status_code=400)
    out_real = os.path.realpath(OUTPUT_DIR)
    candidate = path if os.path.isabs(path) else os.path.join(BASE_DIR, path)
    target = os.path.realpath(candidate)
    ext = os.path.splitext(target)[1].lower()
    if not target.startswith(out_real + os.sep) or ext not in (".png", ".jpg", ".jpeg") or not os.path.isfile(target):
        return JSONResponse({"error": "Proof screenshot not found"}, status_code=404)
    return FileResponse(path=target)


@app.get("/api/download-case-file")
async def download_case_file(rel: str):
    """Serve files from a dedicated search folder strictly under OUTPUT_DIR/cases/."""
    clean_rel = (rel or "").replace("\\", "/").lstrip("/")
    cases_real = os.path.realpath(os.path.join(OUTPUT_DIR, "cases"))
    target = os.path.realpath(os.path.join(OUTPUT_DIR, clean_rel))
    ext = os.path.splitext(target)[1].lower()
    allowed_exts = (".docx", ".doc", ".pdf", ".html", ".csv", ".json", ".png", ".jpg", ".jpeg")
    if not target.startswith(cases_real + os.sep) or ext not in allowed_exts or not os.path.isfile(target):
        return JSONResponse({"error": "Case file not found"}, status_code=404)
    return FileResponse(path=target, filename=os.path.basename(target))


def _update_upload_job(job_id: str, percent: Optional[int] = None, stage: Optional[str] = None, **extra) -> None:
    with _UPLOAD_JOBS_LOCK:
        job = _UPLOAD_JOBS.get(job_id)
        if not job:
            return
        if percent is not None:
            job["percent"] = max(int(job.get("percent", 0)), min(100, int(percent)))
        if stage is not None:
            job["stage"] = stage
        job.update(extra)


def _run_upload_job(
    job_id: str,
    save_path: str,
    fmt: str,
    file_paths: Optional[List[str]] = None,
    use_project_cache: bool = False,
) -> None:
    def _on_progress(pct: int, msg: str) -> None:
        _update_upload_job(job_id, percent=pct, stage=msg)

    try:
        data, meta, out_filename, doc_key, rera_no, rera_id = _build_case_payload(
            case_key="upload",
            pdf_path=save_path,
            report_format=fmt,
            live_api=True,
            auto_browser=True,
            progress_cb=_on_progress,
            file_paths=file_paths,
            use_project_cache=use_project_cache,
        )
        if not getattr(data, "case_folder", None):
            try:
                from core.autopilot import create_case_folder
                from core.report_generator import render_sbi_report_html as _render_html_case

                raw_slug = f"{data.purchasers[0].name}_{data.property.flat_no}" if data.purchasers else os.path.splitext(os.path.basename(save_path))[0]
                cpaths = create_case_folder(OUTPUT_DIR, raw_slug)
                cdir = cpaths["case_dir"]
                data.case_folder = cdir
                for src_fp in (file_paths or [save_path]):
                    if src_fp and os.path.exists(src_fp) and os.path.getsize(src_fp) <= 100 * 1024 * 1024:
                        dst_fp = os.path.join(cdir, os.path.basename(src_fp))
                        if not os.path.exists(dst_fp):
                            shutil.copy2(src_fp, dst_fp)
                out_docx = os.path.join(OUTPUT_DIR, out_filename)
                if os.path.exists(out_docx):
                    shutil.copy2(out_docx, os.path.join(cdir, out_filename))
                c_html_path = os.path.join(cdir, os.path.splitext(out_filename)[0] + ".html")
                with open(c_html_path, "w", encoding="utf-8") as hf:
                    hf.write(f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>{out_filename}</title></head><body>{_render_html_case(data)}</body></html>")
                from core.client_downloads import resolve_client_download_dirs, scan_downloaded_data_dir, write_downloaded_artifact

                dl_dirs_u = resolve_client_download_dirs(BASE_DIR, case_dir=cdir, data=data, source_paths=file_paths or [save_path])
                if os.path.exists(out_docx):
                    write_downloaded_artifact(dl_dirs_u, out_filename, src_path=out_docx, label="Generated Report (.docx)", portal="MahaTitle AI Report")
                data.downloaded_files = scan_downloaded_data_dir(cdir)
            except Exception:
                pass
        payload = _case_json_payload(
            data, meta, out_filename, doc_key, rera_no, rera_id
        )
        _save_active_case("upload", save_path, fmt, payload=payload, file_paths=file_paths)
        payload = dict(payload, workspace=_scan_project_workspace())
        _update_upload_job(
            job_id,
            percent=100,
            stage="All checks finished and Word report is ready!",
            done=True,
            result=payload,
        )
    except Exception as exc:
        _update_upload_job(job_id, done=True, error=str(exc), stage=f"Error: {exc}")


@app.post("/api/upload-start")
async def upload_start(file: UploadFile = File(...), report_format: str = Form("sbi")):
    """Save uploaded PDF immediately and run full automated verification with live percentage progress."""
    if not file.filename.lower().endswith(".pdf"):
        return JSONResponse({"error": "Only PDF files are supported."}, status_code=400)

    fmt = (report_format if isinstance(report_format, str) else "sbi").strip().lower()
    if fmt not in ("sbi", "lic"):
        fmt = "sbi"

    safe_name = f"{uuid.uuid4().hex}_{os.path.basename(file.filename)}"
    save_path = os.path.join(UPLOAD_DIR, safe_name)
    with open(save_path, "wb") as f:
        shutil.copyfileobj(file.file, f)

    job_id = uuid.uuid4().hex
    with _UPLOAD_JOBS_LOCK:
        _UPLOAD_JOBS[job_id] = {
            "job_id": job_id,
            "filename": os.path.basename(file.filename),
            "percent": 5,
            "stage": "Agreement PDF received. Starting automated checks...",
            "done": False,
            "error": None,
            "result": None,
        }

    if is_vercel_or_serverless():
        await asyncio.to_thread(_run_upload_job, job_id, save_path, fmt)
        with _UPLOAD_JOBS_LOCK:
            snapshot = dict(_UPLOAD_JOBS.get(job_id) or {})
        return JSONResponse({
            "success": not bool(snapshot.get("error")),
            "job_id": job_id,
            "percent": snapshot.get("percent", 100),
            "done": True,
            "error": snapshot.get("error"),
            "result": snapshot.get("result"),
        })

    t = threading.Thread(target=_run_upload_job, args=(job_id, save_path, fmt), daemon=True)
    t.start()
    return JSONResponse({"success": True, "job_id": job_id, "percent": 5})


@app.get("/api/upload-progress/{job_id}")
async def upload_progress(job_id: str):
    """Return live percentage progress and final report payload once done."""
    with _UPLOAD_JOBS_LOCK:
        job = _UPLOAD_JOBS.get(job_id)
        if not job:
            return JSONResponse({"error": "Upload job not found"}, status_code=404)
        snapshot = dict(job)
    return JSONResponse(snapshot)


@app.post("/upload-agreement")
async def upload_agreement(file: UploadFile = File(...), report_format: str = Form("sbi")):
    """Accepts a PDF agreement, parses it, generates the SBI/LIC Word & HTML report, returns metadata."""
    if not file.filename.lower().endswith(".pdf"):
        return JSONResponse({"error": "Only PDF files are supported."}, status_code=400)

    fmt = (report_format if isinstance(report_format, str) else "sbi").strip().lower()
    if fmt not in ("sbi", "lic"):
        fmt = "sbi"

    safe_name = f"{uuid.uuid4().hex}_{os.path.basename(file.filename)}"
    save_path = os.path.join(UPLOAD_DIR, safe_name)
    with open(save_path, "wb") as f:
        shutil.copyfileobj(file.file, f)

    try:
        data, meta, out_filename, doc_key, rera_no, rera_id = await asyncio.to_thread(
            _build_case_payload,
            case_key="upload",
            pdf_path=save_path,
            report_format=fmt,
            live_api=True,
            auto_browser=True,
        )
        _base_payload = _case_json_payload(data, meta, out_filename, doc_key, rera_no, rera_id)
        _save_active_case("upload", save_path, fmt, payload=_base_payload)
        return JSONResponse(dict(_base_payload, workspace=_scan_project_workspace()))
    except Exception as e:
        return JSONResponse({"error": str(e)}, status_code=500)


@app.post("/api/load-case")
async def load_case(request: Request):
    """Load any preset customer, customer_documents PDF, or active uploaded PDF."""
    body = await request.json()
    case_key = (body.get("case_key") or "demo_primary").strip()
    pdf_path = body.get("pdf_path")
    fmt = (body.get("report_format") or "sbi").strip().lower()
    live_api = bool(body.get("live_api", True))
    req_fps = body.get("file_paths") if isinstance(body.get("file_paths"), list) else None
    if not req_fps and case_key == "upload":
        active_meta = _load_active_case_meta()
        act_fps = [fp for fp in (active_meta.get("file_paths") or []) if fp and os.path.isfile(fp)]
        if len(act_fps) > 1 and (not pdf_path or pdf_path == active_meta.get("pdf_path") or pdf_path in act_fps):
            req_fps = act_fps

    data, meta, out_filename, doc_key, rera_no, rera_id = await asyncio.to_thread(
        _build_case_payload,
        case_key=case_key,
        pdf_path=pdf_path,
        report_format=fmt,
        live_api=live_api,
        auto_browser=live_api,
        file_paths=req_fps,
    )
    _payload = _case_json_payload(data, meta, out_filename, doc_key, rera_no, rera_id)
    _save_active_case(meta.get("case_key", case_key), meta.get("pdf_path"), fmt, payload=_payload, file_paths=req_fps)
    return JSONResponse(_payload)


@app.post("/api/browser-verify-open")
async def browser_verify_open(request: Request):
    """Run Playwright Chromium ONLY on open non-CAPTCHA portals (Bombay HC Party Search & CIDCO NIAMS)."""
    body = await request.json()
    active = _load_active_case_meta()
    case_key = body.get("case_key") or active.get("case_key")
    pdf_path = body.get("pdf_path") or active.get("pdf_path")
    fmt = (body.get("report_format") or active.get("report_format") or "sbi").strip().lower()

    data, meta, out_filename, doc_key, rera_no, rera_id = _build_case_payload(
        case_key=case_key, pdf_path=pdf_path, report_format=fmt, live_api=False
    )

    party_names = [p.name for p in data.purchasers]
    if data.promoter and data.promoter.name and data.promoter.name != "Not Detected":
        for part in re.split(r"\s*&\s*", data.promoter.name):
            if part.strip():
                party_names.append(part.strip())

    soc_or_bldg = data.society_name or data.property.building_name
    browser_results = await asyncio.to_thread(
        verify_open_portals_in_browser,
        party_names,
        soc_or_bldg,
        ["2024", "2025", "2026"],
        True,
    )

    for chk_name, res in browser_results.items():
        save_manual_portal_override(
            doc_key=doc_key,
            check_name=chk_name,
            status=res["status"],
            details=res["details"],
            source=res["source"],
            evidence_url=res.get("evidence_url"),
        )

    data, meta, out_filename, doc_key, rera_no, rera_id = _build_case_payload(
        case_key=case_key, pdf_path=pdf_path, report_format=fmt, live_api=True
    )
    return JSONResponse(_case_json_payload(data, meta, out_filename, doc_key, rera_no, rera_id, {"browser_results": browser_results}))


def _normalize_portal_mode(val: Any) -> str:
    mode = (val if isinstance(val, str) else "full").strip().lower()
    return "essential" if mode == "essential" else "full"


@app.post("/api/upload-batch-start")
async def upload_batch_start(
    files: List[UploadFile] = File(...),
    report_format: str = Form("sbi"),
    auto_watch: str = Form("1"),
    portal_mode: str = Form("full"),
    force_recheck: str = Form("0"),
):
    """Upload multiple PDFs and/or PNG/JPG scans together as a single customer dossier."""
    allowed_exts = (".pdf", ".png", ".jpg", ".jpeg")
    fmt = (report_format if isinstance(report_format, str) else "sbi").strip().lower()
    if fmt not in ("sbi", "lic"):
        fmt = "sbi"
    p_mode = _normalize_portal_mode(portal_mode)
    recheck = (str(force_recheck).strip() == "1")

    batch_dir = os.path.join(UPLOAD_DIR, f"batch_{uuid.uuid4().hex[:10]}")
    os.makedirs(batch_dir, exist_ok=True)
    saved_paths: List[str] = []
    pdf_cands: List[str] = []
    for f_obj in files or []:
        fname = os.path.basename(f_obj.filename or "")
        ext = os.path.splitext(fname)[1].lower()
        if not fname or ext not in allowed_exts:
            continue
        dst = os.path.join(batch_dir, fname)
        with open(dst, "wb") as out_f:
            shutil.copyfileobj(f_obj.file, out_f)
        saved_paths.append(dst)
        if ext == ".pdf":
            pdf_cands.append(dst)

    def _batch_pdf_rank(p_str: str) -> tuple:
        ln = os.path.basename(p_str).lower()
        is_supp = any(k in ln for k in ("receipt", "challan", "gras", "maintenance", "possession", "parking", "share", "chain", "1st_", "2nd_", "3rd_", "4th_"))
        is_curr = "current" in ln or ("draft" in ln and "agreement" in ln) or ("agreement" in ln and not is_supp)
        return (1 if is_curr else (0 if not is_supp else -1), os.path.getsize(p_str) if os.path.exists(p_str) else 0)

    primary_pdf: Optional[str] = max(pdf_cands, key=_batch_pdf_rank) if pdf_cands else None

    if not saved_paths or not primary_pdf:
        shutil.rmtree(batch_dir, ignore_errors=True)
        return JSONResponse(
            {"success": False, "error": "Please include at least one Agreement PDF alongside any Index-II, Challan, or scanned images (.pdf, .png, .jpg)."},
            status_code=400,
        )

    _save_active_case("upload", primary_pdf, fmt, file_paths=saved_paths)
    if str(auto_watch).strip() == "1":
        out = await asyncio.to_thread(
            start_autopilot_job,
            case_key="upload",
            pdf_path=primary_pdf,
            report_format=fmt,
            force_recheck=recheck,
            portal_mode=p_mode,
            file_paths=saved_paths,
        )
        out.update({
            "mode": "autopilot",
            "case_key": "upload",
            "pdf_path": primary_pdf,
            "report_format": fmt,
            "file_count": len(saved_paths),
            "filename": os.path.basename(primary_pdf),
        })
        return JSONResponse(_attach_autopilot_case_payload(out))

    job_id = uuid.uuid4().hex
    with _UPLOAD_JOBS_LOCK:
        _UPLOAD_JOBS[job_id] = {
            "job_id": job_id,
            "filename": f"{len(saved_paths)} file(s)",
            "percent": 5,
            "stage": f"Received {len(saved_paths)} dossier file(s). Extracting & classifying...",
            "done": False,
            "error": None,
            "result": None,
        }
    if is_vercel_or_serverless():
        await asyncio.to_thread(_run_upload_job, job_id, primary_pdf, fmt, saved_paths, not recheck)
        with _UPLOAD_JOBS_LOCK:
            snapshot = dict(_UPLOAD_JOBS.get(job_id) or {})
        return JSONResponse({
            "success": not bool(snapshot.get("error")),
            "mode": "job",
            "job_id": job_id,
            "percent": snapshot.get("percent", 100),
            "done": True,
            "error": snapshot.get("error"),
            "result": snapshot.get("result"),
            "file_count": len(saved_paths),
        })
    t = threading.Thread(
        target=_run_upload_job,
        args=(job_id, primary_pdf, fmt),
        kwargs={"file_paths": saved_paths, "use_project_cache": not recheck},
        daemon=True,
    )
    t.start()
    return JSONResponse({
        "success": True,
        "mode": "job",
        "job_id": job_id,
        "percent": 5,
        "file_count": len(saved_paths),
    })


@app.post("/api/analyze-customer-folder")
async def analyze_customer_folder(request: Request):
    """Ingest ALL PDFs and scanned images inside a customer_documents/<folder> directory together."""
    body = await request.json()
    folder_rel = (body.get("folder_rel") or "").strip().replace("\\", "/").strip("/")
    fmt = (body.get("report_format") or "sbi").strip().lower()
    if fmt not in ("sbi", "lic"):
        fmt = "sbi"
    auto_watch = bool(body.get("auto_watch", False))
    p_mode = _normalize_portal_mode(body.get("portal_mode"))
    force_recheck = bool(body.get("force_recheck", False))

    docs_real = os.path.realpath(CUSTOMER_DOCS_DIR)
    folder_path = os.path.realpath(os.path.join(CUSTOMER_DOCS_DIR, folder_rel))
    if not folder_rel or not folder_path.startswith(docs_real + os.sep) or not os.path.isdir(folder_path):
        return JSONResponse({"success": False, "error": "Customer folder not found"}, status_code=404)

    allowed_exts = (".pdf", ".docx", ".png", ".jpg", ".jpeg")
    folder_files = [
        os.path.join(folder_path, fn)
        for fn in sorted(os.listdir(folder_path))
        if os.path.isfile(os.path.join(folder_path, fn))
        and os.path.splitext(fn)[1].lower() in allowed_exts
        and not fn.lower().startswith(("01_tir_", "~$"))
        and "manual_report" not in fn.lower()
    ]
    pdfs = [p for p in folder_files if p.lower().endswith(".pdf")]
    if not pdfs and not [p for p in folder_files if p.lower().endswith(".docx")]:
        return JSONResponse({"success": False, "error": "Selected customer folder contains no readable PDF or DOCX files."}, status_code=400)

    primary_pdf = (
        next((p for p in pdfs if "current" in os.path.basename(p).lower()), None)
        or next((p for p in pdfs if "draft" in os.path.basename(p).lower()), None)
        or (pdfs[0] if pdfs else folder_files[0])
    )
    _save_active_case("upload", primary_pdf, fmt, file_paths=folder_files)
    if auto_watch:
        out = await asyncio.to_thread(
            start_autopilot_job,
            case_key="upload",
            pdf_path=primary_pdf,
            report_format=fmt,
            force_recheck=force_recheck,
            portal_mode=p_mode,
            file_paths=folder_files,
        )
        out.update({
            "mode": "autopilot",
            "case_key": "upload",
            "pdf_path": primary_pdf,
            "report_format": fmt,
            "file_count": len(folder_files),
            "folder_rel": folder_rel,
        })
        return JSONResponse(_attach_autopilot_case_payload(out))

    data, meta, out_filename, doc_key, rera_no, rera_id = await asyncio.to_thread(
        _build_case_payload,
        case_key="upload",
        pdf_path=primary_pdf,
        report_format=fmt,
        live_api=True,
        auto_browser=False,
        file_paths=folder_files,
        use_project_cache=not force_recheck,
    )
    payload = _case_json_payload(data, meta, out_filename, doc_key, rera_no, rera_id)
    _save_active_case("upload", primary_pdf, fmt, payload=payload, file_paths=folder_files)
    payload = dict(payload, mode="direct", file_count=len(folder_files), folder_rel=folder_rel)
    return JSONResponse(payload)


@app.post("/api/autopilot-start-upload")
async def autopilot_start_upload(
    file: UploadFile = File(...),
    report_format: str = Form("sbi"),
    force_recheck: str = Form("0"),
    portal_mode: str = Form("full"),
):
    """Save uploaded PDF immediately and launch 1-Click Sequential Watch-Mode Autopilot."""
    if not file.filename.lower().endswith(".pdf"):
        return JSONResponse({"error": "Only PDF files are supported."}, status_code=400)

    fmt = (report_format if isinstance(report_format, str) else "sbi").strip().lower()
    if fmt not in ("sbi", "lic"):
        fmt = "sbi"
    p_mode = _normalize_portal_mode(portal_mode)

    safe_name = f"{uuid.uuid4().hex}_{os.path.basename(file.filename)}"
    save_path = os.path.join(UPLOAD_DIR, safe_name)
    with open(save_path, "wb") as f:
        shutil.copyfileobj(file.file, f)

    _save_active_case("upload", save_path, fmt)
    out = await asyncio.to_thread(
        start_autopilot_job,
        case_key="upload",
        pdf_path=save_path,
        report_format=fmt,
        force_recheck=(str(force_recheck).strip() == "1"),
        portal_mode=p_mode,
    )
    out.update({"case_key": "upload", "pdf_path": save_path, "report_format": fmt, "filename": os.path.basename(file.filename)})
    return JSONResponse(_attach_autopilot_case_payload(out))


@app.post("/api/autopilot-start")
async def autopilot_start(request: Request):
    """Launch 1-Click Sequential Watch-Mode Autopilot on the active/selected agreement."""
    body = await request.json()
    active = _load_active_case_meta()
    case_key = (body.get("case_key") or active.get("case_key") or "demo_primary").strip()
    pdf_path = body.get("pdf_path") if "pdf_path" in body else active.get("pdf_path")
    fmt = (body.get("report_format") or active.get("report_format") or "sbi").strip().lower()
    if fmt not in ("sbi", "lic"):
        fmt = "sbi"

    resolved_pdf: Optional[str] = _resolve_project_file(pdf_path)
    if not resolved_pdf and case_key and os.path.exists(_ACTIVE_CASE_FILE):
        resolved_pdf = _preset_pdf_path(case_key)

    resolved_files: Optional[List[str]] = None
    if isinstance(body.get("file_paths"), list):
        resolved_files = []
        for fp in body["file_paths"]:
            res_fp = _resolve_project_file(fp)
            if res_fp:
                resolved_files.append(res_fp)
        if not resolved_files:
            resolved_files = None

    force_recheck = bool(body.get("force_recheck", False))
    p_mode = _normalize_portal_mode(body.get("portal_mode"))
    out = await asyncio.to_thread(
        start_autopilot_job,
        case_key=case_key,
        pdf_path=resolved_pdf,
        report_format=fmt,
        force_recheck=force_recheck,
        portal_mode=p_mode,
        file_paths=resolved_files,
    )
    out.update({"case_key": case_key, "pdf_path": resolved_pdf, "report_format": fmt})
    return JSONResponse(_attach_autopilot_case_payload(out))


@app.get("/api/autopilot-status/{token}")
async def autopilot_status(token: str):
    """Return live progress %, completed steps, queue & CAPTCHA side-alert status."""
    return JSONResponse(get_autopilot_status(token))


@app.post("/api/autopilot-control")
async def autopilot_control(request: Request):
    """Allow UI side alert popup to skip/advance or stop an active Watch-Mode Chrome run."""
    body = await request.json()
    token = (body.get("token") or "").strip()
    action = (body.get("action") or "").strip().lower()
    return JSONResponse(control_autopilot(token, action))


@app.post("/api/browser-open-prefilled")
async def browser_open_prefilled(request: Request):
    """Open a real visible Chromium window pre-filled up to the CAPTCHA box for user completion."""
    try:
        body = await request.json()
        portal_kind = (body.get("portal_kind") or "igr").strip().lower()
        search_params = dict(body.get("search_params") or {})
        if body.get("search_year"):
            search_params["search_year"] = str(body["search_year"]).strip()
        if portal_kind in ("igr", "igr_doc"):
            search_params.setdefault("use_visible_ocr_bridge", True)
        out = await asyncio.to_thread(launch_prefilled_portal_window, portal_kind, search_params)
        return JSONResponse(out)
    except Exception as exc:
        return JSONResponse({"launched": False, "error": str(exc), "message": f"Browser launch failed: {exc}"}, status_code=200)


@app.post("/api/igr-integrated-start")
async def igr_integrated_start(request: Request):
    """Launch the integrated IGR_VISIBLE_OCR-backed visible Chromium workflow from the main dashboard."""
    try:
        from core.igr_visible_bridge import map_search_params_to_igr_fields, resolve_or_create_igr_case_paths

        body = await request.json()
        mode = (body.get("mode") or body.get("portal_kind") or "igr").strip().lower()
        portal_kind = "igr_property" if mode in ("property", "igr_property") else "igr"
        search_params = dict(body.get("search_params") or {})
        if body.get("search_year"):
            search_params["search_year"] = str(body["search_year"]).strip()
        search_params["use_visible_ocr_bridge"] = (portal_kind == "igr")

        case_paths = resolve_or_create_igr_case_paths(search_params)
        search_params["case_folder"] = case_paths["case_dir"]
        mapped = map_search_params_to_igr_fields(search_params)

        out = await asyncio.to_thread(launch_prefilled_portal_window, portal_kind, search_params)
        out["case_folder"] = case_paths["case_dir"]
        out["mapped_params"] = mapped
        return JSONResponse(out)
    except Exception as exc:
        return JSONResponse(
            {"launched": False, "error": str(exc), "message": f"Integrated IGR launch error: {exc}"},
            status_code=200,
        )


@app.get("/api/igr-session-status/{token}")
async def igr_session_status(token: str):
    """Poll live post-CAPTCHA IGR extraction status for an active Chrome session."""
    st = get_portal_session_status(token)
    shots = st.get("proof_screenshots") or []
    enriched = []
    for sh in shots:
        item = dict(sh)
        sp = str(item.get("path") or "")
        if sp:
            item["url"] = f"/api/proof-image?path={quote(sp)}"
        enriched.append(item)
    if enriched:
        st["proof_screenshots"] = enriched
    return JSONResponse(st)

@app.post("/api/igr-autostart")
async def igr_autostart(request: Request):
    """Zero-touch IGR: launches IGR_VISIBLE_OCR in a background thread."""
    try:
        if is_vercel_or_serverless():
            return JSONResponse({
                "started": False,
                "serverless": True,
                "error": "Interactive IGR Chromium automation requires the local desktop workbench or a dedicated Playwright worker.",
            }, status_code=200)
        from core.igr_visible_bridge import run_igr_visible_for_case
        body = await request.json()
        case_key = os.path.basename(str(body.get("case_key") or "").strip())
        sp = dict(body.get("search_params") or {})
        year = str(body.get("year") or sp.get("search_year") or "2024")
        doc_no = str(body.get("doc_no") or sp.get("doc_no") or "")
        if not case_key:
            return JSONResponse({"started": False, "error": "case_key required"}, status_code=400)
        status_file = os.path.join(OUTPUT_DIR, case_key, "igr_status.json")
        if os.path.exists(status_file):
            try:
                os.remove(status_file)
            except Exception:
                pass

        def _worker():
            run_igr_visible_for_case(case_key, sp, year, doc_no, status_file)

        threading.Thread(target=_worker, daemon=True).start()
        return JSONResponse({"started": True, "case_key": case_key, "status_file": status_file})
    except Exception as exc:
        return JSONResponse({"started": False, "error": str(exc)}, status_code=200)


@app.get("/api/igr-auto-status/{case_key}")
async def igr_auto_status(case_key: str):
    """Poll status of the zero-touch IGR thread."""
    safe_key = os.path.basename(case_key or "")
    sf = os.path.join(OUTPUT_DIR, safe_key, "igr_status.json")
    if not os.path.exists(sf):
        return JSONResponse({"stage": "idle", "done": False, "success": False})
    try:
        with open(sf, "r", encoding="utf-8") as f:
            return JSONResponse(json.load(f))
    except Exception as e:
        return JSONResponse({"stage": "error", "detail": str(e), "done": True, "success": False})


@app.post("/api/apply-igr-session")
async def apply_igr_session(request: Request):
    """Persist auto-extracted post-CAPTCHA IGR findings into verified_portals.json and rebuild reports."""
    try:
        payload = await request.json()
        token = (payload.get("token") or "").strip()
        state = get_portal_session_status(token)
        if state.get("stage") != "extracted":
            return JSONResponse({"success": False, "error": "IGR results not extracted yet.", "state": state}, status_code=400)

        comp = state.get("comparison") or {}
        extracted = state.get("extracted") or {}
        doc_key = (payload.get("doc_key") or "").strip()
        check_name = (payload.get("check_name") or "IGR Maharashtra Index II & Encumbrance Search (13 Yrs)").strip()
        evidence_url = payload.get("evidence_url") or state.get("url") or "https://freesearchigrservice.maharashtra.gov.in/"
        status = (comp.get("verdict") or "VERIFIED").upper()
        summary = comp.get("summary") or f"Extracted {comp.get('total_rows', 0)} IGR rows."

        if not doc_key:
            return JSONResponse({"success": False, "error": "doc_key is required"}, status_code=400)

        proof_shots = state.get("proof_screenshots") or []
        idx2_shots = list(extracted.get("index2_screenshots") or [])
        main_shot = next(
            (s.get("path") for s in proof_shots if "Results" in (s.get("label") or "")),
            proof_shots[-1].get("path") if proof_shots else None,
        )
        case_folder = state.get("case_folder") or ""

        save_manual_portal_override(
            doc_key=doc_key,
            check_name=check_name,
            status=status,
            details=summary,
            source="freesearchigrservice.maharashtra.gov.in (Live Post-CAPTCHA Auto-Extracted)",
            evidence_url=evidence_url,
            extra_data={
                "igr_rows": (extracted.get("rows") or [])[:25],
                "index2_records": (extracted.get("index2_records") or [])[:10],
                "log_files": state.get("log_files"),
                "smart_filter": comp.get("smart_filter") or state.get("smart_filter"),
                **({"screenshot_path": main_shot} if main_shot else {}),
                **({"index2_screenshots": idx2_shots} if idx2_shots else {}),
                **({"case_folder": case_folder} if case_folder else {}),
            },
        )

        active = _load_active_case_meta()
        case_key = payload.get("case_key") or active.get("case_key")
        pdf_path = payload.get("pdf_path") if "pdf_path" in payload else active.get("pdf_path")
        fmt = (payload.get("report_format") or active.get("report_format") or "sbi").strip().lower()
        data, meta, out_filename, res_doc_key, rera_no, rera_id = _build_case_payload(
            case_key=case_key,
            pdf_path=pdf_path,
            report_format=fmt,
            live_api=True,
            allow_external_pdf=bool(pdf_path and os.path.isfile(str(pdf_path))),
        )
        if case_folder and os.path.isdir(case_folder):
            src_docx = os.path.join(OUTPUT_DIR, out_filename)
            if os.path.isfile(src_docx):
                try:
                    shutil.copy2(src_docx, os.path.join(case_folder, out_filename))
                except Exception:
                    pass
        return JSONResponse(_case_json_payload(
            data, meta, out_filename, res_doc_key, rera_no, rera_id,
            {
                "igr_extracted": extracted,
                "igr_comparison": comp,
                "log_files": state.get("log_files"),
                "smart_filter": comp.get("smart_filter") or state.get("smart_filter"),
                "proof_screenshots": proof_shots,
                "case_folder": case_folder or getattr(data, "case_folder", ""),
            },
        ))
    except Exception as exc:
        return JSONResponse({"success": False, "error": str(exc)}, status_code=200)


@app.post("/api/open-system-browser")
async def open_system_browser(request: Request):
    """Open any official Maharashtra portal URL directly in the user's default Windows Chrome/Edge browser."""
    body = await request.json()
    url = (body.get("url") or "").strip()
    out = open_url_in_system_browser(url)
    return JSONResponse(out)


@app.post("/api/launch-igr-script")
async def launch_igr_script(request: Request):
    """Launch standalone RUN_IGR_SEARCH_NOW.py inside a visible Windows terminal window for active case."""
    body = await request.json()
    active = _load_active_case_meta()
    case_key = (body.get("case_key") or active.get("case_key") or "demo_primary").strip()
    pdf_path = body.get("pdf_path") if "pdf_path" in body else active.get("pdf_path")
    mode = (body.get("mode") or "doc").strip().lower()
    out = launch_igr_console_script(case_key=case_key, pdf_path=pdf_path, mode=mode)
    return JSONResponse(out)


@app.get("/api/igr-demo")
async def igr_demo():
    filter_engine = IGRSmartFilter(
        target_flat="101", target_floor="1st", target_building="Demo Residency",
        target_plot="99", target_sector="99",
        target_parties=["Rajesh Kumar Demo", "Priya Rajesh Demo", "Demo Builders LLP"]
    )
    mock_raw_batch = [
        {"year": 2026, "doc_no": "PNL3-00001-2026", "doc_type": "Agreement for Sale (करारनामा)", "property_description": "Flat No. 101, 1st Floor, Demo Residency, Plot No. 99, Sector-99, New Panvel East", "parties": ["M/s. DEMO BUILDERS LLP", "Rajesh Kumar Demo", "Priya Rajesh Demo"], "consideration": "Rs. 80,00,000/-"},
        {"year": 2025, "doc_no": "PNL3-00012-2025", "doc_type": "Notice of Intimation (NOI)", "property_description": "Building Demo Residency, Plot 99, Sector 99, New Panvel - Project Finance Charge", "parties": ["M/s. DEMO BUILDERS LLP", "Sample Bank Ltd"], "consideration": "Charge Rs. 15,00,00,000/-"},
        {"year": 2024, "doc_no": "PNL3-00020-2024", "doc_type": "Deemed Conveyance", "property_description": "Land & Building Demo Residency, Plot 99, Sector 99, New Panvel", "parties": ["M/s. DEMO BUILDERS LLP", "Demo Residency Co-op Housing Society Ltd"], "consideration": "Transfer"},
        {"year": 2026, "doc_no": "PNL3-00030-2026", "doc_type": "Agreement for Sale", "property_description": "Flat No. 102, 1st Floor, Demo Residency, Plot 99, Sector 99", "parties": ["Demo Builders LLP", "Sample Buyer A"], "consideration": "Rs. 45,00,000/-"},
        {"year": 2026, "doc_no": "PNL3-00040-2026", "doc_type": "Agreement for Sale", "property_description": "Flat No. 204, 2nd Floor, Demo Residency, Plot 99, Sector 99", "parties": ["Demo Builders LLP", "Sample Buyer B"], "consideration": "Rs. 48,00,000/-"},
    ]
    for i in range(1, 991):
        mock_raw_batch.append({"year": 2020 + (i % 6), "doc_no": f"PNL3-{20000+i}-202{i%6}", "doc_type": "Agreement for Sale", "property_description": f"Flat No. {1000+i}, Plot 99, Sector 99, New Panvel", "parties": ["Other Developer", f"Random Buyer {i}"], "consideration": "Rs. 50,00,000/-"})

    return filter_engine.filter_and_rank(mock_raw_batch)


@app.post("/api/update-portal-check")
async def update_portal_check(request: Request):
    """Save a human-CAPTCHA portal verification result and regenerate the active case DOCX + HTML report."""
    payload = await request.json()
    doc_key = (payload.get("doc_key") or "").strip()
    check_name = (payload.get("check_name") or "").strip()
    status = (payload.get("status") or "VERIFIED").strip().upper()
    details = (payload.get("details") or "").strip()
    evidence_url = payload.get("evidence_url")
    if not doc_key or not check_name or not details:
        return JSONResponse({"success": False, "error": "doc_key, check_name, and details are required."}, status_code=400)

    save_manual_portal_override(
        doc_key=doc_key,
        check_name=check_name,
        status=status,
        details=details,
        source=f"{evidence_url or 'Official Portal'} (Human-CAPTCHA Cleared)",
        evidence_url=evidence_url,
    )

    active = _load_active_case_meta()
    case_key = payload.get("case_key") or ("demo_primary" if doc_key == "P52000000001" and not payload.get("pdf_path") else active.get("case_key"))
    pdf_path = payload.get("pdf_path") if "pdf_path" in payload else (None if case_key == "demo_primary" and doc_key == "P52000000001" else active.get("pdf_path"))
    fmt = (payload.get("report_format") or active.get("report_format") or "sbi").strip().lower()

    data, meta, out_filename, res_doc_key, rera_no, rera_id = _build_case_payload(
        case_key=case_key, pdf_path=pdf_path, report_format=fmt, live_api=True
    )
    if case_key == "demo_primary":
        generate_title_report_docx(data, _default_docx)
    resp_data = _case_json_payload(data, meta, out_filename, res_doc_key, rera_no, rera_id)
    resp_data["filename"] = out_filename
    return JSONResponse(resp_data)


@app.get("/api/verify-demo")
async def verify_demo():
    """Run live free-API + forensic verification for the synthetic demo agreement and regenerate reports."""
    data = build_demo_primary_data()
    checks = run_full_verification(data, live_api=True)
    fname = "Verification_Report_Demo_Case_Flat_101.docx"
    path = os.path.join(OUTPUT_DIR, fname)
    generate_title_report_docx(data, path)
    generate_title_report_docx(data, _default_docx)
    return {
        "overall_verdict": data.overall_verdict,
        "checks": [c.model_dump() for c in checks],
        "audit_findings": [f.model_dump() for f in data.audit_findings],
        "missing_documents": data.missing_documents,
        "filename": fname,
        "download_url": f"/download-report?filename={fname}",
    }


@app.get("/api/generate-demo-secondary")
async def generate_demo_secondary():
    """Pre-generate synthetic secondary demo report on demand."""
    data = build_demo_secondary_data()
    fname = "TIR_Demo_Secondary_202.docx"
    path = os.path.join(OUTPUT_DIR, fname)
    generate_title_report_docx(data, path)
    return {"url": f"/download-report?filename={fname}", "filename": fname}


@app.get("/", response_class=HTMLResponse)
async def home():
    active = _load_active_case_meta()
    init_key = active.get("case_key") or "demo_primary"
    init_pdf = active.get("pdf_path")
    init_fmt = active.get("report_format") or "sbi"
    init_files = [fp for fp in (active.get("file_paths") or []) if fp and os.path.isfile(fp)] if init_key == "upload" else None
    if init_files and len(init_files) <= 1:
        init_files = None

    sig = _home_cache_signature(init_key, init_pdf, init_fmt, init_files)
    init_payload = _read_home_payload_cache(sig)
    if init_payload is None:
        data, meta, out_filename, doc_key, rera_no, rera_id = _build_case_payload(
            case_key=init_key,
            pdf_path=init_pdf,
            report_format=init_fmt,
            live_api=False,
            file_paths=init_files,
            allow_cold_pdf_fallback=os.path.exists(_ACTIVE_CASE_FILE),
        )
        init_payload = _case_json_payload(data, meta, out_filename, doc_key, rera_no, rera_id)
        _write_home_payload_cache(sig, init_payload)
    workspace_data = _scan_project_workspace()
    init_json = json.dumps(init_payload, ensure_ascii=False).replace("</", "<\\/")
    workspace_json = json.dumps(workspace_data, ensure_ascii=False).replace("</", "<\\/")
    portals = get_portal_directories()
    portals_json = json.dumps(portals, ensure_ascii=False).replace("</", "<\\/")

    sbi_selected = "selected" if init_fmt == "sbi" else ""
    lic_selected = "selected" if init_fmt == "lic" else ""
    base_dir_esc = BASE_DIR.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <meta name="mahatitle-build" content="{_MAHATITLE_BUILD}">
  <meta name="mahatitle-desktop-isolated" content="{str(bool(init_payload.get('desktop_isolated'))).lower()}">
  <title>MahaTitle AI — SBI Legal TIR &amp; Project Manager</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css" rel="stylesheet">
  <style>
    :root {{
      --bg: #050A14;
      --surface: #0B1324;
      --surface-alt: #101A30;
      --border: rgba(56, 189, 248, 0.16);
      --text: #F1F5F9;
      --muted: #94A3B8;
      --indigo: #38BDF8;
      --indigo-dark: #070D19;
      --amber: #F59E0B;
      --emerald: #10B981;
    }}
    *, *::before, *::after {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      font-family: 'Segoe UI', system-ui, -apple-system, Roboto, sans-serif;
      background-color: var(--bg);
      background-image:
        radial-gradient(circle at 12% 0%, rgba(56, 189, 248, 0.10), transparent 40%),
        radial-gradient(circle at 90% 8%, rgba(16, 185, 129, 0.08), transparent 36%),
        linear-gradient(rgba(56, 189, 248, 0.03) 1px, transparent 1px),
        linear-gradient(90deg, rgba(56, 189, 248, 0.03) 1px, transparent 1px);
      background-size: 100% 100%, 100% 100%, 34px 34px, 34px 34px;
      color: var(--text);
      line-height: 1.45;
    }}

    @keyframes maha-radar-spin {{
      from {{ transform: rotate(0deg); }}
      to {{ transform: rotate(360deg); }}
    }}
    @keyframes maha-pulse-core {{
      0%, 100% {{ transform: scale(1); opacity: 0.95; box-shadow: 0 0 0 0 rgba(34, 211, 238, 0.55); }}
      50% {{ transform: scale(1.08); opacity: 1; box-shadow: 0 0 0 6px rgba(34, 211, 238, 0); }}
    }}
    @keyframes maha-scan-sweep {{
      0% {{ transform: translateX(-100%); }}
      100% {{ transform: translateX(220%); }}
    }}
    @keyframes maha-bar-plasma {{
      0% {{ background-position: 0% 50%; }}
      100% {{ background-position: 200% 50%; }}
    }}

    .bot-orb {{
      position: relative;
      width: 38px;
      height: 38px;
      border-radius: 999px;
      display: flex;
      align-items: center;
      justify-content: center;
      background: radial-gradient(circle, rgba(14, 165, 233, 0.25), rgba(6, 11, 22, 0.95));
      border: 1px solid rgba(56, 189, 248, 0.45);
      box-shadow: 0 0 18px rgba(56, 189, 248, 0.25);
      color: #38BDF8;
    }}
    .bot-orb::before {{
      content: '';
      position: absolute;
      inset: -4px;
      border-radius: 999px;
      border: 1.5px solid transparent;
      border-top-color: #22D3EE;
      border-right-color: rgba(16, 185, 129, 0.65);
      animation: maha-radar-spin 3.2s linear infinite;
      pointer-events: none;
    }}
    .bot-dot {{
      width: 8px;
      height: 8px;
      border-radius: 999px;
      background: #22D3EE;
      animation: maha-pulse-core 1.8s ease-in-out infinite;
    }}
    .bot-scan-card {{
      position: relative;
      overflow: hidden;
    }}
    .bot-scan-card::after {{
      content: '';
      position: absolute;
      top: 0;
      left: 0;
      width: 42%;
      height: 2px;
      background: linear-gradient(90deg, transparent, #22D3EE, #10B981, transparent);
      animation: maha-scan-sweep 3.4s linear infinite;
      pointer-events: none;
    }}
    .bot-plasma-bar {{
      background: linear-gradient(90deg, #0EA5E9, #22D3EE, #10B981, #38BDF8);
      background-size: 200% 100%;
      animation: maha-bar-plasma 2.2s linear infinite;
      box-shadow: 0 0 12px rgba(34, 211, 238, 0.45);
    }}

    .top-bar {{
      background: rgba(6, 11, 22, 0.88);
      backdrop-filter: blur(14px);
      border-bottom: 1px solid rgba(56, 189, 248, 0.20);
      color: #fff;
      position: sticky;
      top: 0;
      z-index: 40;
      box-shadow: 0 4px 24px rgba(0, 0, 0, 0.45);
    }}
    .top-bar-inner {{ max-width:1440px; margin:0 auto; padding:10px 20px; display:flex; align-items:center; justify-content:space-between; gap:12px; flex-wrap:wrap; }}

    .shell {{ max-width:1440px; margin:0 auto; padding:16px 20px 28px; display:grid; grid-template-columns: 296px minmax(0, 1fr); gap:18px; align-items:start; }}
    .shell > main {{ min-width:0; }}
    .action-toolbar {{ display:flex; flex-wrap:wrap; align-items:center; gap:8px; width:100%; }}
    @media (max-width: 1024px) {{ .shell {{ grid-template-columns: 1fr; }} }}

    .card {{
      background: rgba(11, 19, 36, 0.86);
      backdrop-filter: blur(10px);
      border: 1px solid rgba(56, 189, 248, 0.16);
      border-radius: 14px;
      box-shadow: 0 4px 22px rgba(2, 6, 23, 0.45);
      transition: border-color .2s ease, box-shadow .2s ease;
    }}
    .sidebar-card {{ position:sticky; top:72px; max-height: calc(100vh - 88px); overflow-y:auto; padding:14px; }}
    .sidebar-card::-webkit-scrollbar {{ width:5px; }}
    .sidebar-card::-webkit-scrollbar-thumb {{ background:rgba(56,189,248,0.28); border-radius:99px; }}

    .cust-item {{
      border: 1px solid rgba(56, 189, 248, 0.14);
      border-left: 3px solid transparent;
      border-radius: 10px;
      padding: 10px 11px;
      margin-bottom: 8px;
      background: rgba(16, 26, 48, 0.72);
      cursor: pointer;
      transition: all .18s ease;
    }}
    .cust-item:hover {{ border-color: rgba(56, 189, 248, 0.42); border-left-color: #22D3EE; background: rgba(14, 116, 144, 0.18); transform: translateX(2px); }}
    .cust-item.active {{ border-color: rgba(34, 211, 238, 0.6); border-left-color: #22D3EE; background: rgba(14, 116, 144, 0.24); box-shadow: 0 0 16px rgba(34, 211, 238, 0.14); }}

    .kpi-grid {{ display:grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap:12px; }}
    @media (max-width: 768px) {{ .kpi-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }} }}
    .kpi-card {{
      background: rgba(11, 19, 36, 0.88);
      border: 1px solid rgba(56, 189, 248, 0.16);
      border-top: 2px solid #38BDF8;
      border-radius: 12px;
      padding: 11px 13px;
      box-shadow: 0 4px 16px rgba(2, 6, 23, 0.35);
      transition: transform .18s ease, border-color .18s ease;
    }}
    .kpi-card:hover {{ transform: translateY(-1px); border-color: rgba(56, 189, 248, 0.40); }}

    .tabs-bar {{
      display: inline-flex;
      gap: 4px;
      flex-wrap: wrap;
      background: rgba(11, 19, 36, 0.9);
      border: 1px solid rgba(56, 189, 248, 0.18);
      padding: 4px;
      border-radius: 11px;
    }}
    .tab-btn {{ padding:8px 14px; border:none; background:transparent; cursor:pointer; font-size:12px; font-weight:600; color:#94A3B8; border-radius:8px; transition: all .18s; letter-spacing:0.01em; }}
    .tab-btn:hover {{ color:#E2E8F0; background:rgba(56, 189, 248, 0.10); }}
    .tab-btn.active {{ color:#06121E; background: linear-gradient(90deg, #38BDF8, #22D3EE); font-weight:700; box-shadow:0 0 14px rgba(34, 211, 238, 0.32); }}
    .tab-panel {{ display:none; }}
    .tab-panel.active {{ display:block; }}

    .filter-pills {{ display:flex; gap:6px; flex-wrap:wrap; }}
    .filter-pill {{ border:1px solid rgba(56, 189, 248, 0.24); background:rgba(16, 26, 48, 0.8); color:#CBD5E1; padding:4px 11px; border-radius:999px; font-size:11px; font-weight:600; cursor:pointer; transition: all .15s; }}
    .filter-pill:hover {{ border-color:#38BDF8; color:#fff; background:rgba(56, 189, 248, 0.16); }}
    .filter-pill.active {{ background:rgba(56, 189, 248, 0.22); color:#7DD3FC; border-color:#38BDF8; box-shadow:0 0 10px rgba(56, 189, 248, 0.2); }}

    .checks-grid {{ display:grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap:12px; }}
    @media (max-width: 900px) {{ .checks-grid {{ grid-template-columns: 1fr; }} }}
    .parsed-grid {{ display:grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap:10px; }}
    @media (max-width: 900px) {{ .parsed-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }} }}

    .badge-clean  {{ background:rgba(16, 185, 129, 0.16); color:#34D399; border:1px solid rgba(52, 211, 153, 0.35); padding:2px 8px; border-radius:999px; font-size:10px; font-weight:700; }}
    .badge-warn   {{ background:rgba(245, 158, 11, 0.16); color:#FCD34D; border:1px solid rgba(251, 191, 36, 0.35); padding:2px 8px; border-radius:999px; font-size:10px; font-weight:700; }}
    .badge-info   {{ background:rgba(56, 189, 248, 0.16); color:#7DD3FC; border:1px solid rgba(56, 189, 248, 0.35); padding:2px 8px; border-radius:999px; font-size:10px; font-weight:700; }}
    .badge-danger {{ background:rgba(244, 63, 94, 0.18); color:#FDA4AF; border:1px solid rgba(251, 113, 133, 0.38); padding:2px 8px; border-radius:999px; font-size:10px; font-weight:700; }}

    .btn {{ display:inline-flex; align-items:center; justify-content:center; gap:6px; border:none; border-radius:9px; padding:7px 12px; font-size:12px; font-weight:600; cursor:pointer; text-decoration:none; white-space:nowrap; transition: all .18s ease; }}
    .btn:hover {{ transform: translateY(-1px); }}
    .btn-primary {{ background: linear-gradient(90deg, #0284C7, #2563EB); color:#fff; box-shadow:0 2px 12px rgba(14, 165, 233, 0.25); }} .btn-primary:hover {{ box-shadow:0 4px 18px rgba(56, 189, 248, 0.38); }}
    .btn-sky {{ background:rgba(14, 165, 233, 0.22); color:#7DD3FC; border:1px solid rgba(56, 189, 248, 0.42); }} .btn-sky:hover {{ background:rgba(14, 165, 233, 0.34); color:#fff; }}
    .btn-amber {{ background: linear-gradient(90deg, #F59E0B, #FBBF24); color:#090D16; font-weight:700; box-shadow:0 2px 12px rgba(245, 158, 11, 0.24); }} .btn-amber:hover {{ box-shadow:0 4px 18px rgba(251, 191, 36, 0.40); }}
    .btn-green {{ background: linear-gradient(90deg, #059669, #10B981); color:#fff; box-shadow:0 2px 12px rgba(16, 185, 129, 0.25); }} .btn-green:hover {{ box-shadow:0 4px 18px rgba(52, 211, 153, 0.38); }}
    .btn-dark {{ background:#1E293B; color:#E2E8F0; border:1px solid rgba(148,163,184,0.28); }} .btn-dark:hover {{ background:#334155; }}
    .btn-light {{ background:rgba(30, 41, 59, 0.72); color:#E2E8F0; border:1px solid rgba(148, 163, 184, 0.25); }} .btn-light:hover {{ background:rgba(51, 65, 85, 0.85); border-color:rgba(56, 189, 248, 0.45); }}
    .hidden {{ display:none !important; }}

    #drop-zone {{
      position: relative;
      overflow: hidden;
      border: 1.5px dashed rgba(56, 189, 248, 0.45);
      border-radius: 12px;
      padding: 14px 10px;
      text-align: center;
      cursor: pointer;
      background: radial-gradient(circle at 50% 20%, rgba(14, 165, 233, 0.14), rgba(11, 19, 36, 0.85));
      transition: all .22s ease;
    }}
    #drop-zone:hover, #drop-zone.drag-over {{
      border-color: #22D3EE;
      background: radial-gradient(circle at 50% 20%, rgba(34, 211, 238, 0.24), rgba(14, 116, 144, 0.25));
      box-shadow: 0 0 22px rgba(34, 211, 238, 0.20);
    }}

    /* Crisp dark-cockpit adaptation for dynamically rendered cards, preserving crisp Light Mode for #tab-report & .sbi-paper */
    .shell .bg-white:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *) {{ background-color: rgba(15, 23, 42, 0.84) !important; }}
    .shell .bg-slate-50:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *) {{ background-color: rgba(15, 23, 42, 0.65) !important; }}
    .shell .border-slate-200:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *),
    .shell .border-slate-300:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *) {{ border-color: rgba(56, 189, 248, 0.18) !important; }}
    .shell .border-slate-100:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *) {{ border-color: rgba(56, 189, 248, 0.12) !important; }}
    .shell .text-slate-900:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *),
    .shell .text-slate-800:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *) {{ color: #F1F5F9 !important; }}
    .shell .text-slate-700:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *) {{ color: #CBD5E1 !important; }}
    .shell .text-slate-600:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *),
    .shell .text-slate-500:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *),
    .shell .text-slate-400:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *) {{ color: #94A3B8 !important; }}
    .shell .text-indigo-950:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *),
    .shell .text-indigo-800:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *),
    .shell .text-indigo-700:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *) {{ color: #38BDF8 !important; }}
    .shell .text-emerald-700:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *),
    .shell .text-emerald-800:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *) {{ color: #34D399 !important; }}
    .shell .bg-emerald-50:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *),
    .shell .bg-emerald-100:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *) {{ background-color: rgba(16, 185, 129, 0.14) !important; border-color: rgba(52, 211, 153, 0.32) !important; color: #34D399 !important; }}
    .shell .bg-amber-50:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *),
    .shell .bg-amber-100:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *) {{ background-color: rgba(245, 158, 11, 0.14) !important; border-color: rgba(251, 191, 36, 0.32) !important; color: #FCD34D !important; }}
    .shell .bg-sky-50:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *),
    .shell .bg-blue-50:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *) {{ background-color: rgba(14, 165, 233, 0.14) !important; border-color: rgba(56, 189, 248, 0.32) !important; color: #7DD3FC !important; }}
    .shell .bg-rose-50:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *) {{ background-color: rgba(244, 63, 94, 0.14) !important; border-color: rgba(251, 113, 133, 0.34) !important; color: #FDA4AF !important; }}
    .shell .bg-indigo-50:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *),
    .shell .bg-indigo-100:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *),
    .shell .bg-purple-50:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *) {{ background-color: rgba(99, 102, 241, 0.16) !important; border-color: rgba(129, 140, 248, 0.34) !important; color: #A5B4FC !important; }}
    .shell .text-blue-900:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *),
    .shell .text-emerald-900:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *),
    .shell .text-amber-900:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *),
    .shell .text-amber-950:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *),
    .shell .text-purple-900:not(.sbi-paper):not(.sbi-paper *):not(#tab-report):not(#tab-report *) {{ color: #F8FAFC !important; }}
    .shell input:not([type="checkbox"]):not([type="radio"]):not(.sbi-paper *):not(#tab-report *),
    .shell select:not(.sbi-paper *):not(#tab-report *) {{
      background-color: #070D19 !important;
      color: #E2E8F0 !important;
      border-color: rgba(56, 189, 248, 0.28) !important;
    }}
    /* Clean Light Mode Final Report Preview */
    #tab-report .card {{
      background: #FFFFFF !important;
      border: 1px solid #CBD5E1 !important;
      color: #0F172A !important;
      box-shadow: 0 8px 30px rgba(2, 6, 23, 0.32) !important;
    }}
    #tab-report .text-slate-900 {{ color: #0F172A !important; }}
    #tab-report .bg-amber-100 {{ background: #FEF3C7 !important; color: #78350F !important; border: 1px solid #F59E0B !important; }}
    #sbi-report-viewer {{
      background: #E2E8F0 !important;
      border: 1px solid #CBD5E1 !important;
      color: #000000 !important;
      padding: 18px !important;
      border-radius: 12px !important;
      overflow-x: auto !important;
    }}
    .sbi-paper {{
      background-color: #FFFFFF !important;
      color: #000000 !important;
      border: 1px solid #CBD5E1 !important;
      box-shadow: 0 6px 24px rgba(15, 23, 42, 0.14) !important;
      padding: 28px 34px !important;
      margin: 0 auto !important;
    }}
    .sbi-paper * {{ color: #000000 !important; }}
    .sbi-paper table {{ width: 100%; border-collapse: collapse; margin-top: 8px; margin-bottom: 10px; }}
    .sbi-paper table, .sbi-paper th, .sbi-paper td {{ border: 1px solid #1E293B !important; }}
    .sbi-paper th, .sbi-paper td {{ padding: 6px 8px; vertical-align: top; }}
    .sbi-paper thead tr, .sbi-paper .bg-slate-50, .sbi-paper .bg-slate-100 {{ background-color: #F1F5F9 !important; }}
    .sbi-paper .flex {{ display: flex; justify-content: space-between; align-items: flex-start; gap: 16px; }}
    .sbi-paper .w-1\\/2 {{ width: 50%; }}
    .sbi-paper .text-right {{ text-align: right; }}
    .sbi-paper .text-center {{ text-align: center; }}
    .sbi-paper .text-justify {{ text-align: justify; }}
    .sbi-paper .font-bold {{ font-weight: 700; }}
    .sbi-paper .underline {{ text-decoration: underline; }}
    .sbi-paper hr {{ border: none; border-top: 2px dashed #CBD5E1; margin: 24px 0; }}

    /* Offline-resilient utility & modal layout fallback (works even if Tailwind CDN is offline/blocked) */
    .flex {{ display: flex; }}
    .inline-flex {{ display: inline-flex; }}
    .grid {{ display: grid; }}
    .grid-cols-1 {{ grid-template-columns: minmax(0, 1fr); }}
    .grid-cols-2 {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
    .md\\:grid-cols-2 {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
    .md\\:grid-cols-4 {{ grid-template-columns: repeat(4, minmax(0, 1fr)); }}
    @media (max-width: 768px) {{ .md\\:grid-cols-2, .md\\:grid-cols-4 {{ grid-template-columns: minmax(0, 1fr); }} }}
    .flex-wrap {{ flex-wrap: wrap; }}
    .flex-1 {{ flex: 1 1 0%; }}
    .shrink-0 {{ flex-shrink: 0; }}
    .items-center {{ align-items: center; }}
    .items-start {{ align-items: flex-start; }}
    .justify-between {{ justify-content: space-between; }}
    .justify-center {{ justify-content: center; }}
    .justify-end {{ justify-content: flex-end; }}
    .gap-1 {{ gap: 4px; }}
    .gap-1\\.5 {{ gap: 6px; }}
    .gap-2 {{ gap: 8px; }}
    .gap-2\\.5 {{ gap: 10px; }}
    .gap-3 {{ gap: 12px; }}
    .gap-4 {{ gap: 16px; }}
    .w-full {{ width: 100%; }}
    .min-w-0 {{ min-width: 0; }}
    .truncate {{ overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }}
    .space-y-1 > * + * {{ margin-top: 4px; }}
    .space-y-1\\.5 > * + * {{ margin-top: 6px; }}
    .space-y-2 > * + * {{ margin-top: 8px; }}
    .space-y-3 > * + * {{ margin-top: 12px; }}
    .space-y-4 > * + * {{ margin-top: 16px; }}
    .p-2 {{ padding: 8px; }}
    .p-2\\.5 {{ padding: 10px; }}
    .p-3 {{ padding: 12px; }}
    .p-4 {{ padding: 16px; }}
    .p-5 {{ padding: 20px; }}
    .px-2 {{ padding-left: 8px; padding-right: 8px; }}
    .px-3 {{ padding-left: 12px; padding-right: 12px; }}
    .py-1 {{ padding-top: 4px; padding-bottom: 4px; }}
    .py-1\\.5 {{ padding-top: 6px; padding-bottom: 6px; }}
    .py-2 {{ padding-top: 8px; padding-bottom: 8px; }}
    .rounded {{ border-radius: 6px; }}
    .rounded-lg {{ border-radius: 8px; }}
    .rounded-xl {{ border-radius: 12px; }}
    .rounded-2xl {{ border-radius: 16px; }}
    .rounded-full {{ border-radius: 9999px; }}
    .text-xs {{ font-size: 12px; }}
    .text-sm {{ font-size: 14px; }}
    .font-bold {{ font-weight: 700; }}
    .font-semibold {{ font-weight: 600; }}
    .text-white {{ color: #FFFFFF; }}
    .text-emerald-400 {{ color: #34D399; }}
    .text-rose-400 {{ color: #FB7185; }}
    .text-sky-300 {{ color: #7DD3FC; }}
    .text-slate-200 {{ color: #E2E8F0; }}
    .text-slate-300 {{ color: #CBD5E1; }}
    .text-slate-400 {{ color: #94A3B8; }}
    .mt-1 {{ margin-top: 4px; }}
    .mt-1\\.5 {{ margin-top: 6px; }}
    .mt-2 {{ margin-top: 8px; }}
    .mb-1 {{ margin-bottom: 4px; }}
    .mb-1\\.5 {{ margin-bottom: 6px; }}
    .mb-2 {{ margin-bottom: 8px; }}
    .pb-3 {{ padding-bottom: 12px; }}
    .pt-1 {{ padding-top: 4px; }}
    .pt-2 {{ padding-top: 8px; }}
    .max-h-48 {{ max-height: 192px; overflow-y: auto; }}
    .max-h-60 {{ max-height: 240px; overflow-y: auto; }}
    .max-h-80 {{ max-height: 320px; overflow-y: auto; }}

    #ai-settings-modal {{
      position: fixed !important;
      inset: 0 !important;
      z-index: 9999 !important;
      display: flex !important;
      align-items: center !important;
      justify-content: center !important;
      padding: 16px !important;
      background: rgba(2, 6, 23, 0.80) !important;
      backdrop-filter: blur(6px);
    }}
    #ai-settings-modal.hidden {{ display: none !important; }}
    #ai-settings-modal .ai-modal-card {{
      width: 100%;
      max-width: 560px;
      max-height: 92vh;
      overflow-y: auto;
      background: #020617 !important;
      color: #F1F5F9 !important;
      border: 1px solid rgba(56, 189, 248, 0.45) !important;
      border-radius: 16px;
      padding: 20px;
      box-shadow: 0 0 36px rgba(56, 189, 248, 0.25);
    }}
    #ai-settings-modal .ai-modal-panel {{
      background: #0F172A !important;
      border: 1px solid rgba(56, 189, 248, 0.25) !important;
      border-radius: 12px;
      padding: 12px;
    }}
    #ai-settings-modal input:not([type="checkbox"]),
    #ai-settings-modal select {{
      width: 100%;
      background: #020617 !important;
      color: #F8FAFC !important;
      border: 1px solid #334155 !important;
      border-radius: 8px;
      padding: 7px 10px;
      font-size: 12px;
      outline: none;
    }}
    #ai-settings-modal input:not([type="checkbox"]):focus,
    #ai-settings-modal select:focus {{
      border-color: #38BDF8 !important;
      box-shadow: 0 0 0 2px rgba(56, 189, 248, 0.22);
    }}
    #ap-toast-alert {{
      position: fixed !important;
      right: 16px !important;
      bottom: 16px !important;
      z-index: 9500 !important;
      width: 315px;
      max-width: 92vw;
      background: rgba(2, 6, 23, 0.96) !important;
      color: #F1F5F9 !important;
      border: 1px solid rgba(56, 189, 248, 0.55) !important;
      border-radius: 14px;
      box-shadow: 0 12px 32px rgba(0, 0, 0, 0.55);
    }}
    #ap-toast-alert.hidden {{ display: none !important; }}

    @media print {{
      .no-print {{ display:none !important; }}
      body {{ background:#fff !important; color:#000 !important; }}
      .shell {{ display:block; padding:0; }}
      .tab-panel {{ display:none !important; }}
      #tab-report {{ display:block !important; }}
      #sbi-report-viewer {{ box-shadow:none !important; border:none !important; padding:0 !important; background:#fff !important; }}
    }}
  </style>
</head>
<body>

<header class="no-print top-bar">
  <div class="top-bar-inner">
    <div class="flex items-center gap-3">
      <div class="bot-orb">
        <i class="fa-solid fa-robot text-base"></i>
      </div>
      <div>
        <div class="flex items-center gap-2">
          <h1 class="text-base font-bold m-0 tracking-tight text-white">MahaTitle AI &mdash; Legal TIR Workbench</h1>
          <span class="hidden sm:inline-flex items-center gap-1.5 px-2 py-0.5 rounded-full text-[10px] font-bold tracking-wider uppercase bg-sky-500/15 text-sky-300 border border-sky-400/30">
            <span class="bot-dot"></span>BOT ONLINE
          </span>
        </div>
        <p class="text-[11px] text-slate-400 m-0">Autonomous Title Engine &bull; Guided IGR Verification &bull; JM Associates SBI Report</p>
      </div>
    </div>
    <div class="flex items-center gap-2 flex-wrap">
      <span id="header-active-pill" class="px-3 py-1 rounded-full text-xs font-semibold bg-slate-900/80 text-sky-200 border border-sky-400/30">Active Case</span>
      <select id="report-format-select" onchange="onFormatChange()" class="text-xs rounded-lg px-2.5 py-1.5 bg-slate-900 text-slate-100 border border-sky-400/35 font-medium">
        <option value="sbi" {sbi_selected}>Format: SBI JM Associates</option>
        <option value="lic" {lic_selected}>Format: LIC HFL</option>
      </select>
      <button type="button" id="ai-keys-btn" onclick="openAiSettingsModal()" class="btn btn-light" style="padding:6px 10px;font-size:11.5px;">
        <span id="ai-keys-dot" class="w-2 h-2 rounded-full bg-amber-400 inline-block"></span>
        <i class="fa-solid fa-key"></i> AI &amp; API Keys
      </button>
      <a id="header-dl-btn" href="{init_payload['download_url']}" class="btn btn-amber">
        <i class="fa-solid fa-file-word"></i> Download Word (.docx)
      </a>
    </div>
  </div>
</header>

<div class="shell">

    <!-- LEFT SIDEBAR: SIMPLE STEP-1 UPLOAD & SAVED CUSTOMERS -->
  <aside class="no-print card sidebar-card space-y-3">
    <div>
      <div class="flex items-center justify-between mb-1.5">
        <span class="text-[11px] font-bold uppercase tracking-wider text-indigo-800">Step 1: Upload Agreement</span>
        <span class="text-[10px] px-2 py-0.5 rounded-full bg-emerald-50 text-emerald-700 font-semibold">Auto-Runs All Checks</span>
      </div>
      <div id="drop-zone"
           onclick="document.getElementById('file-input').click()"
           ondragover="handleDragOver(event)"
           ondragleave="handleDragLeave(event)"
           ondrop="handleDrop(event)">
        <i class="fa-solid fa-cloud-arrow-up text-2xl text-indigo-600"></i>
        <div class="text-xs font-bold text-slate-900 mt-1">Click or Drop Agreement / Dossier Files</div>
        <div class="text-[10px] text-slate-500 mt-0.5">Drop 1 PDF or full folder (PDFs + Index-II + PNG/JPG scans)</div>
        <input type="file" id="file-input" accept=".pdf,.png,.jpg,.jpeg" multiple class="hidden" onchange="handleFileSelect(event)">
      </div>
      <label class="mt-2 flex items-center gap-1.5 text-[11px] text-slate-200 font-medium cursor-pointer select-none">
        <input type="checkbox" id="auto-watch-toggle" checked onchange="localStorage.setItem('maha_auto_watch', this.checked ? '1' : '0')" class="rounded border-slate-400">
        <span>1-Click Auto-Watch Mode (Free APIs &rarr; Live Chrome)</span>
      </label>
      <label class="mt-1.5 flex items-center gap-1.5 text-[11px] text-sky-300 font-medium cursor-pointer select-none" title="Checks Essential Portals (IGR Doc + IGR Property + GRAS) and skips urban Bhulekh/eCourts to save CAPTCHAs.">
        <input type="checkbox" id="essential-mode-toggle" checked onchange="localStorage.setItem('maha_essential_mode', this.checked ? '1' : '0')" class="rounded border-sky-400">
        <span>Essential Portals Only (IGR + GRAS &bull; Faster)</span>
      </label>
      <div id="upload-status" class="hidden mt-2"></div>
    </div>

    <div class="pt-2.5 border-t border-slate-200">
      <div class="flex items-center justify-between mb-2">
        <span class="text-[11px] font-bold uppercase tracking-wider text-slate-600">Customer Cases (<span id="sidebar-cust-count">0</span>)</span>
        <button type="button" onclick="refreshWorkspace()" class="text-[11px] text-indigo-600 font-semibold hover:underline"><i class="fa-solid fa-rotate mr-1"></i>Sync</button>
      </div>
      <input id="customer-search" type="text" oninput="renderSidebar()" placeholder="Filter name, flat, plot, RERA..." class="w-full text-xs border border-slate-300 rounded-lg px-2.5 py-1.5 mb-2.5 bg-white">
      <div id="sidebar-customers"></div>
    </div>
  </aside>

  <!-- RIGHT MAIN WORKSPACE -->
  <main class="space-y-4">

    <!-- SIMPLE 3-STEP GUIDE + LIVE PERCENTAGE PROGRESS CARD -->
    <section id="upload-progress-card" class="no-print hidden card bot-scan-card p-4 border border-sky-400/40 bg-slate-950/90 space-y-2.5">
      <div class="flex items-center justify-between gap-3 flex-wrap">
        <div class="flex items-center gap-2.5">
          <div id="progress-spinner" class="bot-orb" style="width:34px;height:34px;">
            <i class="fa-solid fa-microchip text-xs"></i>
          </div>
          <div>
            <div class="text-xs font-bold text-sky-200 tracking-wide uppercase" id="progress-title">Processing Agreement PDF...</div>
            <div class="text-[11px] text-slate-400" id="progress-stage">Starting automated checks...</div>
          </div>
        </div>
        <div class="text-right">
          <span id="progress-percent-text" class="text-2xl font-black text-sky-300 tabular-nums font-mono">0%</span>
        </div>
      </div>
      <div class="w-full h-2.5 bg-slate-900 rounded-full overflow-hidden border border-sky-500/25">
        <div id="progress-bar-fill" class="h-full bot-plasma-bar transition-all duration-300" style="width:0%"></div>
      </div>
      <div id="progress-steps-row" class="flex flex-wrap gap-2 text-[11px] pt-0.5">
        <span data-min="5" class="prog-step px-2 py-0.5 rounded-full bg-slate-900 border border-slate-700 text-slate-400 font-medium">1. Upload</span>
        <span data-min="42" class="prog-step px-2 py-0.5 rounded-full bg-slate-900 border border-slate-700 text-slate-400 font-medium">2. Read PDF &amp; Extract</span>
        <span data-min="62" class="prog-step px-2 py-0.5 rounded-full bg-slate-900 border border-slate-700 text-slate-400 font-medium">3. MahaRERA &amp; Govt APIs</span>
        <span data-min="84" class="prog-step px-2 py-0.5 rounded-full bg-slate-900 border border-slate-700 text-slate-400 font-medium">4. Bombay HC &amp; NIAMS</span>
        <span data-min="100" class="prog-step px-2 py-0.5 rounded-full bg-slate-900 border border-slate-700 text-slate-400 font-medium">5. Final Word Report</span>
      </div>
    </section>

    <!-- LIVE WATCH-MODE AUTOPILOT STEP-BY-STEP CARD -->
    <section id="autopilot-live-card" class="no-print hidden card bot-scan-card p-4 border border-sky-400/50 bg-gradient-to-br from-slate-950 via-slate-900 to-sky-950/70 text-white space-y-3" style="box-shadow:0 0 28px rgba(14,165,233,0.16);">
      <div class="flex items-center justify-between gap-3 flex-wrap">
        <div class="flex items-center gap-2.5 min-w-0">
          <div id="ap-spinner" class="bot-orb shrink-0">
            <i class="fa-solid fa-robot text-sm"></i>
          </div>
          <div class="min-w-0">
            <div class="flex items-center gap-2">
              <div class="text-sm font-bold text-white tracking-wide" id="ap-title">Live Watch-Mode Autopilot</div>
              <span class="px-1.5 py-0.5 rounded bg-emerald-500/15 border border-emerald-400/35 text-[9.5px] font-mono text-emerald-300">ACTIVE</span>
            </div>
            <div class="text-xs text-sky-300 truncate" id="ap-detail">Phase 1: Completing free API checks before opening live portals...</div>
          </div>
        </div>
        <div class="flex items-center gap-2 shrink-0">
          <button type="button" onclick="playAutopilotChime('captcha')" class="px-2.5 py-1 rounded-lg bg-slate-900/80 hover:bg-slate-800 text-[11px] text-sky-200 font-semibold border border-sky-400/30" title="Test Beep Sound">
            <i class="fa-solid fa-volume-high mr-1"></i>Beep Test
          </button>
          <button type="button" id="ap-stop-btn" onclick="sendAutopilotControl('stop')" class="px-2.5 py-1 rounded-lg bg-rose-500/20 hover:bg-rose-500/40 text-[11px] text-rose-200 font-semibold border border-rose-400/40">
            <i class="fa-solid fa-stop mr-1"></i>Stop
          </button>
          <span id="ap-percent-text" class="text-2xl font-black text-sky-300 tabular-nums font-mono ml-1">0%</span>
        </div>
      </div>
      <div class="w-full h-2.5 bg-slate-900 rounded-full overflow-hidden border border-sky-500/30">
        <div id="ap-bar-fill" class="h-full bot-plasma-bar transition-all duration-300" style="width:0%"></div>
      </div>
      <div id="ap-batch-banner" class="hidden flex items-center justify-between gap-2 px-3 py-1.5 rounded-lg bg-indigo-500/20 border border-indigo-400/40 text-[11px] text-indigo-200">
        <span id="ap-batch-text"><i class="fa-solid fa-layer-group mr-1"></i>Batch Queue Active</span>
        <button type="button" onclick="_INBOX_QUEUE=[];document.getElementById('ap-batch-banner')?.classList.add('hidden');" class="text-[10px] px-2 py-0.5 rounded bg-white/10 hover:bg-white/20 text-white">Stop Batch After Current</button>
      </div>
      <div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
        <div class="bg-slate-950/65 border border-emerald-400/30 rounded-xl p-3 space-y-1.5">
          <div class="text-[10.5px] font-bold uppercase tracking-wider text-emerald-300 font-mono">Completed Telemetry (<span id="ap-done-count">0</span>)</div>
          <div id="ap-done-list" class="space-y-1 max-h-48 overflow-y-auto text-[11px]"></div>
        </div>
        <div class="bg-slate-950/65 border border-sky-400/30 rounded-xl p-3 space-y-1.5">
          <div class="text-[10.5px] font-bold uppercase tracking-wider text-sky-300 font-mono">Live &amp; Remaining Queue (<span id="ap-rem-count">0</span>)</div>
          <div id="ap-queue-list" class="space-y-1 max-h-48 overflow-y-auto text-[11px]"></div>
        </div>
      </div>
    </section>

    <!-- UNIFIED CASE HEADER + KPI STRIP -->
    <section class="no-print kpi-grid">
      <div class="kpi-card" style="border-top-color:#4338CA;">
        <div class="text-[10px] text-slate-500 font-bold uppercase tracking-wider">Active Customer</div>
        <div id="kpi-buyer" class="text-sm font-bold text-slate-900 mt-0.5 leading-snug">-</div>
        <div id="kpi-unit" class="text-[11px] text-indigo-700 mt-0.5 truncate">-</div>
      </div>
      <div class="kpi-card" style="border-top-color:#059669;">
        <div class="text-[10px] text-slate-500 font-bold uppercase tracking-wider">Verified Checks</div>
        <div class="flex items-baseline gap-2 mt-0.5">
          <div id="kpi-verified" class="text-xl font-bold text-emerald-700">0</div>
          <span class="text-[11px] text-slate-500">APIs / Crypto / Open Portals</span>
        </div>
      </div>
      <div class="kpi-card" style="border-top-color:#F59E0B;">
        <div class="text-[10px] text-slate-500 font-bold uppercase tracking-wider">Pending Portals</div>
        <div class="flex items-baseline gap-2 mt-0.5">
          <div id="kpi-pending" class="text-xl font-bold text-amber-600">0</div>
          <span class="text-[11px] text-slate-500">IGR / GRAS / Bhulekh / Courts</span>
        </div>
      </div>
      <div class="kpi-card" style="border-top-color:#0284C7;">
        <div class="text-[10px] text-slate-500 font-bold uppercase tracking-wider">Project Vault</div>
        <div class="flex items-baseline gap-2 mt-0.5">
          <div id="kpi-folders" class="text-xl font-bold text-sky-700">0</div>
          <div id="kpi-flags" class="text-[11px] text-slate-500 truncate">-</div>
        </div>
      </div>
    </section>

    <!-- SEGMENTED TABS BAR -->
    <div class="no-print flex items-center justify-between flex-wrap gap-3">
      <nav class="tabs-bar">
        <button type="button" id="tbtn-tab-verify" class="tab-btn active" onclick="switchTab('tab-verify')">
          <i class="fa-solid fa-shield-halved mr-1.5"></i>1. Verification &amp; Portals
        </button>
        <button type="button" id="tbtn-tab-report" class="tab-btn" onclick="switchTab('tab-report')">
          <i class="fa-solid fa-file-contract mr-1.5"></i>2. Final SBI Report
        </button>
        <button type="button" id="tbtn-tab-files" class="tab-btn" onclick="switchTab('tab-files')">
          <i class="fa-solid fa-folder-tree mr-1.5"></i>3. Customer Folders &amp; Files
        </button>
        <button type="button" id="tbtn-tab-portals" class="tab-btn" onclick="switchTab('tab-portals')">
          <i class="fa-solid fa-globe mr-1.5"></i>4. IGR Filter &amp; Directory
        </button>
      </nav>
    </div>

    <!-- TAB 1: ORGANIZED CASE WORKBENCH -->
    <section id="tab-verify" class="tab-panel active space-y-3.5">

      <!-- Clean Action Header Card -->
      <div class="card p-3.5 md:p-4 space-y-2.5">
        <div class="pb-2.5 border-b border-slate-100 space-y-2">
          <div>
            <div class="flex items-center gap-2 flex-wrap">
              <span class="px-2 py-0.5 rounded text-[10px] font-bold bg-indigo-100 text-indigo-800 uppercase">Active Case Status</span>
              <span id="upload-meta-sub" class="text-[11px] text-slate-500"></span>
            </div>
            <h2 id="upload-verdict-title" class="text-[15px] font-bold text-slate-900 mt-1 leading-snug">{init_payload['overall_verdict']}</h2>
          </div>
          <div class="action-toolbar">
            <button type="button" onclick="startLiveWatchAutopilot(true)" id="btn-start-autopilot" class="btn btn-primary">
              <i class="fa-solid fa-play"></i> 1-Click Live Watch Autopilot
            </button>
            <button type="button" onclick="openPrimaryIgrPortal()" id="top-open-igr-btn" class="btn btn-amber">
              <i class="fa-solid fa-up-right-from-square"></i> Open Controlled IGR Browser
            </button>
            <button onclick="runLiveVerification()" id="btn-verify" class="btn btn-primary">
              <i class="fa-solid fa-rotate"></i> Refresh Govt Checks
            </button>
            <button onclick="runOpenBrowserChecks()" id="btn-browser-verify" class="btn btn-sky">
              <i class="fa-solid fa-gavel"></i> Re-Check Bombay HC / NIAMS
            </button>
            <a id="google-news-btn" href="{init_payload['search_params']['google_news_url']}" target="_blank" rel="noopener noreferrer" class="btn btn-light">
              <i class="fa-brands fa-google"></i> News / Fraud Check ↗
            </a>
            <a id="new-report-link" href="{init_payload['download_url']}" class="btn btn-green">
              <i class="fa-solid fa-file-word"></i> Download Word Report (.docx)
            </a>
          </div>
        </div>

        <div id="verify-status-bar" class="text-xs text-slate-700 bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 flex flex-wrap items-center justify-between gap-2">
          <div id="verify-status" class="min-w-0 flex-1">
            All automatic checks run on upload. Click <strong>Open Controlled IGR Browser</strong> to open IGR pre-filled — only type the CAPTCHA image letters and click Search.
          </div>
          <div id="desktop-mode-notice" class="hidden inline-flex items-center gap-2 text-[11px] text-amber-950 font-medium shrink-0">
            <span class="px-2 py-0.5 rounded bg-amber-100 border border-amber-300 text-[10.5px]">Preview Mode: for 1-click Auto-Fill Chrome, double-click <strong>MahaTitle_Start</strong> in your project folder (no black window).</span>
          </div>
        </div>

        <!-- INTEGRATED IGR VISIBLE AUTOMATION & OCR WORKFLOW PANEL (Phase 2 & 3) -->
        <div id="igr-integrated-panel" class="rounded-xl border border-indigo-200 bg-gradient-to-br from-indigo-50/70 via-white to-sky-50/70 p-3.5 space-y-2.5">
          <div class="flex flex-wrap items-center justify-between gap-2">
            <div>
              <div class="flex items-center gap-2">
                <span class="px-2 py-0.5 rounded text-[10px] font-bold bg-indigo-600 text-white uppercase">Integrated IGR Automation</span>
                <span id="igr-int-badge" class="px-2 py-0.5 rounded text-[10px] font-bold bg-slate-200 text-slate-700">Idle</span>
              </div>
              <div id="igr-int-status" class="text-xs text-slate-700 mt-1">Select registration year &amp; mode, then launch the integrated visible Chromium workflow.</div>
            </div>
            <div class="flex flex-wrap items-center gap-2">
              <label for="igr-year-select" class="text-[11px] font-bold text-slate-600">Year:</label>
              <select id="igr-year-select" class="text-xs border border-slate-300 rounded-lg px-2 py-1.5 bg-white text-slate-800 font-semibold" title="Select IGR Search Year"></select>
              <select id="igr-mode-select" class="text-xs border border-slate-300 rounded-lg px-2 py-1.5 bg-white text-slate-800 font-semibold" title="Select IGR Search Tab">
                <option value="igr">Document Number</option>
                <option value="igr_property">Property / Plot</option>
              </select>
              <button type="button" id="btn-integrated-igr" onclick="startIntegratedIgrWorkflow()" class="btn btn-primary" style="padding:6px 12px;font-size:12px;">
                <i class="fa-solid fa-browser"></i> Start Integrated IGR Search
              </button>
            </div>
          </div>
          <div class="w-full h-2 bg-slate-200 rounded-full overflow-hidden">
            <div id="igr-int-bar" class="h-full bg-indigo-600 transition-all duration-300" style="width:0%"></div>
          </div>
          <div class="flex items-center justify-between text-[11px] text-slate-600">
            <span id="igr-int-mapping" class="truncate">Mapped PDF fields will appear here.</span>
            <span id="igr-int-pct" class="font-mono font-bold text-indigo-700 ml-2">0%</span>
          </div>
          <div id="igr-int-error" class="hidden text-xs px-3 py-2 rounded-lg border border-rose-300 bg-rose-50 text-rose-900 font-medium"></div>
          <div id="igr-int-filter-stats" class="hidden grid grid-cols-2 md:grid-cols-6 gap-2 text-center text-[11px]"></div>
          <div id="igr-int-results" class="hidden space-y-1.5"></div>
          <div id="igr-int-shots" class="hidden grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 gap-2"></div>
        </div>
      </div>

      <!-- Verification Checklist Placed Above Fold for Immediate Action -->
      <div class="card p-3.5 md:p-4 space-y-2.5">
        <div class="flex flex-wrap items-center justify-between gap-2 pb-2 border-b border-slate-100">
          <div>
            <h3 class="text-sm font-bold text-slate-900 m-0">Portal &amp; API Verification Checklist</h3>
            <p class="text-[11px] text-slate-500 m-0">IGR &amp; pending portals pinned first &bull; open portal or record observed result directly below</p>
          </div>
          <div id="check-filter-pills" class="filter-pills">
            <button type="button" class="filter-pill active" onclick="setCheckFilter('all', this)">All</button>
            <button type="button" class="filter-pill" onclick="setCheckFilter('pending', this)">Pending Portals</button>
            <button type="button" class="filter-pill" onclick="setCheckFilter('verified', this)">Verified</button>
            <button type="button" class="filter-pill" onclick="setCheckFilter('alerts', this)">Warnings / Flags</button>
          </div>
        </div>
        <div id="upload-checks-grid" class="checks-grid"></div>
      </div>

      <!-- Extracted Property Key Fields -->
      <div class="card p-3.5 md:p-4">
        <div class="text-[11px] font-bold text-slate-500 uppercase tracking-wider mb-2">Extracted Deed &amp; Property Particulars</div>
        <div id="parsed-grid" class="parsed-grid"></div>
      </div>

      <!-- Downloaded Client Portal Documents Archive (downloaded_data) -->
      <div id="case-downloaded-card" class="card p-3.5 md:p-4 space-y-2">
        <div class="flex items-center justify-between flex-wrap gap-2">
          <div>
            <div class="text-xs font-bold text-slate-900 uppercase tracking-wider"><i class="fa-solid fa-download text-emerald-600 mr-1.5"></i>Downloaded Client Portal Data (<code>downloaded_data</code>)</div>
            <div id="case-downloaded-meta" class="text-[11px] text-slate-500">Official IGR Index-II, GRAS receipts, MahaRERA Form C/F, PMC CC/OC &amp; portal archives captured during searches</div>
          </div>
          <span id="case-downloaded-count" class="px-2 py-0.5 rounded-full text-[10.5px] font-bold bg-emerald-100 text-emerald-800">0 files</span>
        </div>
        <div id="case-downloaded-list" class="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-2"></div>
      </div>

      <!-- Audit Findings & Missing Docs Side-by-Side -->
      <div class="grid grid-cols-1 md:grid-cols-2 gap-4">
        <div class="card p-4">
          <h3 class="text-xs font-bold text-slate-700 uppercase tracking-wider mb-2.5">Audit Findings &amp; Risk Flags</h3>
          <div id="upload-findings-list" class="space-y-2"></div>
        </div>
        <div class="card p-4">
          <h3 class="text-xs font-bold text-slate-700 uppercase tracking-wider mb-2.5">Missing / Pending Documents</h3>
          <ul id="upload-missing-list" class="list-disc list-inside text-xs text-slate-700 space-y-1.5 bg-slate-50 p-3 rounded-lg border border-slate-200 m-0"></ul>
        </div>
      </div>

    </section>

    <!-- TAB 2: SBI REPORT PREVIEW -->
    <section id="tab-report" class="tab-panel">
      <div class="card p-4 md:p-5">
        <div class="no-print flex flex-wrap justify-between items-center gap-3 pb-3 mb-4 border-b border-slate-200">
          <div>
            <span class="px-2 py-0.5 rounded text-[10px] font-bold bg-amber-100 text-amber-900 uppercase">Client Deliverable</span>
            <h2 class="text-base font-bold text-slate-900 mt-1">JM Associates SBI Format &mdash; Annexure B, C, Schedule, Flow of Title, Search &amp; Invoice</h2>
          </div>
          <div class="flex flex-wrap items-center gap-2">
            <select id="draft-review-provider" onchange="this.dataset.userPicked='1'" class="text-xs border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white text-slate-800" title="Choose AI engine to review and finalize this draft">
              <option value="auto">AI: Auto (Gemini / ChatGPT / Claude)</option>
              <option value="gemini">Google Gemini (Review &amp; Finalize)</option>
              <option value="openai">OpenAI ChatGPT (Review &amp; Finalize)</option>
              <option value="anthropic">Anthropic Claude (Review &amp; Finalize)</option>
            </select>
            <button type="button" id="review-finalize-btn" onclick="reviewAndFinalizeDraft()" class="btn btn-primary"><i class="fa-solid fa-wand-magic-sparkles"></i> AI Review &amp; Finalize Draft</button>
            <button onclick="window.print()" class="btn btn-dark"><i class="fa-solid fa-print"></i> Print / Save PDF</button>
            <a id="viewer-dl-btn" href="{init_payload['download_url']}" class="btn btn-green"><i class="fa-solid fa-file-word"></i> Download Word (.docx)</a>
          </div>
        </div>
        <div id="draft-review-status" class="no-print text-xs mb-3 empty:hidden"></div>
        <div id="sbi-report-viewer" class="overflow-x-auto bg-slate-100 p-3 md:p-5 rounded-xl border border-slate-200">
          <div style="max-width:980px;margin:0 auto;">{init_payload['report_html']}</div>
        </div>
      </div>
    </section>

    <!-- TAB 3: CUSTOMER FOLDERS & PROJECT DOCUMENTS MANAGER -->
    <section id="tab-files" class="tab-panel space-y-4">
      <div class="card p-4 space-y-3 border border-sky-400/30">
        <div class="flex items-center justify-between flex-wrap gap-3">
          <div>
            <div class="text-xs font-bold text-sky-300 uppercase tracking-wider"><i class="fa-solid fa-inbox mr-1"></i> Hands-Free _INBOX Queue (<span id="inbox-queue-count">0</span> Ready)</div>
            <div class="text-[11px] text-slate-400">Drop customer subfolders (PDFs + JPG/PNG scans) into <code>customer_documents/_INBOX/</code>, click Scan to pre-audit overnight, then batch-finish remaining CAPTCHAs back-to-back.</div>
            <div id="inbox-scan-status" class="text-[11px] mt-1"></div>
          </div>
          <div class="flex items-center gap-2 shrink-0 flex-wrap">
            <button type="button" onclick="scanInboxDossiers()" class="btn btn-light"><i class="fa-solid fa-magnifying-glass"></i> Scan &amp; Pre-Audit _INBOX</button>
            <button type="button" id="inbox-batch-run-btn" onclick="startBatchInboxQueue()" class="btn btn-primary"><i class="fa-solid fa-forward"></i> Finish All Pending Queue</button>
          </div>
        </div>
        <div id="workspace-inbox-grid" class="grid grid-cols-1 md:grid-cols-2 gap-3"></div>
      </div>

      <div class="card p-5 space-y-3">
        <div class="flex justify-between items-center flex-wrap gap-3 pb-3 border-b border-slate-100">
          <div>
            <h2 class="text-base font-bold text-slate-900">Customer-Wise Document Folders &amp; Deliverables</h2>
            <p class="text-xs text-slate-500">All customer folders, source PDFs, and SBI Word reports managed in one vault</p>
          </div>
          <div class="flex items-center gap-2">
            <input id="vault-search" type="text" oninput="renderWorkspaceTab()" placeholder="Filter folders or files..." class="text-xs border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white">
            <button type="button" onclick="refreshWorkspace()" class="btn btn-light"><i class="fa-solid fa-rotate"></i> Refresh</button>
          </div>
        </div>
        <div id="workspace-customers-grid" class="grid grid-cols-1 md:grid-cols-2 gap-3"></div>
      </div>

      <div class="card p-5 space-y-3">
        <div class="flex justify-between items-center flex-wrap gap-3 pb-3 border-b border-slate-100">
          <div>
            <h3 class="text-sm font-bold text-slate-900">Dedicated Per-Search Case Folders &amp; Proof Screenshots (<code>output/cases/</code>)</h3>
            <p class="text-xs text-slate-500">Every search gets its own dedicated folder containing Word (.docx), HTML, IGR logs &amp; captured portal proof PNGs</p>
          </div>
          <button type="button" onclick="refreshWorkspace()" class="btn btn-light"><i class="fa-solid fa-rotate"></i> Refresh</button>
        </div>
        <div id="workspace-search-folders-list" class="grid grid-cols-1 md:grid-cols-2 gap-3"></div>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-2 gap-4">
        <div class="card p-4">
          <h3 class="text-xs font-bold text-slate-700 uppercase tracking-wider mb-3">Generated Reports (`output/`)</h3>
          <div id="workspace-outputs-list" class="space-y-2 max-h-80 overflow-y-auto"></div>
        </div>
        <div class="card p-4">
          <h3 class="text-xs font-bold text-slate-700 uppercase tracking-wider mb-3">Master Reference Templates (<code>{base_dir_esc}</code>)</h3>
          <div id="workspace-refs-list" class="space-y-2 max-h-80 overflow-y-auto"></div>
        </div>
      </div>
    </section>

    <!-- TAB 4: IGR SMART FILTER & OFFICIAL PORTALS DIRECTORY -->
    <section id="tab-portals" class="tab-panel space-y-4">
      <div class="card p-5">
        <div class="flex items-center justify-between pb-3 border-b border-slate-100 flex-wrap gap-3">
          <div>
            <h3 class="text-base font-bold text-slate-900">IGR Smart Noise Filter &amp; Deduplication</h3>
            <p class="text-xs text-slate-500">Filters noisy Sector/Plot entries down to matching property records &amp; NOIs</p>
          </div>
          <button onclick="runIgrFilter()" id="btn-igr" class="btn btn-green">
            <i class="fa-solid fa-play"></i> Run Smart IGR Filter
          </button>
        </div>
        <div class="grid grid-cols-2 md:grid-cols-4 gap-3 mt-4">
          <div class="bg-blue-50 border border-blue-100 rounded-lg p-3 text-center"><div class="text-xs font-semibold text-blue-600 uppercase">Raw IGR Entries</div><div class="text-2xl font-bold text-blue-900 mt-1" id="stat-total">995+</div></div>
          <div class="bg-emerald-50 border border-emerald-100 rounded-lg p-3 text-center"><div class="text-xs font-semibold text-emerald-600 uppercase">Actionable</div><div class="text-2xl font-bold text-emerald-900 mt-1" id="stat-rel">3</div></div>
          <div class="bg-amber-50 border border-amber-100 rounded-lg p-3 text-center"><div class="text-xs font-semibold text-amber-600 uppercase">Noise Removed</div><div class="text-2xl font-bold text-amber-900 mt-1" id="stat-noise">992</div></div>
          <div class="bg-purple-50 border border-purple-100 rounded-lg p-3 text-center"><div class="text-xs font-semibold text-purple-600 uppercase">Time Saved</div><div class="text-2xl font-bold text-purple-900 mt-1">94%</div></div>
        </div>
      </div>

      <div class="card p-5">
        <div class="pb-3 border-b border-slate-100">
          <h3 class="text-base font-bold text-slate-900">Maharashtra Government Portals Directory</h3>
          <p class="text-xs text-slate-500">Every button &amp; link opens directly in a foreground desktop Chrome/Edge window</p>
        </div>
        <div id="portal-directory-grid" class="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4 mt-4"></div>
        <details class="mt-4 pt-3 border-t border-slate-100 text-[11px] text-slate-500">
          <summary class="cursor-pointer font-semibold text-slate-600">Advanced / Manual Desktop Commands (Optional)</summary>
          <div class="mt-2 flex flex-wrap gap-2">
            <button type="button" onclick="copyAutoFillCmd(this, 'doc')" class="btn btn-light" style="padding:4px 9px;font-size:11px;">Copy Manual IGR Command</button>
            <button type="button" onclick="copyDesktopLauncher(this)" class="btn btn-light" style="padding:4px 9px;font-size:11px;">Copy Manual Server Command</button>
          </div>
        </details>
      </div>
    </section>

  </main>
</div>

<script>
let ACTIVE_CASE = {init_json};
let WORKSPACE = {workspace_json};
const PORTALS = {portals_json};
let CHECK_FILTER = 'all';

function escHtml(s) {{
  return String(s ?? '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}}

function switchTab(tabId) {{
  document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
  const panel = document.getElementById(tabId);
  const btn = document.getElementById('tbtn-' + tabId);
  if (panel) panel.classList.add('active');
  if (btn) btn.classList.add('active');
}}

function setCheckFilter(mode, pillEl) {{
  CHECK_FILTER = mode || 'all';
  document.querySelectorAll('#check-filter-pills .filter-pill').forEach(p => p.classList.remove('active'));
  if (pillEl) pillEl.classList.add('active');
  renderChecksGrid();
}}

function checkPriorityScore(c) {{
  const name = (c.check_name || '').toLowerCase();
  const st = c.status || '';
  if (st === 'PENDING_CAPTCHA') {{
    if (name.includes('index ii')) return 0;
    if (name.includes('noi') || name.includes('mortgage')) return 1;
    if (name.includes('gras')) return 2;
    return 3;
  }}
  if (st === 'PENDING_BROWSER') return 4;
  if (st === 'DISCREPANCY' || st === 'WARNING') return 5;
  return 6;
}}

function renderChecksGrid() {{
  const checks = (ACTIVE_CASE && ACTIVE_CASE.verification_checks) || [];
  const indexed = checks.map((c, idx) => ({{ c, idx }}))
    .sort((a, b) => checkPriorityScore(a.c) - checkPriorityScore(b.c));

  const filtered = indexed.filter(item => {{
    const st = item.c.status || '';
    if (CHECK_FILTER === 'pending') return st === 'PENDING_CAPTCHA' || st === 'PENDING_BROWSER';
    if (CHECK_FILTER === 'verified') return st === 'VERIFIED';
    if (CHECK_FILTER === 'alerts') return st === 'DISCREPANCY' || st === 'WARNING' || st === 'ERROR';
    return true;
  }});

  document.getElementById('upload-checks-grid').innerHTML =
    filtered.map(item => renderCheckCard(item.c, item.idx)).join('')
    || '<div class="text-xs text-slate-400 p-3">No checks in this filter.</div>';
}}

function portalKindForCheck(checkName) {{
  const low = (checkName || '').toLowerCase();
  if (low.includes('noi') || low.includes('mortgage')) return 'igr_property';
  if (low.includes('index ii')) return 'igr';
  if (low.includes('gras')) return 'gras';
  if (low.includes('ecourts')) return 'ecourts';
  if (low.includes('bhulekh')) return 'bhulekh';
  if (low.includes('maharera')) return 'maharera';
  return 'igr';
}}

function portalGuideText(kind) {{
  const sp = (ACTIVE_CASE && ACTIVE_CASE.search_params) || {{}};
  if (kind === 'igr') return `Target: District ${{sp.district || 'Thane'}} | Doc: ${{sp.doc_no || 'N/A'}} | Plot: ${{sp.plot_no || 'N/A'}}`;
  if (kind === 'igr_property') return `Target (No Login): FreeSearch Urban/Property -> District ${{sp.district || 'Thane'}} | Node: ${{sp.node || ''}} | Plot: ${{sp.plot_no || 'N/A'}}`;
  if (kind === 'gras') return `Target GRN: ${{sp.gras_grn || 'N/A'}} | Bank: ${{sp.gras_bank || 'Select below'}} | Amount: ₹${{Number(sp.amount || 0).toLocaleString('en-IN')}}`;
  if (kind === 'ecourts') return `Court: Maharashtra -> ${{sp.district || 'Thane'}} | Party: ${{sp.party_name || ''}} / ${{sp.vendors || ''}}`;
  if (kind === 'bhulekh') return `Region: Konkan -> ${{sp.district || 'Thane'}} / ${{sp.node || ''}} (Mobile OTP + CAPTCHA)`;
  if (kind === 'maharera') return `RERA Reg: ${{sp.rera_no || 'N/A'}}`;
  return '';
}}

function renderCheckCard(c, idx) {{
  const badgeLabel = c.status === 'VERIFIED' ? '✓ Verified'
    : (c.status === 'PENDING_BROWSER' ? 'Ready to Check'
    : (c.status === 'PENDING_CAPTCHA' ? 'Captcha Needed'
    : (c.status === 'DISCREPANCY' ? '⚠ Issue Found' : c.status)));
  const badge = c.status === 'VERIFIED' ? 'badge-clean'
    : (c.status === 'PENDING_BROWSER' ? 'badge-info'
    : (c.status === 'PENDING_CAPTCHA' ? 'badge-warn' : 'badge-danger'));
  const kind = portalKindForCheck(c.check_name);
  const guide = portalGuideText(kind);
  const needsBrowserOrManual = (c.status === 'PENDING_CAPTCHA' || c.status === 'PENDING_BROWSER' || c.status === 'WARNING');
  const formId = `manual-form-${{idx}}`;
  const effectiveUrl = (kind === 'igr_property') ? 'https://freesearchigrservice.maharashtra.gov.in/' : (c.evidence_url || '');

  const prefillLabel = (ACTIVE_CASE && ACTIVE_CASE.desktop_isolated) ? 'Open Website + Copy Helper' : 'Auto-Fill Browser';
  const stripeColor = c.status === 'VERIFIED' ? '#059669'
    : (c.status === 'PENDING_BROWSER' ? '#0284C7'
    : (c.status === 'PENDING_CAPTCHA' ? '#F59E0B' : '#DC2626'));
  const actionRow = `
    <div class="mt-2 pt-2 border-t border-slate-100 flex flex-wrap gap-1.5 items-center">
      ${{c.status === 'PENDING_CAPTCHA' && kind === 'gras' ? `
        <select id="gras-bank-select-${{idx}}" onchange="if (ACTIVE_CASE && ACTIVE_CASE.search_params) ACTIVE_CASE.search_params.gras_bank = this.value;" class="border border-slate-300 rounded px-2 py-1 text-[11px] bg-white font-medium text-slate-800" title="GRAS Bank / Payment Gateway">
          <option value="">-- Select GRAS Bank / Mode --</option>
          ${{[
            'STATE BANK OF INDIA',
            'IDBI BANK',
            'HDFC BANK',
            'AXIS BANK',
            'BANK OF BARODA',
            'BANK OF INDIA',
            'BANK OF MAHARASHTRA',
            'CANARA BANK',
            'CENTRAL BANK OF INDIA',
            'INDIAN BANK',
            'INDIAN OVERSEAS BANK',
            'IndusInd Bank',
            'KOTAK MAHINDRA BANK',
            'PUNJAB NATIONAL BANK',
            'UCO BANK',
            'UNION BANK OF INDIA',
            'Payment Gateway - SBI epay',
            'Payment Gateway - PayGov',
            'Payment Gateway - BillDesk',
            'Payment Gateway - Easebuzz',
            'UPI Payment',
            'RBI NEFT/RTGS'
          ].map(b => `<option value="${{escHtml(b)}}" ${{(ACTIVE_CASE && ACTIVE_CASE.search_params && ACTIVE_CASE.search_params.gras_bank === b) ? 'selected' : ''}}>${{escHtml(b)}}</option>`).join('')}}
        </select>` : ''}}
      ${{c.status === 'PENDING_CAPTCHA' ? `
        <button id="prefill-btn-${{idx}}" type="button" onclick="openPrefilledPortal(${{idx}}, '${{kind}}', '${{escHtml(effectiveUrl)}}', '${{escHtml(c.check_name)}}')" class="btn btn-amber" style="padding:4px 9px;font-size:11px;">
          <i class="fa-solid fa-up-right-from-square"></i> ${{prefillLabel}}
        </button>` : ''}}
      ${{c.status === 'PENDING_BROWSER' ? `
        <button type="button" onclick="runOpenBrowserChecks()" class="btn btn-sky" style="padding:4px 9px;font-size:11px;">
          <i class="fa-solid fa-robot"></i> Auto Check in Browser
        </button>` : ''}}
      ${{effectiveUrl ? `
        <a href="${{escHtml(effectiveUrl)}}" target="_blank" rel="noopener noreferrer" onclick="prepareDirectPortal(${{idx}}, '${{kind}}', '${{escHtml(effectiveUrl)}}')" class="btn btn-light" style="padding:4px 9px;font-size:11px;">
          <i class="fa-solid fa-arrow-up-right-from-square"></i> Direct Portal ↗
        </a>` : ''}}
      ${{needsBrowserOrManual ? `
        <button type="button" onclick="document.getElementById('${{formId}}').classList.toggle('hidden')" class="text-[11px] font-semibold text-indigo-700 hover:underline ml-auto">
          <i class="fa-solid fa-pen-to-square mr-1"></i>Save Result
        </button>` : ''}}
    </div>
    <div id="card-msg-${{idx}}" class="hidden mt-2 text-[11px] px-2.5 py-1.5 rounded border"></div>
    <div id="${{formId}}" class="hidden mt-2 bg-slate-50 border border-slate-200 rounded p-2.5 space-y-2">
      ${{guide ? `<div class="text-[11px] text-slate-600 font-medium">${{escHtml(guide)}}</div>` : ''}}
      <div class="flex gap-2">
        <select id="${{formId}}-status" class="border border-slate-300 rounded px-2 py-1 text-[11px] bg-white">
          <option value="VERIFIED" selected>VERIFIED (Clean)</option>
          <option value="DISCREPANCY">DISCREPANCY (Objection / Charge)</option>
          <option value="WARNING">WARNING</option>
        </select>
        <input id="${{formId}}-details" type="text" placeholder="Enter observed portal result (e.g. No encumbrance / NIL litigation)" class="flex-1 border border-slate-300 rounded px-2 py-1 text-[11px]">
        <button type="button" onclick="savePortalResult(${{idx}}, '${{escHtml(c.check_name)}}', '${{escHtml(c.evidence_url || '')}}')" class="btn btn-green" style="padding:4px 10px;font-size:11px;">Save</button>
      </div>
    </div>`;

  return `<div class="bg-white border border-slate-200 rounded-lg p-3 text-xs shadow-sm" style="border-left: 4px solid ${{stripeColor}};">
    <div class="flex justify-between items-center gap-2">
      <span class="font-bold text-slate-900">${{escHtml(c.check_name)}}</span>
      <span class="${{badge}} shrink-0">${{escHtml(badgeLabel)}}</span>
    </div>
    <div class="text-[11px] text-indigo-700 mt-0.5">${{escHtml(c.source)}}</div>
    <p class="text-slate-700 mt-1 leading-relaxed">${{escHtml(c.details)}}</p>
    ${{c.screenshot_path ? `<div class="mt-1.5 flex items-center gap-2"><a href="/api/proof-image?path=${{encodeURIComponent(c.screenshot_path)}}" target="_blank" rel="noopener noreferrer" class="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-[10px] font-bold text-emerald-800 hover:bg-emerald-100"><i class="fa-solid fa-camera"></i> View Proof Screenshot ↗</a></div>` : ''}}
    ${{actionRow}}
  </div>`;
}}

function renderSidebar() {{
  const q = (document.getElementById('customer-search')?.value || '').toLowerCase().trim();
  const list = WORKSPACE.customers || [];
  document.getElementById('sidebar-cust-count').innerText = list.length;
  const activeKey = ACTIVE_CASE.case_key || '';
  const activePdf = (ACTIVE_CASE.pdf_path || '').replace(/\\\\/g, '/').toLowerCase();

  const filtered = list.filter(c =>
    !q || (c.name + ' ' + c.property + ' ' + c.doc_ref).toLowerCase().includes(q)
  );

  document.getElementById('sidebar-customers').innerHTML = filtered.map(c => {{
    const isActive = (c.preset_key && c.preset_key === activeKey)
      || (c.primary_pdf && activePdf.endsWith(c.primary_pdf.toLowerCase()));
    const docxFile = (c.files || []).find(f => f.ext === 'DOCX');
    const isCuratedPreset = ['demo_primary','demo_secondary','demo_1','demo_2','demo_3'].includes(c.preset_key);
    const canAnalyze = Boolean(c.primary_pdf || isCuratedPreset);
    const safePdf = (!isCuratedPreset && c.primary_pdf) ? escHtml(c.primary_pdf) : '';
    const cardClick = canAnalyze ? `onclick="loadCustomerCase('${{escHtml(c.preset_key)}}', '${{safePdf}}')"` : '';
    return `<div class="cust-item ${{isActive ? 'active' : ''}}" ${{cardClick}}>
      <div class="flex items-start justify-between gap-2">
        <div class="text-xs font-bold text-slate-900 leading-tight">${{escHtml(c.name)}}</div>
        <span class="text-[10px] px-1.5 py-0.5 rounded bg-white border border-slate-200 text-slate-500 shrink-0">${{(c.files || []).length}}</span>
      </div>
      <div class="text-[11px] text-slate-600 mt-0.5 truncate">${{escHtml(c.property)}}</div>
      <div class="flex items-center justify-between gap-2 mt-1.5">
        <span class="text-[10px] font-medium text-indigo-700 truncate">${{escHtml(c.doc_ref)}}</span>
        <div class="flex items-center gap-1 shrink-0" onclick="event.stopPropagation()">
          ${{canAnalyze ? `<button type="button" onclick="loadCustomerCase('${{escHtml(c.preset_key)}}', '${{safePdf}}')" class="btn btn-primary" style="padding:2px 7px;font-size:10px;">Open</button>` : ''}}
          ${{docxFile ? `<a href="/api/download-project-file?rel=${{encodeURIComponent(docxFile.rel_path)}}" class="btn btn-light" style="padding:2px 7px;font-size:10px;" title="Download Customer TIR DOCX">.docx</a>` : ''}}
        </div>
      </div>
    </div>`;
  }}).join('') || '<div class="text-xs text-slate-400">No matching customer cases.</div>';
}}

function renderWorkspaceTab() {{
  const vq = (document.getElementById('vault-search')?.value || '').toLowerCase().trim();
  const custs = (WORKSPACE.customers || []).filter(c =>
    !vq || (c.name + ' ' + c.property + ' ' + c.doc_ref + ' ' + (c.files || []).map(f => f.name).join(' ')).toLowerCase().includes(vq)
  );
  document.getElementById('workspace-customers-grid').innerHTML = custs.map(c => {{
    const fileRows = (c.files || []).map(f => `
      <div class="flex items-center justify-between gap-2 text-xs bg-slate-50 border border-slate-200 rounded px-2.5 py-1.5">
        <span class="truncate font-medium text-slate-800"><span class="text-[10px] font-bold px-1.5 py-0.5 rounded bg-white border border-slate-300 mr-1.5">${{escHtml(f.ext)}}</span>${{escHtml(f.name)}}</span>
        <div class="flex items-center gap-2 shrink-0">
          <span class="text-[10px] text-slate-400">${{f.size_kb}} KB</span>
          ${{f.is_pdf ? `<button type="button" onclick="loadCustomerCase('upload', '${{escHtml(f.rel_path)}}')" class="text-[11px] font-semibold text-indigo-700 hover:underline">Analyze</button>` : ''}}
          <a href="/api/download-project-file?rel=${{encodeURIComponent(f.rel_path)}}" class="text-[11px] font-semibold text-emerald-700 hover:underline">Download</a>
        </div>
      </div>`).join('');
    const hasFolderPdf = Boolean(c.folder_rel) && (c.files || []).some(f => f.is_pdf);
    const custDlFiles = c.downloaded_files || [];
    const custDlRows = custDlFiles.length
      ? `<div class="pt-1.5 border-t border-slate-100">
           <div class="text-[10px] font-bold uppercase tracking-wider text-emerald-700 mb-1"><i class="fa-solid fa-folder-plus mr-1"></i>downloaded_data (${{custDlFiles.length}} file(s))</div>
           <div class="flex flex-wrap gap-1">${{custDlFiles.slice(0, 8).map(df =>
             `<a href="${{escHtml(df.download_url || '#')}}" class="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-[10px] font-semibold text-emerald-900 hover:bg-emerald-100"><span class="uppercase font-bold">${{escHtml(df.ext || 'FILE')}}</span> ${{escHtml(df.name)}}</a>`
           ).join('')}}</div>
         </div>`
      : '';
    return `<div class="border border-slate-200 rounded-lg p-3.5 bg-white space-y-2">
      <div class="flex justify-between items-start gap-2">
        <div>
          <div class="text-sm font-bold text-slate-900">${{escHtml(c.name)}}</div>
          <div class="text-xs text-slate-500">${{escHtml(c.property)}} &bull; <span class="text-indigo-700 font-medium">${{escHtml(c.doc_ref)}}</span></div>
        </div>
        ${{hasFolderPdf ? `<button type="button" onclick="analyzeCustomerFolder('${{escHtml(c.folder_rel)}}')" class="btn btn-primary shrink-0" style="padding:4px 9px;font-size:11px;" title="Ingest ALL PDFs &amp; scanned PNG/JPG files in this customer folder together"><i class="fa-solid fa-layer-group"></i> Analyze Full Folder</button>` : ''}}
      </div>
      <div class="space-y-1.5">${{fileRows || '<div class="text-xs text-slate-400">No files</div>'}}</div>
      ${{custDlRows}}
    </div>`;
  }}).join('') || '<div class="text-xs text-slate-400 p-3">No matching customer folders.</div>';

  document.getElementById('workspace-outputs-list').innerHTML = (WORKSPACE.output_reports || []).map(r => `
    <div class="flex items-center justify-between gap-2 text-xs bg-slate-50 border border-slate-200 rounded px-3 py-2">
      <div class="truncate">
        <div class="font-semibold text-slate-800 truncate">${{escHtml(r.name)}}</div>
        <div class="text-[10px] text-slate-400">${{escHtml(r.modified)}} &bull; ${{r.size_kb}} KB</div>
      </div>
      <a href="${{escHtml(r.download_url)}}" class="btn btn-green shrink-0" style="padding:4px 9px;font-size:11px;">Download</a>
    </div>`).join('') || '<div class="text-xs text-slate-400">No generated reports yet.</div>';

  document.getElementById('workspace-refs-list').innerHTML = (WORKSPACE.reference_docs || []).map(r => `
    <div class="flex items-center justify-between gap-2 text-xs bg-slate-50 border border-slate-200 rounded px-3 py-2">
      <span class="truncate font-medium text-slate-800">${{escHtml(r.name)}}</span>
      <a href="/api/download-project-file?rel=${{encodeURIComponent(r.rel_path)}}" class="btn btn-light shrink-0" style="padding:4px 9px;font-size:11px;">Download (${{r.size_kb}} KB)</a>
    </div>`).join('') || '<div class="text-xs text-slate-400">None</div>';

  const ibItems = WORKSPACE.inbox_cases || [];
  const ibReadyCount = ibItems.filter(x => x.has_pdf && !x.completed).length;
  const ibCntEl = document.getElementById('inbox-queue-count');
  if (ibCntEl) ibCntEl.innerText = String(ibReadyCount);
  const ibGrid = document.getElementById('workspace-inbox-grid');
  if (ibGrid) {{
    ibGrid.innerHTML = ibItems.map(item => {{
      const stBadge = item.status === 'done'
        ? '<span class="px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800 text-[10px] font-bold">DONE ✓</span>'
        : (item.status === 'ready'
          ? '<span class="px-1.5 py-0.5 rounded bg-amber-100 text-amber-800 text-[10px] font-bold">READY FOR CAPTCHAS</span>'
          : '<span class="px-1.5 py-0.5 rounded bg-slate-100 text-slate-700 text-[10px] font-bold">UNSCANNED</span>');
      const pendCount = (item.pending_portals || []).length;
      const pendText = item.completed ? 'All Portals Finished' : (pendCount ? `${{pendCount}} portal(s): ${{(item.pending_portals || []).slice(0, 2).join(', ')}}` : 'Needs Scan / Chrome Pass');
      return `<div class="border border-slate-200 rounded-lg p-3 bg-white space-y-2">
        <div class="flex items-start justify-between gap-2">
          <div class="min-w-0">
            <div class="text-xs font-bold text-slate-900 truncate"><i class="fa-solid fa-folder text-sky-500 mr-1"></i>${{escHtml(item.inbox_folder)}}</div>
            <div class="text-[10.5px] text-slate-500 truncate">${{item.file_count}} file(s) &bull; ${{escHtml(pendText)}}</div>
          </div>
          ${{stBadge}}
        </div>
        <div class="flex items-center gap-1.5 flex-wrap">
          ${{item.has_pdf ? `<button type="button" onclick="startInboxAutopilot('${{escHtml(item.folder_rel)}}')" class="btn btn-primary" style="padding:3px 9px;font-size:10.5px;"><i class="fa-solid fa-play"></i> ${{item.completed ? 'Re-Run' : 'Finish in Chrome'}}</button>` : ''}}
          ${{item.download_url ? `<a href="${{escHtml(item.download_url)}}" class="btn btn-green" style="padding:3px 9px;font-size:10.5px;">.docx</a>` : ''}}
        </div>
      </div>`;
    }}).join('') || '<div class="text-xs text-slate-400">No subfolders inside <code>customer_documents/_INBOX/</code> yet.</div>';
  }}

  const sfBox = document.getElementById('workspace-search-folders-list');
  if (sfBox) {{
    const sFolders = (WORKSPACE.search_folders || []).filter(sf =>
      !vq || (sf.folder_name + ' ' + (sf.files || []).map(f => f.name).join(' ')).toLowerCase().includes(vq)
    );
    sfBox.innerHTML = sFolders.map(sf => {{
      const thumbs = (sf.screenshots || []).slice(0, 4).map(sh =>
        `<a href="${{escHtml(sh.url)}}" target="_blank" rel="noopener noreferrer" title="${{escHtml(sh.name)}}" class="block border border-slate-200 rounded overflow-hidden bg-white hover:border-indigo-400"><img src="${{escHtml(sh.url)}}" alt="${{escHtml(sh.name)}}" loading="lazy" decoding="async" style="height:56px;width:96px;object-fit:cover;"></a>`
      ).join('');
      const sfDlFiles = sf.downloaded_files || [];
      const sfDlChips = sfDlFiles.length
        ? `<div class="flex flex-wrap gap-1 pt-1">${{sfDlFiles.slice(0, 8).map(df =>
            `<a href="${{escHtml(df.download_url || '#')}}" class="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-[10px] font-semibold text-emerald-900 hover:bg-emerald-100"><span class="font-bold">${{escHtml(df.ext || 'FILE')}}</span> ${{escHtml(df.name)}}</a>`
          ).join('')}}</div>`
        : '';
      return `<div class="border border-slate-200 rounded-lg p-3 bg-slate-50 space-y-2">
        <div class="flex items-start justify-between gap-2">
          <div class="min-w-0">
            <div class="text-xs font-bold text-slate-900 truncate"><i class="fa-solid fa-folder-open text-amber-500 mr-1"></i>${{escHtml(sf.folder_name)}}</div>
            <div class="text-[10px] text-slate-500">${{escHtml(sf.modified)}} &bull; ${{sf.screenshot_count}} proof PNG(s) &bull; ${{sfDlFiles.length}} downloaded doc(s) &bull; ${{(sf.files || []).length}} deliverable(s)</div>
          </div>
          <div class="flex gap-1 shrink-0">
            ${{sf.docx_url ? `<a href="${{escHtml(sf.docx_url)}}" class="btn btn-green" style="padding:3px 8px;font-size:10px;">.docx</a>` : ''}}
            ${{sf.html_url ? `<a href="${{escHtml(sf.html_url)}}" target="_blank" rel="noopener noreferrer" class="btn btn-light" style="padding:3px 8px;font-size:10px;">HTML ↗</a>` : ''}}
          </div>
        </div>
        ${{thumbs ? `<div class="flex flex-wrap gap-1.5">${{thumbs}}</div>` : '<div class="text-[10px] text-slate-400">No screenshots captured yet for this folder.</div>'}}
        ${{sfDlChips}}
      </div>`;
    }}).join('') || '<div class="text-xs text-slate-400 p-2">Run an upload or Watch-Mode Autopilot search to automatically create a dedicated folder with screenshots here.</div>';
  }}
}}

function renderPortalsDirectory() {{
  document.getElementById('portal-directory-grid').innerHTML = Object.entries(PORTALS).map(([category, links]) => `
    <div class="border border-slate-200 rounded-lg p-3.5 bg-slate-50 space-y-2">
      <h4 class="text-xs font-bold text-slate-800 uppercase tracking-wide m-0">${{escHtml(category)}}</h4>
      <div class="space-y-2">
        ${{links.map(item => `
          <div class="p-2.5 rounded-lg bg-white border border-slate-200 space-y-1.5">
            <div class="text-xs font-semibold text-indigo-800">${{escHtml(item.name)}}</div>
            <div class="text-[11px] text-slate-500">${{escHtml(item.description)}}</div>
            <div class="flex gap-2 pt-1">
              <button type="button" onclick="openInSystemBrowser(-1, '${{escHtml(item.url)}}')" class="btn btn-amber" style="padding:3px 8px;font-size:10px;">Open in Browser ↗</button>
              <a href="${{escHtml(item.url)}}" target="_blank" rel="noopener noreferrer" class="text-[11px] text-indigo-700 font-semibold underline self-center ml-auto">Direct Open ↗</a>
            </div>
          </div>`).join('')}}
      </div>
    </div>`).join('');
}}

function applyPayloadToUI(data) {{
  ACTIVE_CASE = data;
  const meta = data.meta || {{}};
  const fmtEl = document.getElementById('report-format-select');
  if (fmtEl && data.report_format) fmtEl.value = data.report_format;

  document.getElementById('upload-verdict-title').innerText = data.overall_verdict || 'Report Ready';
  const cfName = data.case_folder ? String(data.case_folder).split(/[\\/]/).pop() : '';
  const shotCnt = (data.proof_screenshots || []).length;
  const cfSuffix = cfName ? ` • Folder: ${{cfName}}${{shotCnt ? ` (${{shotCnt}} proof PNGs)` : ''}}` : '';
  document.getElementById('upload-meta-sub').innerText = `${{data.filename || '-'}} • ${{meta.total_pages || '?'}} pages • ${{meta.ocr_used ? 'Windows OCR' : 'Digital Text'}} • ${{meta.matched_profile || 'SBI TIR'}}${{cfSuffix}}`;

  const p = data.parsed || {{}};
  const primaryBuyer = (p.purchasers && p.purchasers[0]) ? p.purchasers[0] : 'Active Case';
  document.getElementById('header-active-pill').innerText = `${{primaryBuyer}} — Flat ${{p.flat_no || '?'}}`;
  document.getElementById('kpi-buyer').innerText = primaryBuyer;
  document.getElementById('kpi-unit').innerText = `Flat ${{p.flat_no || '-'}} | ${{p.society || p.building || p.location || '-'}}`;

  const checks = data.verification_checks || [];
  const verifiedCount = checks.filter(c => c.status === 'VERIFIED').length;
  const pendingCount = checks.filter(c => c.status === 'PENDING_CAPTCHA' || c.status === 'PENDING_BROWSER').length;
  document.getElementById('kpi-verified').innerText = verifiedCount;
  document.getElementById('kpi-pending').innerText = pendingCount;
  document.getElementById('kpi-folders').innerText = (WORKSPACE.customers || []).length;
  document.getElementById('kpi-flags').innerText = `${{(data.audit_findings || []).length}} flags | ${{(data.missing_documents || []).length}} docs`;

  document.getElementById('parsed-grid').innerHTML = [
    ['Purchaser(s)', (p.purchasers || []).map(escHtml).join('<br>') || '-'],
    ['Developer / Vendors', escHtml(p.promoter || '-')],
    ['Flat / Floor', `Flat ${{escHtml(p.flat_no)}} &mdash; ${{escHtml(p.floor)}} Floor<br><span class="text-xs text-slate-500">${{escHtml(p.society || p.building || '')}}</span>`],
    ['Plot / Sector', `Plot ${{escHtml(p.plot)}}, Sector ${{escHtml(p.sector)}}`],
    ['Location', escHtml(p.location || '-')],
    ['Doc No. / Date', `${{escHtml(p.doc_no)}}<br><span class="text-xs text-slate-500">${{escHtml(p.registration_date)}}</span>`],
    ['Consideration / SD', `${{escHtml(p.consideration)}}<br><span class="text-xs text-emerald-700">SD: ${{escHtml(p.stamp_duty)}}</span>`],
    ['GRN / RERA', `${{escHtml(p.gras_grn || 'N/A')}}<br><span class="text-xs text-indigo-700">RERA: ${{escHtml(p.rera || 'N/A')}}</span>`],
  ].map(([k,v]) => `<div class="bg-slate-50 border border-slate-200 rounded-lg p-3"><div class="text-[10px] text-slate-400 uppercase font-bold tracking-wider">${{k}}</div><div class="text-xs font-semibold text-slate-900 mt-1">${{v}}</div></div>`).join('');

  renderChecksGrid();

  const dlFilesCase = data.downloaded_files || [];
  const dlCntEl = document.getElementById('case-downloaded-count');
  const dlMetaEl = document.getElementById('case-downloaded-meta');
  const dlListEl = document.getElementById('case-downloaded-list');
  if (dlCntEl) dlCntEl.innerText = `${{dlFilesCase.length}} file(s)`;
  if (dlMetaEl && data.case_folder) {{
    dlMetaEl.innerText = `Saved inside: ${{data.case_folder}}\\downloaded_data (and synced to matched customer folder)`;
  }}
  if (dlListEl) {{
    dlListEl.innerHTML = dlFilesCase.map(df => `
      <div class="flex items-center justify-between gap-2 bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-2 text-xs">
        <div class="min-w-0">
          <div class="font-semibold text-slate-800 truncate" title="${{escHtml(df.name)}}">${{escHtml(df.label || df.name)}}</div>
          <div class="text-[10px] text-slate-500 truncate">${{escHtml(df.portal || 'Portal')}} &bull; ${{escHtml(df.ext || 'FILE')}} &bull; ${{df.size_kb || 0}} KB</div>
        </div>
        ${{df.download_url ? `<a href="${{escHtml(df.download_url)}}" target="_blank" rel="noopener noreferrer" class="btn btn-light shrink-0" style="padding:3px 8px;font-size:10px;">Open ↗</a>` : ''}}
      </div>`).join('') || '<div class="text-xs text-slate-400 col-span-full">Run a search or 1-Click Live Watch Autopilot to save Index-II PDFs, GRAS receipts, MahaRERA certificates &amp; portal archives here.</div>';
  }}

  document.getElementById('upload-findings-list').innerHTML = (data.audit_findings || []).map(f => {{
    const cls = f.severity === 'HIGH' ? 'bg-rose-50 border-rose-200 text-rose-900' : (f.severity === 'MEDIUM' ? 'bg-amber-50 border-amber-200 text-amber-900' : 'bg-slate-50 border-slate-200 text-slate-800');
    return `<div class="p-3 rounded-lg border text-xs ${{cls}}"><div class="flex justify-between font-bold"><span>[${{escHtml(f.severity)}}] ${{escHtml(f.title)}}</span><span class="text-[11px] opacity-75">${{escHtml(f.page_ref || '')}}</span></div><p class="mt-1 opacity-90">${{escHtml(f.description)}}</p></div>`;
  }}).join('') || '<div class="text-xs text-slate-500">No adverse flags detected automatically.</div>';

  document.getElementById('upload-missing-list').innerHTML = (data.missing_documents || []).map(m => `<li>${{escHtml(m)}}</li>`).join('') || '<li>None</li>';

  if (data.report_html) {{
    document.getElementById('sbi-report-viewer').innerHTML = `<div style="max-width:980px;margin:0 auto;">${{data.report_html}}</div>`;
  }}

  let docxHref = data.download_url || '';
  if (window._LAST_DOCX_BLOB_URL) {{
    try {{ URL.revokeObjectURL(window._LAST_DOCX_BLOB_URL); }} catch (e) {{}}
    window._LAST_DOCX_BLOB_URL = '';
  }}
  if (data.report_docx_b64) {{
    try {{
      const binStr = atob(data.report_docx_b64);
      const bytes = new Uint8Array(binStr.length);
      for (let i = 0; i < binStr.length; i++) bytes[i] = binStr.charCodeAt(i);
      const blob = new Blob([bytes], {{ type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }});
      window._LAST_DOCX_BLOB_URL = URL.createObjectURL(blob);
      docxHref = window._LAST_DOCX_BLOB_URL;
    }} catch (e) {{}}
  }}
  for (const id of ['new-report-link', 'viewer-dl-btn', 'header-dl-btn']) {{
    const el = document.getElementById(id);
    if (el && docxHref) {{
      el.href = docxHref;
      el.download = data.report_filename || 'SBI_Title_Report.docx';
    }}
  }}
  const gnBtn = document.getElementById('google-news-btn');
  if (gnBtn && data.search_params && data.search_params.google_news_url) {{
    gnBtn.href = data.search_params.google_news_url;
  }}

  const noticeEl = document.getElementById('desktop-mode-notice');
  if (noticeEl) {{
    noticeEl.classList.toggle('hidden', !Boolean(data && data.desktop_isolated));
    if (data && data.serverless) {{
      noticeEl.innerHTML = '<span class="px-2 py-0.5 rounded bg-sky-100 border border-sky-300 text-sky-950 text-[10.5px]">Cloud Mode (Vercel): PDF parsing, forensic checks, MahaRERA/PMC/PIN/OSM APIs &amp; .docx reports run live. Scanned-PDF local OCR &amp; Playwright browser automation require the desktop workbench (4.5 MB max upload).</span>';
    }}
  }}
  const stTxt = document.getElementById('verify-status');
  if (stTxt && data && data.desktop_isolated && !stTxt.dataset.userAction) {{
    stTxt.innerHTML = data.serverless
      ? 'Automatic cloud checks complete! Click <strong>Open IGR Website + Copy Helper</strong> to check CAPTCHA portals in your browser tab, or download the Word (.docx) report.'
      : 'Automatic checks complete! Click <strong>Open IGR Website (Copy Helper)</strong> below to check IGR in 1 click, or run <strong>MahaTitle_Start</strong> from your folder for live auto-filling Chrome.';
  }}
  const topIgrBtn = document.getElementById('top-open-igr-btn');
  if (topIgrBtn) {{
    topIgrBtn.innerHTML = (data && data.desktop_isolated)
      ? '<i class="fa-solid fa-up-right-from-square"></i> Open IGR Website + Copy Helper'
      : '<i class="fa-solid fa-up-right-from-square"></i> Open Controlled IGR Browser';
  }}

  syncIgrIntegratedPanel(data);
  renderSidebar();
}}

function syncIgrIntegratedPanel(data) {{
  const yrSel = document.getElementById('igr-year-select');
  const mapEl = document.getElementById('igr-int-mapping');
  const sp = (data && data.search_params) || {{}};
  const docStr = String(sp.doc_no || '');
  const regStr = String(sp.reg_date || '');
  const mDocYr = docStr.match(/[-/](20\\d{{2}})\\b/) || regStr.match(/\\b(19\\d{{2}}|20\\d{{2}})\\b/);
  const detectedYr = mDocYr ? mDocYr[1] : '2026';
  if (yrSel && yrSel.options.length === 0) {{
    for (let y = 2027; y >= 2000; y--) {{
      const opt = document.createElement('option');
      opt.value = String(y);
      opt.textContent = String(y);
      yrSel.appendChild(opt);
    }}
  }}
  if (yrSel && !yrSel.dataset.userPicked) {{
    yrSel.value = detectedYr;
  }}
  if (mapEl) {{
    mapEl.innerText = `District: ${{sp.district || '-'}} • SRO/Node: ${{sp.node || sp.taluka || '-'}} • Doc: ${{sp.doc_no || '-'}} • Plot: ${{sp.plot_no || '-'}} • Flat: ${{sp.flat_no || '-'}} • Buyer: ${{sp.party_name || '-'}}`;
  }}
  const shots = (data && data.proof_screenshots) || [];
  const shotsEl = document.getElementById('igr-int-shots');
  if (shotsEl && shots.length > 0) {{
    shotsEl.classList.remove('hidden');
    shotsEl.innerHTML = shots.map(s => {{
      const imgUrl = s.url || (s.path ? `/api/proof-image?path=${{encodeURIComponent(s.path)}}` : '');
      if (!imgUrl) return '';
      return `<a href="${{escHtml(imgUrl)}}" target="_blank" rel="noopener noreferrer" class="block bg-white border border-slate-200 rounded-lg p-1.5 hover:border-indigo-400">
        <img src="${{escHtml(imgUrl)}}" alt="${{escHtml(s.label || 'Proof')}}" class="w-full h-24 object-cover rounded border border-slate-100" />
        <div class="text-[10px] font-semibold text-slate-700 mt-1 truncate">${{escHtml(s.label || s.filename || 'Proof Screenshot')}}</div>
      </a>`;
    }}).join('');
  }}
}}

function getPortalMode() {{
  const el = document.getElementById('essential-mode-toggle');
  return (el && el.checked) ? 'essential' : 'full';
}}

function handleDragOver(e) {{ e.preventDefault(); document.getElementById('drop-zone').classList.add('drag-over'); }}
function handleDragLeave(e) {{ document.getElementById('drop-zone').classList.remove('drag-over'); }}
function handleDrop(e) {{ e.preventDefault(); document.getElementById('drop-zone').classList.remove('drag-over'); if (e.dataTransfer.files && e.dataTransfer.files.length) uploadFiles(e.dataTransfer.files); }}
function handleFileSelect(e) {{ if (e.target.files && e.target.files.length) uploadFiles(e.target.files); }}

async function refreshWorkspace() {{
  const res = await fetch('/api/project-files');
  WORKSPACE = await res.json();
  renderSidebar();
  renderWorkspaceTab();
  document.getElementById('kpi-folders').innerText = (WORKSPACE.customers || []).length;
}}

function setUploadProgressUI(percent, stageText, titleText, isDone, isError) {{
  const card = document.getElementById('upload-progress-card');
  if (!card) return;
  card.classList.remove('hidden');
  const pct = Math.max(0, Math.min(100, Number(percent || 0)));
  const pctEl = document.getElementById('progress-percent-text');
  const barEl = document.getElementById('progress-bar-fill');
  const stgEl = document.getElementById('progress-stage');
  const ttlEl = document.getElementById('progress-title');
  const spnEl = document.getElementById('progress-spinner');
  if (pctEl) pctEl.innerText = `${{pct}}%`;
  if (barEl) barEl.style.width = `${{pct}}%`;
  if (stgEl && stageText) stgEl.innerText = stageText;
  if (ttlEl && titleText) ttlEl.innerText = titleText;
  if (spnEl) {{
    if (isError) {{
      spnEl.className = 'w-8 h-8 rounded-full bg-rose-600 text-white flex items-center justify-center';
      spnEl.innerHTML = '<i class="fa-solid fa-xmark text-sm"></i>';
    }} else if (isDone || pct >= 100) {{
      spnEl.className = 'w-8 h-8 rounded-full bg-emerald-600 text-white flex items-center justify-center';
      spnEl.innerHTML = '<i class="fa-solid fa-check text-sm"></i>';
    }} else {{
      spnEl.className = 'w-8 h-8 rounded-full bg-indigo-600 text-white flex items-center justify-center';
      spnEl.innerHTML = '<i class="fa-solid fa-spinner fa-spin text-sm"></i>';
    }}
  }}
  document.querySelectorAll('#progress-steps-row .prog-step').forEach(el => {{
    const minP = Number(el.dataset.min || 0);
    if (pct >= minP) {{
      el.className = 'prog-step px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-800 font-semibold';
    }} else if (pct >= minP - 20) {{
      el.className = 'prog-step px-2 py-0.5 rounded-full bg-indigo-100 text-indigo-800 font-semibold';
    }} else {{
      el.className = 'prog-step px-2 py-0.5 rounded-full bg-slate-100 text-slate-500 font-medium';
    }}
  }});
}}

function applyFinishedUploadPayload(finalPayload, displayTitle) {{
  const statusDiv = document.getElementById('upload-status');
  if (finalPayload && finalPayload.success) {{
    if (finalPayload.workspace) WORKSPACE = finalPayload.workspace;
    applyPayloadToUI(finalPayload);
    renderWorkspaceTab();
    switchTab('tab-verify');
    const vCnt = (finalPayload.verification_checks || []).filter(c => c.status === 'VERIFIED').length;
    setUploadProgressUI(100, `Completed! ${{vCnt}} automatic check(s) verified and Word report is ready.`, `${{displayTitle}} — Ready`, true, false);
    if (statusDiv) statusDiv.innerHTML = `<div class="bg-emerald-50 border border-emerald-200 rounded-lg p-2.5 text-xs text-emerald-900 font-semibold"><i class="fa-solid fa-circle-check mr-1"></i> 100% Complete (${{vCnt}} verified) &amp; Word Report Ready!</div>`;
    if (!finalPayload.desktop_isolated) {{
      const sp_igr = (ACTIVE_CASE && ACTIVE_CASE.search_params) || {{}};
      const yrMatch = String(sp_igr.reg_date || '').match(/(\\d{{4}})/);
      const year_igr = (yrMatch && yrMatch[1]) || '2024';
      const dnMatch = String(sp_igr.doc_no || '').match(/(\\d{{2,6}})/);
      const docNo_igr = (dnMatch && dnMatch[1]) || (sp_igr.doc_no || '');
      runIgrAutoStart(ACTIVE_CASE.case_key, sp_igr, year_igr, docNo_igr, 'IGR', 'https://freesearchigrservice.maharashtra.gov.in/');
    }}
  }}
}}

async function readJsonSafe(res) {{
  const txt = await res.text();
  try {{
    return JSON.parse(txt);
  }} catch (e) {{
    if (res.status === 413) {{
      return {{ success: false, error: 'Upload exceeds Vercel serverless 4.5 MB request limit. Please upload a smaller/compressed PDF or use the local desktop workbench.' }};
    }}
    return {{ success: false, error: txt ? txt.slice(0, 220) : ('HTTP ' + res.status) }};
  }}
}}

async function pollUploadJob(jobId, displayTitle) {{
  let finalPayload = null;
  while (true) {{
    await new Promise(r => setTimeout(r, 350));
    const pRes = await fetch(`/api/upload-progress/${{encodeURIComponent(jobId)}}`);
    const job = await readJsonSafe(pRes);
    const pct = Number(job.percent || 0);
    setUploadProgressUI(pct, job.stage || 'Processing...', `Analyzing ${{displayTitle}}`, Boolean(job.done && !job.error), Boolean(job.error));
    const spEl = document.getElementById('sidebar-pct');
    if (spEl) spEl.innerText = `${{pct}}%`;
    if (job.done) {{
      if (job.error) throw new Error(job.error);
      finalPayload = job.result;
      break;
    }}
  }}
  applyFinishedUploadPayload(finalPayload, displayTitle);
}}

async function uploadFile(file) {{
  if (file) await uploadFiles([file]);
}}

async function uploadFiles(fileList) {{
  const files = Array.from(fileList || []);
  if (!files.length) return;
  if (ACTIVE_CASE && ACTIVE_CASE.serverless) {{
    const totalBytes = files.reduce((acc, f) => acc + (f.size || 0), 0);
    if (totalBytes > 4.2 * 1024 * 1024) {{
      const statusDiv = document.getElementById('upload-status');
      const mb = (totalBytes / (1024 * 1024)).toFixed(1);
      const msg = `Selected file(s) total ${{mb}} MB, which exceeds Vercel's 4.5 MB serverless upload limit. Please compress/split the PDF under 4.2 MB or use the local desktop workbench.`;
      if (statusDiv) {{
        statusDiv.classList.remove('hidden');
        statusDiv.innerHTML = `<div class="bg-rose-50 border border-rose-200 rounded-lg p-2.5 text-xs text-rose-900">${{escHtml(msg)}}</div>`;
      }}
      setUploadProgressUI(0, msg, 'Upload limit exceeded', true, true);
      return;
    }}
  }}
  unlockAutopilotAudio();
  const autoWatch = document.getElementById('auto-watch-toggle');
  const isWatch = Boolean(autoWatch && autoWatch.checked);
  if (files.length === 1 && files[0].name.toLowerCase().endsWith('.pdf')) {{
    const singleFile = files[0];
    if (isWatch) {{
      await startUploadWithAutopilot(singleFile);
      return;
    }}
    const statusDiv = document.getElementById('upload-status');
    statusDiv.classList.remove('hidden');
    setUploadProgressUI(5, 'Uploading agreement PDF...', `Analyzing ${{singleFile.name}}`, false, false);
    statusDiv.innerHTML = `<div class="bg-blue-50 border border-blue-200 rounded-lg p-2.5 text-xs text-blue-900"><i class="fa-solid fa-spinner fa-spin mr-1"></i> Progress: <strong id="sidebar-pct">5%</strong> &mdash; Starting automatic audit...</div>`;

    const formData = new FormData();
    formData.append('file', singleFile);
    const fmtEl = document.getElementById('report-format-select');
    formData.append('report_format', fmtEl ? fmtEl.value : 'sbi');

    try {{
      const startRes = await fetch('/api/upload-start', {{ method: 'POST', body: formData }});
      const startData = await readJsonSafe(startRes);
      if (startData.done && startData.result) {{
        applyFinishedUploadPayload(startData.result, singleFile.name);
        return;
      }}
      if (!startData.success || !startData.job_id) {{
        const errMsg = startData.error || 'Could not start upload.';
        setUploadProgressUI(0, errMsg, 'Upload failed', true, true);
        statusDiv.innerHTML = `<div class="bg-rose-50 border border-rose-200 rounded-lg p-2.5 text-xs text-rose-900">Error: ${{escHtml(errMsg)}}</div>`;
        return;
      }}
      await pollUploadJob(startData.job_id, singleFile.name);
    }} catch (err) {{
      setUploadProgressUI(0, err.message, 'Processing failed', true, true);
      statusDiv.innerHTML = `<div class="bg-rose-50 border border-rose-200 rounded-lg p-2.5 text-xs text-rose-900">Upload failed: ${{escHtml(err.message)}}</div>`;
    }}
    return;
  }}

  const statusDiv = document.getElementById('upload-status');
  statusDiv.classList.remove('hidden');
  const label = `${{files.length}} dossier file(s)`;
  setUploadProgressUI(5, `Uploading ${{label}}...`, `Ingesting ${{label}}`, false, false);
  statusDiv.innerHTML = `<div class="bg-sky-50 border border-sky-200 rounded-lg p-2.5 text-xs text-sky-900"><i class="fa-solid fa-layer-group fa-spin mr-1"></i> Progress: <strong id="sidebar-pct">5%</strong> &mdash; Processing ${{label}}...</div>`;

  const formData = new FormData();
  for (const f of files) formData.append('files', f);
  const fmtEl = document.getElementById('report-format-select');
  const fmt = fmtEl ? fmtEl.value : 'sbi';
  formData.append('report_format', fmt);
  formData.append('auto_watch', isWatch ? '1' : '0');
  formData.append('portal_mode', getPortalMode());

  try {{
    const res = await fetch('/api/upload-batch-start', {{ method: 'POST', body: formData }});
    const out = await readJsonSafe(res);
    if (!out || !out.success) {{
      const errMsg = (out && out.error) || 'Could not start dossier upload.';
      setUploadProgressUI(0, errMsg, 'Dossier upload failed', true, true);
      statusDiv.innerHTML = `<div class="bg-rose-50 border border-rose-200 rounded-lg p-2.5 text-xs text-rose-900">Error: ${{escHtml(errMsg)}}</div>`;
      return;
    }}
    if (out.mode === 'autopilot' && out.token) {{
      switchTab('tab-verify');
      _LAST_BEEP_SEQ = 0;
      handleAutopilotStartResult(out, out.case_key || 'upload', out.pdf_path, fmt);
    }} else if (out.done && out.result) {{
      applyFinishedUploadPayload(out.result, label);
    }} else if (out.job_id) {{
      await pollUploadJob(out.job_id, label);
    }}
  }} catch (err) {{
    setUploadProgressUI(0, err.message, 'Dossier failed', true, true);
    statusDiv.innerHTML = `<div class="bg-rose-50 border border-rose-200 rounded-lg p-2.5 text-xs text-rose-900">Upload failed: ${{escHtml(err.message)}}</div>`;
  }}
}}

async function analyzeCustomerFolder(folderRel) {{
  stopIgrSessionWatcher();
  unlockAutopilotAudio();
  const fmtEl = document.getElementById('report-format-select');
  const fmt = fmtEl ? fmtEl.value : 'sbi';
  const isWatch = Boolean(document.getElementById('auto-watch-toggle')?.checked);
  const statusDiv = document.getElementById('verify-status');
  if (statusDiv) {{
    statusDiv.dataset.userAction = '1';
    statusDiv.innerHTML = `<i class="fa-solid fa-layer-group fa-spin mr-1"></i> Reading all PDFs &amp; scans in folder <strong>${{escHtml(folderRel)}}</strong>...`;
  }}
  switchTab('tab-verify');
  const res = await fetch('/api/analyze-customer-folder', {{
    method: 'POST',
    headers: {{ 'Content-Type': 'application/json' }},
    body: JSON.stringify({{
      folder_rel: folderRel,
      report_format: fmt,
      auto_watch: isWatch,
      portal_mode: getPortalMode(),
    }}),
  }});
  const out = await res.json();
  if (out && out.success && out.mode === 'autopilot' && out.token) {{
    _LAST_BEEP_SEQ = 0;
    handleAutopilotStartResult(out, out.case_key || 'upload', out.pdf_path, fmt);
  }} else if (out && out.success) {{
    applyPayloadToUI(out);
    refreshWorkspace();
    if (statusDiv) statusDiv.innerHTML = `<span class="text-emerald-700 font-semibold">Full folder (${{out.file_count || 1}} files) analyzed &amp; verified!</span>`;
  }} else if (statusDiv) {{
    statusDiv.innerHTML = `<span class="text-rose-600 font-semibold">${{escHtml((out && out.error) || 'Folder analysis failed')}}</span>`;
  }}
}}

function stopIgrSessionWatcher() {{
  if (_IGR_POLL_TIMER) {{
    clearInterval(_IGR_POLL_TIMER);
    _IGR_POLL_TIMER = null;
  }}
}}

async function loadCustomerCase(caseKey, pdfPath) {{
  stopIgrSessionWatcher();
  const fmtEl = document.getElementById('report-format-select');
  const statusDiv = document.getElementById('verify-status');
  statusDiv.dataset.userAction = '1';
  statusDiv.innerHTML = `<i class="fa-solid fa-spinner fa-spin mr-1"></i> Loading customer case &amp; running Live Free Public APIs...`;
  switchTab('tab-verify');
  const res = await fetch('/api/load-case', {{
    method: 'POST',
    headers: {{ 'Content-Type': 'application/json' }},
    body: JSON.stringify({{ case_key: caseKey, pdf_path: pdfPath || null, report_format: fmtEl ? fmtEl.value : 'sbi', live_api: true }})
  }});
  const data = await res.json();
  applyPayloadToUI(data);
  statusDiv.innerHTML = `<span class="text-emerald-700 font-semibold">Loaded &amp; verified cleanly.</span>`;
  refreshWorkspace();
}}

function onFormatChange() {{
  loadCustomerCase(ACTIVE_CASE.case_key || 'demo_primary', ACTIVE_CASE.pdf_path || null);
}}

async function runLiveVerification() {{
  const btn = document.getElementById('btn-verify');
  const statusDiv = document.getElementById('verify-status');
  btn.disabled = true;
  btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Querying Free APIs...';
  const fmtEl = document.getElementById('report-format-select');
  try {{
    const res = await fetch('/api/load-case', {{
      method: 'POST',
      headers: {{ 'Content-Type': 'application/json' }},
      body: JSON.stringify({{ case_key: ACTIVE_CASE.case_key, pdf_path: ACTIVE_CASE.pdf_path, report_format: fmtEl ? fmtEl.value : 'sbi', live_api: true }})
    }});
    const data = await res.json();
    applyPayloadToUI(data);
    statusDiv.innerHTML = `<strong class="text-emerald-800">${{escHtml(data.overall_verdict)}}</strong> — Live Free APIs completed &amp; report refreshed.`;
  }} finally {{
    btn.disabled = false;
    btn.innerHTML = '<i class="fa-solid fa-satellite-dish"></i> Run Live Free APIs';
  }}
}}

async function runOpenBrowserChecks() {{
  const btn = document.getElementById('btn-browser-verify');
  const statusDiv = document.getElementById('verify-status');
  btn.disabled = true;
  btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Running Browser Checks...';
  statusDiv.innerHTML = '<i class="fa-solid fa-spinner fa-spin mr-1"></i> Running headless Chromium on Bombay High Court Party Search &amp; CIDCO NIAMS...';
  const fmtEl = document.getElementById('report-format-select');
  try {{
    const res = await fetch('/api/browser-verify-open', {{
      method: 'POST',
      headers: {{ 'Content-Type': 'application/json' }},
      body: JSON.stringify({{ case_key: ACTIVE_CASE.case_key, pdf_path: ACTIVE_CASE.pdf_path, report_format: fmtEl ? fmtEl.value : 'sbi' }})
    }});
    const data = await res.json();
    applyPayloadToUI(data);
    statusDiv.innerHTML = `<span class="text-emerald-800 font-semibold">Live browser verification complete!</span> Results saved and reflected in Final SBI Report.`;
  }} catch (err) {{
    statusDiv.innerHTML = `<span class="text-rose-700 font-semibold">Browser check error: ${{escHtml(err.message)}}</span>`;
  }} finally {{
    btn.disabled = false;
    btn.innerHTML = '<i class="fa-solid fa-window-restore"></i> Auto Verify Bombay HC / NIAMS';
  }}
}}

function portalTargetFields(kind) {{
  const sp = (ACTIVE_CASE && ACTIVE_CASE.search_params) || {{}};
  const docNo = String(sp.doc_no || '');
  const mDoc = docNo.match(/-(\\d{{2,6}})-(20\\d{{2}})/);
  const docYear = mDoc ? mDoc[2] : ((sp.reg_date || '').slice(-4) || '');
  const docSerial = mDoc ? mDoc[1] : docNo;
  if (kind === 'igr') {{
    return [
      ['District', sp.district || 'Thane'],
      ['Taluka / Node', sp.taluka || sp.node || 'Thane'],
      ['Year', docYear],
      ['Doc No', docSerial || docNo],
      ['Full Doc', docNo],
      ['Plot No', sp.plot_no || ''],
    ].filter(x => x[1]);
  }}
  if (kind === 'igr_property') {{
    return [
      ['District', sp.district || 'Thane'],
      ['Village / Node', sp.node || sp.taluka || ''],
      ['Plot No', sp.plot_no || ''],
      ['Buyer', sp.party_name || ''],
    ].filter(x => x[1]);
  }}
  if (kind === 'gras') return [['GRN', sp.gras_grn || ''], ['Bank', sp.gras_bank || ''], ['Amount', sp.amount ? String(sp.amount) : ''], ['Date', sp.reg_date || '']].filter(x => x[1]);
  if (kind === 'ecourts') return [['District', sp.district || 'Thane'], ['Party', sp.party_name || ''], ['Vendors', sp.vendors || '']].filter(x => x[1]);
  if (kind === 'bhulekh') return [['District', sp.district || 'Thane'], ['Node / Taluka', sp.node || sp.taluka || ''], ['Plot', sp.plot_no || '']].filter(x => x[1]);
  if (kind === 'maharera') return [['RERA No', sp.rera_no || ''], ['Project ID', sp.rera_proj_id || '']].filter(x => x[1]);
  return [];
}}

function copyPortalChip(btnEl, val, label) {{
  if (navigator.clipboard && navigator.clipboard.writeText) {{
    navigator.clipboard.writeText(val).catch(() => {{}});
  }}
  const orig = btnEl.innerText;
  btnEl.innerText = `Copied ${{label}} ✓`;
  setTimeout(() => {{ btnEl.innerText = orig; }}, 1500);
}}

function copyAutoFillCmd(btnEl, mode) {{
  const ck = (ACTIVE_CASE && ACTIVE_CASE.case_key) || 'demo_1';
  const pdf = (ACTIVE_CASE && ACTIVE_CASE.pdf_path) || '';
  const baseDir = (ACTIVE_CASE && ACTIVE_CASE.base_dir) || 'C:\\\\MahaTitleAI';
  const fastPresets = ['demo_1', 'demo_2', 'demo_3', 'demo_primary', 'demo_secondary'];
  const caseArg = (!fastPresets.includes(ck) && pdf) ? `--pdf "${{pdf}}"` : `--case ${{ck}}`;
  const cmd = `cmd /k call "${{baseDir}}\\\\OPEN_IGR_SCRIPT.bat" ${{caseArg}} --mode ${{mode || 'doc'}}`;
  copyPortalChip(btnEl, cmd, 'Helper Command');
}}

function copyDesktopLauncher(btnEl) {{
  const baseDir = (ACTIVE_CASE && ACTIVE_CASE.base_dir) || 'C:\\\\MahaTitleAI';
  copyPortalChip(btnEl, `cmd /k call "${{baseDir}}\\\\START_WORKBENCH.bat"`, 'Desktop Server Cmd');
}}

function renderPortalCopyGuide(kind, url, headline) {{
  const fields = portalTargetFields(kind);
  const chips = fields.map(([k, v]) =>
    `<button type="button" onclick="copyPortalChip(this, '${{escHtml(v)}}', '${{escHtml(k)}}')" class="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-white border border-indigo-200 text-[10px] font-semibold text-indigo-900 hover:bg-indigo-50 cursor-pointer" title="Click to copy ${{escHtml(k)}}">${{escHtml(k)}}: <strong>${{escHtml(v)}}</strong> <i class="fa-regular fa-copy opacity-60"></i></button>`
  ).join(' ');
  const openLink = url ? `<a href="${{escHtml(url)}}" target="_blank" rel="noopener noreferrer" class="underline font-bold ml-1 text-indigo-800">Open Direct Portal ↗</a>` : '';
  return `<div><strong>${{escHtml(headline)}}</strong>${{openLink}}</div>${{chips ? `<div class="flex flex-wrap gap-1.5 mt-1.5">${{chips}}</div>` : ''}}`;
}}

function prepareDirectPortal(idx, kind, url) {{
  const fields = portalTargetFields(kind);
  const primaryVal = (fields.find(x => ['Doc No', 'GRN', 'Plot No', 'Party', 'RERA No'].includes(x[0])) || fields[0] || ['', ''])[1];
  if (primaryVal && navigator.clipboard && navigator.clipboard.writeText) {{
    navigator.clipboard.writeText(primaryVal).catch(() => {{}});
  }}
  const statusDiv = document.getElementById('verify-status');
  const cardMsg = idx >= 0 ? document.getElementById(`card-msg-${{idx}}`) : null;
  const guideHtml = renderPortalCopyGuide(kind, url, 'Opened portal in browser tab — click any field below to copy:');
  if (statusDiv) statusDiv.innerHTML = guideHtml;
  if (cardMsg) {{
    cardMsg.className = 'mt-2 text-[11px] px-2.5 py-2 rounded border bg-indigo-50 border-indigo-200 text-indigo-950 font-medium';
    cardMsg.innerHTML = guideHtml;
    cardMsg.classList.remove('hidden');
  }}
  const formEl = idx >= 0 ? document.getElementById(`manual-form-${{idx}}`) : null;
  if (formEl) formEl.classList.remove('hidden');
}}

async function openInSystemBrowser(idx, url) {{
  const statusDiv = document.getElementById('verify-status');
  const cardMsg = idx >= 0 ? document.getElementById(`card-msg-${{idx}}`) : null;
  // Open synchronously inside the user gesture first so popup blockers allow the direct tab
  const win = window.open(url, '_blank', 'noopener,noreferrer');
  if (win) {{
    if (statusDiv) statusDiv.innerHTML = `<span class="text-emerald-800 font-semibold">Opened portal in a new browser tab: <a href="${{escHtml(url)}}" target="_blank" rel="noopener noreferrer" class="underline">${{escHtml(url)}} ↗</a></span>`;
    if (cardMsg) {{
      cardMsg.className = 'mt-2 text-[11px] px-2.5 py-1.5 rounded border bg-emerald-50 border-emerald-200 text-emerald-900 font-medium';
      cardMsg.innerHTML = `<i class="fa-solid fa-check-circle mr-1"></i> Opened in a new browser tab. <a href="${{escHtml(url)}}" target="_blank" rel="noopener noreferrer" class="underline font-bold ml-1">Re-open ↗</a>`;
      cardMsg.classList.remove('hidden');
      const formEl = document.getElementById(`manual-form-${{idx}}`);
      if (formEl) formEl.classList.remove('hidden');
    }}
    return;
  }}
  const res = await fetch('/api/open-system-browser', {{
    method: 'POST',
    headers: {{ 'Content-Type': 'application/json' }},
    body: JSON.stringify({{ url }})
  }});
  const out = await res.json();
  const linkFallback = `<a href="${{escHtml(url)}}" target="_blank" rel="noopener noreferrer" class="underline font-bold ml-1">Click Direct Link ↗</a>`;
  if (out.opened) {{
    if (statusDiv) statusDiv.innerHTML = `<span class="text-emerald-800 font-semibold">${{escHtml(out.message)}}</span>${{linkFallback}}`;
  }} else {{
    if (statusDiv) statusDiv.innerHTML = `<span class="text-amber-900 font-semibold">Popup blocked by browser:</span> ${{linkFallback}}`;
  }}
}}

function openPrimaryIgrPortal() {{
  const checks = (ACTIVE_CASE && ACTIVE_CASE.verification_checks) || [];
  let idx = checks.findIndex(c => (c.check_name || '').toLowerCase().includes('index ii'));
  if (idx < 0) idx = checks.findIndex(c => (c.check_name || '').toLowerCase().includes('igr'));
  if (idx < 0) idx = 0;
  const cardName = (checks[idx] && checks[idx].check_name) || 'IGR Maharashtra Index II & Encumbrance Search (13 Yrs)';
  const cardBtn = document.getElementById(`prefill-btn-${{idx}}`);
  if (cardBtn) cardBtn.scrollIntoView({{ behavior: 'smooth', block: 'center' }});
  openPrefilledPortal(idx, 'igr', 'https://freesearchigrservice.maharashtra.gov.in/', cardName);
}}

async function runIgrConsoleScript(mode) {{
  const btn = document.getElementById('top-run-script-btn');
  const statusDiv = document.getElementById('verify-status');
  if (btn) {{
    btn.disabled = true;
    btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Opening Controlled Chrome...';
  }}
  try {{
    const res = await fetch('/api/launch-igr-script', {{
      method: 'POST',
      headers: {{ 'Content-Type': 'application/json' }},
      body: JSON.stringify({{ case_key: ACTIVE_CASE.case_key, pdf_path: ACTIVE_CASE.pdf_path, mode: mode || 'doc' }})
    }});
    const out = await res.json();
    if (out.launched) {{
      statusDiv.innerHTML = `<span class="text-emerald-800 font-semibold"><i class="fa-solid fa-terminal mr-1"></i> ${{escHtml(out.message)}}</span>`;
    }} else if (out.isolated_desktop) {{
      statusDiv.innerHTML = `<span class="text-amber-950 font-semibold"><i class="fa-solid fa-circle-info mr-1 text-amber-700"></i> Preview mode cannot open Chrome automatically — double-click <strong>MahaTitle_Start</strong> in your project folder for 1-click Auto-Fill Chrome (no black window).</span>`;
    }} else {{
      statusDiv.innerHTML = `<span class="text-rose-700 font-semibold">Script error: ${{escHtml(out.error || out.message)}}</span>`;
    }}
  }} catch (err) {{
    statusDiv.innerHTML = `<span class="text-rose-700 font-semibold">Script launch error: ${{escHtml(err.message)}}</span>`;
  }} finally {{
    if (btn) {{
      btn.disabled = false;
      btn.innerHTML = '<i class="fa-solid fa-robot"></i> Launch Controlled IGR Browser';
    }}
  }}
}}

let _IGR_POLL_TIMER = null;
let _IGR_LAST_EXTRACTED = null;

function renderIgrLiveResultHtml(comp, extracted, logFiles, dlUrl) {{
  const checks = (comp && comp.checks) || [];
  const rows = (extracted && extracted.rows) || [];
  const idx2 = (extracted && extracted.index2_records) || [];
  const pillHtml = checks.map(ch =>
    `<span class="inline-block mr-2 mb-1 px-2 py-0.5 rounded text-[10px] font-bold ${{ch.ok ? 'bg-emerald-100 text-emerald-800' : 'bg-rose-100 text-rose-800'}}">${{ch.ok ? '✓' : '✗'}} ${{escHtml(ch.item)}}: ${{escHtml(ch.note)}}</span>`
  ).join('');
  const rowPreview = rows.slice(0, 4).map(r =>
    `<div class="text-[11px] bg-white border border-slate-200 rounded px-2 py-1 mt-1">
       <strong>${{escHtml(r.doc_no)}}</strong> (${{escHtml(r.doc_type)}}) &bull; ${{escHtml(r.reg_date || '-')}} &bull; ${{escHtml((r.parties || []).join(' / '))}}
     </div>`
  ).join('');
  const idxPreview = idx2.slice(0, 2).map(x =>
    `<div class="text-[11px] bg-indigo-50 border border-indigo-200 rounded px-2 py-1 mt-1">
       <strong>Index-II (${{escHtml(x.doc_no)}}):</strong> ${{escHtml(x.doc_type || '-')}} | Consideration: ₹${{Number(x.consideration || 0).toLocaleString('en-IN')}} | Stamp Duty: ₹${{Number(x.stamp_duty || 0).toLocaleString('en-IN')}}
     </div>`
  ).join('');
  const csvNote = (logFiles && logFiles.csv_path) ? `<div class="text-[10px] text-slate-500 mt-1">Audit Log Saved: <code>${{escHtml(logFiles.csv_path)}}</code></div>` : '';
  const dlBtn = dlUrl ? `<a href="${{escHtml(dlUrl)}}" class="btn btn-green" style="padding:3px 9px;font-size:11px;"><i class="fa-solid fa-file-word"></i> Download Updated .docx</a>` : '';
  return `<div class="mt-2 p-2.5 rounded-lg border border-emerald-300 bg-emerald-50 space-y-1.5">
    <div class="flex flex-wrap items-center justify-between gap-2">
      <div class="text-xs font-bold text-emerald-900"><i class="fa-solid fa-circle-check mr-1"></i> IGR Extracted &amp; Added to SBI Report (${{escHtml(comp.verdict || 'VERIFIED')}})</div>
      <div class="flex flex-wrap gap-1.5">
        <button type="button" onclick="switchTab('tab-report')" class="btn btn-primary" style="padding:3px 9px;font-size:11px;"><i class="fa-solid fa-file-contract"></i> Open Final SBI Report</button>
        ${{dlBtn}}
      </div>
    </div>
    <div>${{pillHtml}}</div>
    ${{idxPreview}}${{rowPreview}}${{csvNote}}
  </div>`;
}}

function updateIgrIntegratedFromState(st) {{
  const bar = document.getElementById('igr-int-bar');
  const pctEl = document.getElementById('igr-int-pct');
  const stEl = document.getElementById('igr-int-status');
  const badge = document.getElementById('igr-int-badge');
  const errEl = document.getElementById('igr-int-error');
  const filterEl = document.getElementById('igr-int-filter-stats');
  const resEl = document.getElementById('igr-int-results');
  const shotsEl = document.getElementById('igr-int-shots');
  if (!st) return;

  const pct = Number(st.progress_pct != null ? st.progress_pct : (st.stage === 'extracted' ? 100 : (st.stage === 'extracting' ? 70 : (st.stage === 'prefilled' ? 45 : 15))));
  if (bar) bar.style.width = `${{Math.max(0, Math.min(100, pct))}}%`;
  if (pctEl) pctEl.innerText = `${{pct}}%`;
  if (stEl && st.status_text) stEl.innerText = st.status_text;

  if (badge) {{
    const stage = st.stage || 'running';
    badge.innerText = stage.toUpperCase();
    badge.className = stage === 'extracted'
      ? 'px-2 py-0.5 rounded text-[10px] font-bold bg-emerald-100 text-emerald-800'
      : (stage === 'error' ? 'px-2 py-0.5 rounded text-[10px] font-bold bg-rose-100 text-rose-800'
      : 'px-2 py-0.5 rounded text-[10px] font-bold bg-amber-100 text-amber-900');
  }}

  if (errEl) {{
    if (st.stage === 'error' && st.error) {{
      errEl.classList.remove('hidden');
      errEl.innerText = `IGR Error: ${{st.error}}`;
    }} else if (st.fill_warning) {{
      errEl.classList.remove('hidden');
      errEl.innerText = `Notice: ${{st.fill_warning}}`;
    }} else {{
      errEl.classList.add('hidden');
    }}
  }}

  const sf = st.smart_filter || (st.comparison && st.comparison.smart_filter);
  if (filterEl && sf) {{
    filterEl.classList.remove('hidden');
    filterEl.innerHTML = [
      ['Raw Rows', sf.raw_row_count ?? 0, 'bg-slate-100 text-slate-800'],
      ['Unique', sf.unique_count ?? 0, 'bg-indigo-100 text-indigo-800'],
      ['Deduped', sf.duplicates_removed ?? 0, 'bg-sky-100 text-sky-800'],
      ['Actionable', sf.relevant_count ?? 0, 'bg-emerald-100 text-emerald-800'],
      ['High Alerts', sf.high_alert_count ?? 0, 'bg-rose-100 text-rose-800'],
      ['Noise Cut', sf.noise_filtered_out_count ?? 0, 'bg-slate-100 text-slate-600'],
    ].map(([lbl, val, cls]) => `<div class="rounded-lg p-1.5 ${{cls}}"><div class="text-[9.5px] uppercase font-bold opacity-80">${{lbl}}</div><div class="text-sm font-black">${{val}}</div></div>`).join('');
  }}

  const rows = (st.extracted && st.extracted.rows) || [];
  if (resEl && rows.length > 0) {{
    resEl.classList.remove('hidden');
    resEl.innerHTML = rows.slice(0, 8).map(r =>
      `<div class="text-[11px] bg-white border border-slate-200 rounded-lg px-2.5 py-1.5 flex flex-wrap justify-between gap-2">
         <span><strong>${{escHtml(r.doc_no || '-')}}</strong> &bull; ${{escHtml(r.doc_type || '-')}} &bull; ${{escHtml(r.reg_date || '-')}}</span>
         <span class="text-slate-600 truncate max-w-md">${{escHtml((r.parties || []).join(' / ') || r.property_description || '')}}</span>
       </div>`
    ).join('');
  }}

  const shots = st.proof_screenshots || [];
  if (shotsEl && shots.length > 0) {{
    shotsEl.classList.remove('hidden');
    shotsEl.innerHTML = shots.map(s => {{
      const imgUrl = s.url || (s.path ? `/api/proof-image?path=${{encodeURIComponent(s.path)}}` : '');
      if (!imgUrl) return '';
      return `<a href="${{escHtml(imgUrl)}}" target="_blank" rel="noopener noreferrer" class="block bg-white border border-slate-200 rounded-lg p-1.5 hover:border-indigo-400">
        <img src="${{escHtml(imgUrl)}}" alt="${{escHtml(s.label || 'Proof')}}" class="w-full h-24 object-cover rounded border border-slate-100" />
        <div class="text-[10px] font-semibold text-slate-700 mt-1 truncate">${{escHtml(s.label || s.filename || 'Proof Screenshot')}}</div>
      </a>`;
    }}).join('');
  }}
}}

async function startIntegratedIgrWorkflow() {{
  const btn = document.getElementById('btn-integrated-igr');
  const yrSel = document.getElementById('igr-year-select');
  const modeSel = document.getElementById('igr-mode-select');
  const errEl = document.getElementById('igr-int-error');
  if (errEl) errEl.classList.add('hidden');
  const mode = (modeSel && modeSel.value) || 'igr';
  const searchYear = (yrSel && yrSel.value) || '';
  const checks = (ACTIVE_CASE && ACTIVE_CASE.verification_checks) || [];
  let idx = checks.findIndex(c => (c.check_name || '').toLowerCase().includes('index ii'));
  if (idx < 0) idx = 0;
  const checkName = (checks[idx] && checks[idx].check_name) || 'IGR Maharashtra Index II & Encumbrance Search (13 Yrs)';

  if (btn) {{
    btn.disabled = true;
    btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Launching Browser...';
  }}
  updateIgrIntegratedFromState({{ stage: 'launching', progress_pct: 15, status_text: 'Launching visible Chromium via IGR_VISIBLE_OCR bridge...' }});

  try {{
    const sp = Object.assign({{}}, (ACTIVE_CASE && ACTIVE_CASE.search_params) || {{}}, {{ search_year: searchYear }});
    const res = await fetch('/api/igr-integrated-start', {{
      method: 'POST',
      headers: {{ 'Content-Type': 'application/json' }},
      body: JSON.stringify({{ mode, search_year: searchYear, search_params: sp }})
    }});
    const out = await res.json();
    if (out && out.launched && out.token) {{
      updateIgrIntegratedFromState({{
        stage: 'prefilled',
        progress_pct: 45,
        status_text: out.message || 'Pre-filled in visible Chromium — enter CAPTCHA & click Search there.',
        fill_warning: out.warn || null,
      }});
      startIgrSessionWatcher(out.token, idx, checkName, out.url || 'https://freesearchigrservice.maharashtra.gov.in/');
    }} else {{
      updateIgrIntegratedFromState({{
        stage: 'error',
        progress_pct: 0,
        status_text: 'Browser did not launch.',
        error: (out && (out.message || out.error)) || 'Failed to launch visible Chromium.',
      }});
    }}
  }} catch (err) {{
    updateIgrIntegratedFromState({{
      stage: 'error',
      progress_pct: 0,
      status_text: 'Workflow launch failed safely.',
      error: err.message || String(err),
    }});
  }} finally {{
    if (btn) {{
      btn.disabled = false;
      btn.innerHTML = '<i class="fa-solid fa-browser"></i> Start Integrated IGR Search';
    }}
  }}
}}

let _IGR_AUTO_TIMER = null;

async function runIgrAutoStart(caseKey, searchParams, year, docNo, checkName, portalUrl) {{
  const statusDiv = document.getElementById('verify-status');
  if (statusDiv) statusDiv.innerHTML = '<i class="fa-solid fa-spinner fa-spin mr-1"></i> Zero-touch IGR starting...';
  try {{
    const res = await fetch('/api/igr-autostart', {{
      method: 'POST', headers: {{'Content-Type': 'application/json'}},
      body: JSON.stringify({{
        case_key: caseKey,
        search_params: searchParams || {{}},
        year: year || '2024',
        doc_no: docNo || ''
      }})
    }});
    const out = await res.json();
    if (!out.started) {{
      if (statusDiv) statusDiv.innerHTML = `<span class="text-rose-700">IGR start failed: ${{escHtml(out.error)}}</span>`;
      return;
    }}
    startIgrAutoWatcher(caseKey);
  }} catch (e) {{
    if (statusDiv) statusDiv.innerHTML = `<span class="text-rose-700">IGR start error: ${{escHtml(e.message)}}</span>`;
  }}
}}

function startIgrAutoWatcher(caseKey) {{
  if (_IGR_AUTO_TIMER) clearInterval(_IGR_AUTO_TIMER);
  const statusDiv = document.getElementById('verify-status');
  const pollOnce = async () => {{
    try {{
      const res = await fetch(`/api/igr-auto-status/${{encodeURIComponent(caseKey)}}`);
      const s = await res.json();
      if (statusDiv && s.stage) {{
        if (!s.done) {{
          statusDiv.innerHTML = `<i class="fa-solid fa-spinner fa-spin mr-1"></i> IGR: <strong>${{escHtml(s.stage)}}</strong> — ${{escHtml(s.detail || '')}}`;
        }} else if (s.success) {{
          statusDiv.innerHTML = `<span class="text-emerald-800 font-semibold"><i class="fa-solid fa-circle-check mr-1"></i> Zero-touch IGR done — verdict: <strong>${{escHtml(s.verdict || '')}}</strong></span>`;
          clearInterval(_IGR_AUTO_TIMER);
        }} else {{
          statusDiv.innerHTML = `<span class="text-rose-700 font-semibold">IGR failed — ${{escHtml(s.error || 'unknown')}}</span>`;
          clearInterval(_IGR_AUTO_TIMER);
        }}
      }}
    }} catch (e) {{}}
  }};
  pollOnce();
  _IGR_AUTO_TIMER = setInterval(pollOnce, 1500);
}}
function startIgrSessionWatcher(token, idx, checkName, portalUrl) {{
  if (_IGR_POLL_TIMER) clearInterval(_IGR_POLL_TIMER);
  let appliedSig = '';
  const pollOnce = async () => {{
    try {{
      const res = await fetch(`/api/igr-session-status/${{encodeURIComponent(token)}}`);
      const st = await res.json();
      updateIgrIntegratedFromState(st);
      const cardMsg = document.getElementById(`card-msg-${{idx}}`);
      const statusDiv = document.getElementById('verify-status');
      if (st.stage === 'closed' || st.stage === 'error') {{
        stopIgrSessionWatcher();
        if (cardMsg && st.stage === 'closed') {{
          cardMsg.className = 'mt-2 text-[11px] px-2.5 py-1.5 rounded border bg-slate-50 border-slate-200 text-slate-600';
          cardMsg.innerHTML = `<i class="fa-solid fa-circle-info mr-1"></i> Chrome portal window closed. Re-open anytime or enter observed result below.`;
        }}
        return;
      }}
      if (st.stage === 'prefilled' && cardMsg) {{
        let retryNote = cardMsg.querySelector('[data-igr-captcha-retry]');
        if (st.captcha_status === 'retry' && !retryNote) {{
          retryNote = document.createElement('div');
          retryNote.setAttribute('data-igr-captcha-retry', '');
          retryNote.setAttribute('role', 'status');
          retryNote.className = 'mt-1 text-amber-900 font-semibold';
          retryNote.textContent = 'IGR rejected the CAPTCHA. Enter the code currently shown in Chrome and click Search again.';
          cardMsg.append(retryNote);
        }} else if (st.captcha_status !== 'retry' && retryNote) {{
          retryNote.remove();
        }}
      }} else if (st.stage === 'extracting' && cardMsg) {{
        cardMsg.className = 'mt-2 text-[11px] px-2.5 py-1.5 rounded border bg-indigo-50 border-indigo-200 text-indigo-900 font-medium';
        cardMsg.innerHTML = `<i class="fa-solid fa-spinner fa-spin mr-1"></i> Search submitted! Scraping IGR grid &amp; Index-II details...`;
      }} else if (st.stage === 'extracted') {{
        const ext = st.extracted || {{}};
        const comp = st.comparison || {{}};
        const curSig = `${{token}}:${{(ext.rows || []).length}}:${{(ext.index2_records || []).length}}:${{comp.summary || ''}}`;
        if (curSig === appliedSig) return;
        appliedSig = curSig;
        const fmtEl = document.getElementById('report-format-select');
        const applyRes = await fetch('/api/apply-igr-session', {{
          method: 'POST',
          headers: {{ 'Content-Type': 'application/json' }},
          body: JSON.stringify({{
            token,
            doc_key: ACTIVE_CASE.doc_key,
            case_key: ACTIVE_CASE.case_key,
            pdf_path: ACTIVE_CASE.pdf_path,
            report_format: fmtEl ? fmtEl.value : 'sbi',
            check_name: checkName,
            evidence_url: portalUrl
          }})
        }});
        const updated = await applyRes.json();
        if (updated && updated.success) {{
          _IGR_LAST_EXTRACTED = renderIgrLiveResultHtml(updated.igr_comparison, updated.igr_extracted, updated.log_files, updated.download_url);
          applyPayloadToUI(updated);
          const repTabBtn = document.getElementById('tbtn-tab-report');
          if (repTabBtn) repTabBtn.innerHTML = '<i class="fa-solid fa-file-contract mr-1.5"></i>2. Final SBI Report <span class="ml-1 px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800 text-[10px]">Updated ✓</span>';
          if (statusDiv) {{
            statusDiv.dataset.userAction = '1';
            statusDiv.innerHTML = `<span class="text-emerald-800 font-semibold">Live IGR results auto-extracted &amp; added into Final SBI Report and Word (.docx)!</span>` + _IGR_LAST_EXTRACTED;
          }}
        }}
      }}
    }} catch (e) {{}}
  }};
  _IGR_POLL_TIMER = setInterval(pollOnce, 2000);
}}

async function openPrefilledPortal(idx, kind, fallbackUrl, checkName) {{
  const statusDiv = document.getElementById('verify-status');
  const cardMsg = document.getElementById(`card-msg-${{idx}}`);
  const btn = document.getElementById(`prefill-btn-${{idx}}`);
  const formEl = document.getElementById(`manual-form-${{idx}}`);

  const sp = ACTIVE_CASE.search_params || {{}};
  const copyVal = (kind === 'gras') ? (sp.gras_grn || '')
    : (kind === 'ecourts') ? (sp.party_name || '')
    : (kind === 'igr') ? (sp.doc_no || sp.plot_no || '')
    : (kind === 'igr_property') ? (sp.plot_no || '')
    : (sp.rera_no || '');
  if (copyVal && navigator.clipboard && navigator.clipboard.writeText) {{
    navigator.clipboard.writeText(copyVal).catch(() => {{}});
  }}

  if (ACTIVE_CASE && ACTIVE_CASE.desktop_isolated) {{
    const opened = window.open(fallbackUrl, '_blank', 'noopener,noreferrer');
    const titleTxt = opened
      ? 'Opened portal in your browser tab! Click any chip below to copy:'
      : 'Click Open Direct Portal ↗ below to launch in browser tab:';
    const guideHtml = renderPortalCopyGuide(kind, fallbackUrl, titleTxt);
    if (statusDiv) statusDiv.innerHTML = guideHtml;
    if (cardMsg) {{
      cardMsg.className = 'mt-2 text-[11px] px-2.5 py-2 rounded border bg-indigo-50 border-indigo-200 text-indigo-950 font-medium';
      cardMsg.innerHTML = guideHtml;
      cardMsg.classList.remove('hidden');
    }}
    if (formEl) formEl.classList.remove('hidden');
    return;
  }}

  if (btn) {{
    btn.disabled = true;
    btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Opening Pre-Filled Chrome...';
  }}
  if (cardMsg) {{
    cardMsg.className = 'mt-2 text-[11px] px-2.5 py-1.5 rounded border bg-amber-50 border-amber-200 text-amber-900';
    cardMsg.innerHTML = `<i class="fa-solid fa-spinner fa-spin mr-1"></i> Opening Chrome window &amp; pre-filling portal fields...`;
    cardMsg.classList.remove('hidden');
  }}
  statusDiv.innerHTML = `<i class="fa-solid fa-spinner fa-spin mr-1"></i> Opening visible Chrome window pre-filled up to CAPTCHA (${{escHtml(kind.toUpperCase())}})...`;

  try {{
    const bankSel = document.getElementById(`gras-bank-select-${{idx}}`);
    const payloadParams = Object.assign({{}}, sp, {{ url: fallbackUrl }});
    if (kind === 'gras' && bankSel && bankSel.value) payloadParams.gras_bank = bankSel.value;
    const res = await fetch('/api/browser-open-prefilled', {{
      method: 'POST',
      headers: {{ 'Content-Type': 'application/json' }},
      body: JSON.stringify({{ portal_kind: kind, search_params: payloadParams }})
    }});
    const out = await res.json();
    if (out.launched) {{
      statusDiv.innerHTML = `<span class="text-indigo-800 font-semibold">${{escHtml(out.message)}}</span>`;
      if (cardMsg) {{
        const watchNote = out.watching ? `<div class="mt-1 text-[10px] text-indigo-700 font-semibold"><i class="fa-solid fa-radar mr-1"></i>Auto-Watcher Active: Solve CAPTCHA &amp; click Search in Chrome — results &amp; Index-II report will auto-update here.</div>` : '';
        cardMsg.className = 'mt-2 text-[11px] px-2.5 py-1.5 rounded border bg-emerald-50 border-emerald-200 text-emerald-900 font-medium';
        cardMsg.innerHTML = `<i class="fa-solid fa-check-circle mr-1"></i> ${{escHtml(out.message)}} <a href="${{escHtml(out.url || fallbackUrl)}}" target="_blank" rel="noopener noreferrer" class="underline font-bold ml-1">Open Direct Portal ↗</a>${{watchNote}}`;
      }}
      if (out.watching && out.token) {{
        startIgrSessionWatcher(out.token, idx, checkName || '', out.url || fallbackUrl);
      }}
      if (formEl) formEl.classList.remove('hidden');
    }} else {{
      const errTxt = out.message || out.error || 'Could not launch Chrome window';
      const directHtml = renderPortalCopyGuide(kind, out.url || fallbackUrl, errTxt);
      statusDiv.innerHTML = directHtml;
      if (cardMsg) {{
        cardMsg.className = 'mt-2 text-[11px] px-2.5 py-2 rounded border bg-amber-50 border-amber-200 text-amber-950';
        cardMsg.innerHTML = directHtml;
      }}
      if (formEl) formEl.classList.remove('hidden');
    }}
  }} catch (err) {{
    if (cardMsg) {{
      cardMsg.className = 'mt-2 text-[11px] px-2.5 py-1.5 rounded border bg-rose-50 border-rose-200 text-rose-900';
      cardMsg.innerHTML = `Error: ${{escHtml(err.message)}} — <a href="${{escHtml(fallbackUrl)}}" target="_blank" rel="noopener noreferrer" class="underline font-bold">Open Direct Portal ↗</a>`;
    }}
  }} finally {{
    if (btn) {{
      btn.disabled = false;
      btn.innerHTML = (ACTIVE_CASE && ACTIVE_CASE.desktop_isolated)
        ? '<i class="fa-solid fa-up-right-from-square"></i> Open Website + Copy Helper'
        : '<i class="fa-solid fa-up-right-from-square"></i> Auto-Fill Browser';
    }}
  }}
}}

async function savePortalResult(idx, checkName, portalUrl) {{
  const st = document.getElementById(`manual-form-${{idx}}-status`).value;
  const dt = document.getElementById(`manual-form-${{idx}}-details`).value.trim();
  if (!dt) {{ alert('Please enter the observed result from the portal before saving.'); return; }}
  const fmtEl = document.getElementById('report-format-select');
  const res = await fetch('/api/update-portal-check', {{
    method: 'POST',
    headers: {{ 'Content-Type': 'application/json' }},
    body: JSON.stringify({{
      doc_key: ACTIVE_CASE.doc_key,
      case_key: ACTIVE_CASE.case_key,
      pdf_path: ACTIVE_CASE.pdf_path,
      report_format: fmtEl ? fmtEl.value : 'sbi',
      check_name: checkName,
      status: st,
      details: dt,
      evidence_url: portalUrl || null
    }})
  }});
  const data = await res.json();
  if (data.success) {{
    applyPayloadToUI(data);
    document.getElementById('verify-status').innerHTML = `<span class="text-emerald-800 font-semibold">Saved (${{escHtml(st)}}) and refreshed both SBI DOCX &amp; Report Preview!</span>`;
  }} else {{
    alert('Save failed: ' + (data.error || 'Unknown error'));
  }}
}}

async function runIgrFilter() {{
  const btn = document.getElementById('btn-igr');
  btn.disabled = true;
  const res = await fetch('/api/igr-demo');
  const data = await res.json();
  document.getElementById('stat-total').innerText = data.total_raw_entries;
  document.getElementById('stat-rel').innerText = data.relevant_count;
  document.getElementById('stat-noise').innerText = data.noise_filtered_out_count;
  btn.innerHTML = `<i class="fa-solid fa-check"></i> Filter Complete (${{data.relevant_count}} actionable)`;
}}

const _autoWatchToggle = document.getElementById('auto-watch-toggle');
if (_autoWatchToggle) _autoWatchToggle.checked = localStorage.getItem('maha_auto_watch') !== '0';
applyPayloadToUI(ACTIVE_CASE);
renderWorkspaceTab();
renderPortalsDirectory();
</script>

<!-- DOCKED FLOATING CAPTCHA ALERT & LIVE ACTIVITY POPUP (DRAGGABLE & MINIMIZABLE) -->
<button type="button" id="autopilot-mini-pill" onclick="toggleSidePopupMinimize(false)" class="no-print hidden fixed right-4 bottom-4 z-50 px-3 py-2 rounded-full shadow-2xl border border-sky-400/60 bg-slate-950/95 text-sky-300 text-xs font-extrabold flex items-center gap-2 font-mono" style="box-shadow:0 0 18px rgba(56,189,248,0.3);">
  <span class="bot-dot"></span>
  <span id="mini-pill-txt">Autopilot Live</span>
</button>
<div id="autopilot-side-popup" class="no-print hidden fixed right-4 bottom-4 z-50 w-[305px] max-w-[92vw] rounded-xl shadow-2xl border border-sky-400/50 bg-slate-950/95 text-white p-3.5 space-y-2 bot-scan-card" style="backdrop-filter:blur(12px);box-shadow:0 0 28px rgba(14,165,233,0.28);">
  <div id="side-pop-drag" class="flex items-start justify-between gap-2 cursor-move select-none" title="Drag to move anywhere">
    <div class="flex items-center gap-2 min-w-0">
      <span id="side-pop-icon" class="w-7 h-7 rounded-full bg-amber-400 text-slate-950 flex items-center justify-center shrink-0">
        <i class="fa-solid fa-bell"></i>
      </span>
      <div class="min-w-0">
        <div id="side-pop-title" class="text-xs font-extrabold text-amber-300 uppercase tracking-wide truncate">Action Needed</div>
        <div id="side-pop-pct" class="text-[11px] text-sky-300 font-bold">0% Complete</div>
      </div>
    </div>
    <button type="button" onclick="toggleSidePopupMinimize(true)" class="text-slate-300 hover:text-white text-xs px-1.5 py-0.5 rounded bg-white/10" title="Minimize out of the way">
      &mdash;
    </button>
  </div>
  <div id="side-pop-msg" class="text-xs text-slate-100 leading-relaxed bg-white/10 rounded-lg p-2.5 border border-white/15">
    Waiting for CAPTCHA entry...
  </div>
  <div id="side-pop-preview-actions" class="hidden space-y-2"></div>
  <div id="side-pop-desktop-actions" class="flex flex-wrap gap-2">
    <button type="button" onclick="sendAutopilotControl('next')" class="btn btn-green flex-1" style="padding:6px 10px;font-size:11px;">
      <i class="fa-solid fa-forward-step"></i> Done / Next Portal &rarr;
    </button>
    <button type="button" onclick="sendAutopilotControl('stop')" class="btn btn-light" style="padding:6px 10px;font-size:11px;">Stop</button>
  </div>
</div>

<script>
let _AUTOPILOT_TOKEN = null;
let _AUTOPILOT_TIMER = null;
let _LAST_BEEP_SEQ = 0;
let _MAHA_AUDIO_CTX = null;
let _SIDE_POP_MINIMIZED = false;

function toggleSidePopupMinimize(min) {{
  _SIDE_POP_MINIMIZED = Boolean(min);
  const pop = document.getElementById('autopilot-side-popup');
  const pill = document.getElementById('autopilot-mini-pill');
  if (pop) pop.classList.toggle('hidden', _SIDE_POP_MINIMIZED);
  if (pill) pill.classList.toggle('hidden', !_SIDE_POP_MINIMIZED);
}}

(() => {{
  const hdr = document.getElementById('side-pop-drag');
  const pop = document.getElementById('autopilot-side-popup');
  if (!hdr || !pop) return;
  hdr.addEventListener('mousedown', (ev) => {{
    if (ev.target && ev.target.closest('button')) return;
    ev.preventDefault();
    const r = pop.getBoundingClientRect();
    const offX = ev.clientX - r.left;
    const offY = ev.clientY - r.top;
    const onMove = (m) => {{
      const nx = Math.max(6, Math.min(window.innerWidth - pop.offsetWidth - 6, m.clientX - offX));
      const ny = Math.max(6, Math.min(window.innerHeight - pop.offsetHeight - 6, m.clientY - offY));
      pop.style.left = nx + 'px';
      pop.style.top = ny + 'px';
      pop.style.right = 'auto';
      pop.style.bottom = 'auto';
    }};
    const onUp = () => {{
      document.removeEventListener('mousemove', onMove);
      document.removeEventListener('mouseup', onUp);
    }};
    document.addEventListener('mousemove', onMove);
    document.addEventListener('mouseup', onUp);
  }});
}})();

function unlockAutopilotAudio() {{
  try {{
    const Ctx = window.AudioContext || window.webkitAudioContext;
    if (!Ctx) return;
    if (!_MAHA_AUDIO_CTX) _MAHA_AUDIO_CTX = new Ctx();
    if (_MAHA_AUDIO_CTX.state === 'suspended') _MAHA_AUDIO_CTX.resume().catch(() => {{}});
  }} catch (e) {{}}
}}

function playAutopilotChime(kind) {{
  try {{
    unlockAutopilotAudio();
    const ctx = _MAHA_AUDIO_CTX;
    if (!ctx) return;
    const seq = (kind === 'done')
      ? [[880, 0, 0.14], [1108, 0.15, 0.14], [1318, 0.30, 0.25]]
      : [[880, 0, 0.15], [1175, 0.17, 0.24]];
    for (const [freq, startOff, dur] of seq) {{
      const osc = ctx.createOscillator();
      const gain = ctx.createGain();
      osc.type = 'sine';
      osc.frequency.value = freq;
      gain.gain.setValueAtTime(0.001, ctx.currentTime + startOff);
      gain.gain.exponentialRampToValueAtTime(0.16, ctx.currentTime + startOff + 0.02);
      gain.gain.exponentialRampToValueAtTime(0.001, ctx.currentTime + startOff + dur);
      osc.connect(gain);
      gain.connect(ctx.destination);
      osc.start(ctx.currentTime + startOff);
      osc.stop(ctx.currentTime + startOff + dur);
    }}
  }} catch (e) {{}}
}}

function renderAutopilotSnapshot(st) {{
  const card = document.getElementById('autopilot-live-card');
  if (!card || !st) return;
  card.classList.remove('hidden');

  const pct = Math.max(0, Math.min(100, Number(st.percent || 0)));
  document.getElementById('ap-percent-text').innerText = `${{pct}}%`;
  document.getElementById('ap-bar-fill').style.width = `${{pct}}%`;
  document.getElementById('ap-title').innerText = st.current_title || 'Live Watch-Mode Autopilot';
  document.getElementById('ap-detail').innerText = st.current_detail || '';

  const spin = document.getElementById('ap-spinner');
  if (spin) {{
    if (st.stage === 'completed') {{
      spin.className = 'w-9 h-9 rounded-full bg-emerald-500 text-white flex items-center justify-center shrink-0';
      spin.innerHTML = '<i class="fa-solid fa-check text-sm"></i>';
    }} else if (st.waiting_captcha) {{
      spin.className = 'w-9 h-9 rounded-full bg-amber-400 text-slate-950 flex items-center justify-center shrink-0 animate-pulse';
      spin.innerHTML = '<i class="fa-solid fa-bell text-sm"></i>';
    }} else if (st.error) {{
      spin.className = 'w-9 h-9 rounded-full bg-rose-600 text-white flex items-center justify-center shrink-0';
      spin.innerHTML = '<i class="fa-solid fa-triangle-exclamation text-sm"></i>';
    }} else {{
      spin.className = 'w-9 h-9 rounded-full bg-sky-500/20 border border-sky-400 text-sky-300 flex items-center justify-center shrink-0';
      spin.innerHTML = '<i class="fa-solid fa-robot fa-bounce text-sm"></i>';
    }}
  }}

  const steps = st.steps || [];
  const doneSteps = steps.filter(s => s.status === 'done' || s.status === 'warning');
  const remSteps = steps.filter(s => s.status !== 'done' && s.status !== 'warning');
  document.getElementById('ap-done-count').innerText = doneSteps.length;
  document.getElementById('ap-rem-count').innerText = remSteps.length;

  document.getElementById('ap-done-list').innerHTML = doneSteps.map(s => {{
    const isWarn = s.status === 'warning';
    return `<div class="px-2 py-1 rounded bg-white/5 border ${{isWarn ? 'border-amber-400/40' : 'border-emerald-400/30'}}">
      <div class="font-semibold ${{isWarn ? 'text-amber-300' : 'text-emerald-300'}}">${{isWarn ? '!' : '✓'}} ${{escHtml(s.title)}}</div>
      ${{s.summary ? `<div class="text-[10px] text-slate-300 truncate">${{escHtml(s.summary)}}</div>` : ''}}
    </div>`;
  }}).join('') || '<div class="text-slate-400">Starting first checks...</div>';

  document.getElementById('ap-queue-list').innerHTML = remSteps.map(s => {{
    const isCap = s.status === 'waiting_captcha';
    const isRun = s.status === 'running';
    const isDef = s.status === 'deferred' || s.status === 'unresolved';
    const cls = isCap ? 'border-amber-400 bg-amber-400/15 text-amber-200 font-bold'
      : (isRun ? 'border-sky-400 bg-sky-400/15 text-sky-200 font-bold'
      : (isDef ? 'border-orange-400/60 bg-orange-500/15 text-orange-200 font-semibold'
      : 'border-white/10 text-slate-300'));
    const ic = isCap ? '🔔 Waiting CAPTCHA' : (isRun ? '⚡ Running Now' : (s.status === 'unresolved' ? '⚠ Needs Attention' : (isDef ? '⏳ Queued to Retry' : '○ Queued')));
    return `<div class="px-2 py-1 rounded border ${{cls}} flex items-center justify-between gap-2">
      <div class="min-w-0">
        <div class="truncate">${{escHtml(s.title)}}</div>
        ${{s.summary ? `<div class="text-[10px] opacity-80 truncate">${{escHtml(s.summary)}}</div>` : ''}}
      </div>
      <span class="text-[10px] shrink-0">${{ic}}</span>
    </div>`;
  }}).join('') || '<div class="text-emerald-300 font-semibold">All queued steps finished!</div>';

  const doneCount = doneSteps.length;
  const remCount = remSteps.length;
  const pctLabel = `${{pct}}% Complete &bull; ${{doneCount}} done, ${{remCount}} left`;

  const pop = document.getElementById('autopilot-side-popup');
  const pill = document.getElementById('autopilot-mini-pill');
  const pillTxt = document.getElementById('mini-pill-txt');
  if (pillTxt) pillTxt.innerText = `${{st.waiting_captcha ? '🔔 CAPTCHA' : 'Autopilot'}} ${{pct}}%`;
  const defaultDesktopBtns = `
    <button type="button" onclick="sendAutopilotControl('refill')" class="btn btn-sky" style="padding:6px 9px;font-size:11px;" title="Re-fill portal inputs immediately">
      <i class="fa-solid fa-rotate"></i> Re-Fill
    </button>
    <button type="button" onclick="sendAutopilotControl('next')" class="btn btn-green flex-1" style="padding:6px 10px;font-size:11px;">
      <i class="fa-solid fa-forward-step"></i> Skip / Next Portal &rarr;
    </button>
    <button type="button" onclick="sendAutopilotControl('stop')" class="btn btn-light" style="padding:6px 10px;font-size:11px;">Stop</button>`;
  if (pop) {{
    const prevBox = document.getElementById('side-pop-preview-actions');
    const deskBox = document.getElementById('side-pop-desktop-actions');
    if (pill) pill.classList.toggle('hidden', !_SIDE_POP_MINIMIZED);
    if (st.stage === 'ask_user_unresolved') {{
      pop.classList.remove('hidden');
      pop.style.borderColor = '#FB923C';
      document.getElementById('side-pop-icon').className = 'w-7 h-7 rounded-full bg-orange-400 text-slate-950 flex items-center justify-center shrink-0 animate-bounce';
      document.getElementById('side-pop-icon').innerHTML = '<i class="fa-solid fa-circle-question"></i>';
      document.getElementById('side-pop-title').className = 'text-xs font-extrabold text-orange-300 uppercase tracking-wide truncate';
      document.getElementById('side-pop-title').innerText = st.alert_title || 'Unfinished Portals Remaining';
      document.getElementById('side-pop-pct').innerHTML = pctLabel;
      const uList = (st.unresolved_steps || []).map(x => `<li>&bull; ${{escHtml(x)}}</li>`).join('');
      document.getElementById('side-pop-msg').innerHTML = `<div>${{escHtml(st.alert_message || 'Some portals could not complete yet.')}}</div>${{uList ? `<ul class="mt-1.5 text-[11px] text-orange-200 space-y-0.5">${{uList}}</ul>` : ''}}`;
      prevBox.classList.add('hidden');
      if (deskBox.dataset.mode !== 'unresolved') {{
        deskBox.dataset.mode = 'unresolved';
        deskBox.innerHTML = `
          <button type="button" onclick="sendAutopilotControl('retry')" class="btn btn-amber flex-1" style="padding:6px 10px;font-size:11px;"><i class="fa-solid fa-rotate-right"></i> Retry Remaining Now</button>
          <button type="button" onclick="sendAutopilotControl('finalize')" class="btn btn-light" style="padding:6px 10px;font-size:11px;">Draft Anyway &rarr;</button>`;
      }}
      deskBox.classList.remove('hidden');
    }} else if (st.waiting_captcha || st.stage === 'preview_guided') {{
      pop.classList.remove('hidden');
      pop.style.borderColor = '#FBBF24';
      document.getElementById('side-pop-icon').className = 'w-7 h-7 rounded-full bg-amber-400 text-slate-950 flex items-center justify-center shrink-0 animate-bounce';
      document.getElementById('side-pop-icon').innerHTML = '<i class="fa-solid fa-bell"></i>';
      document.getElementById('side-pop-title').className = 'text-xs font-extrabold text-amber-300 uppercase tracking-wide truncate';
      document.getElementById('side-pop-title').innerText = st.alert_title || 'CAPTCHA Needed';
      document.getElementById('side-pop-pct').innerHTML = pctLabel;
      document.getElementById('side-pop-msg').innerText = st.alert_message || st.current_detail || 'Type CAPTCHA & click Search in Chrome.';

      if (st.desktop_isolated) {{
        deskBox.classList.add('hidden');
        prevBox.classList.remove('hidden');
        renderSidePopupPreviewQueue();
      }} else {{
        prevBox.classList.add('hidden');
        if (deskBox.dataset.mode !== 'waiting') {{
          deskBox.dataset.mode = 'waiting';
          deskBox.innerHTML = defaultDesktopBtns;
        }}
        deskBox.classList.remove('hidden');
      }}
    }} else if (st.stage === 'completed') {{
      pop.classList.remove('hidden');
      pop.style.borderColor = '#10B981';
      document.getElementById('side-pop-icon').className = 'w-7 h-7 rounded-full bg-emerald-500 text-white flex items-center justify-center shrink-0';
      document.getElementById('side-pop-icon').innerHTML = '<i class="fa-solid fa-check"></i>';
      document.getElementById('side-pop-title').className = 'text-xs font-extrabold text-emerald-300 uppercase tracking-wide truncate';
      document.getElementById('side-pop-title').innerText = '100% Complete — Report Ready';
      document.getElementById('side-pop-pct').innerHTML = `100% &bull; All ${{doneCount}} steps done`;
      document.getElementById('side-pop-msg').innerHTML = `All steps finished! <strong class="text-emerald-300">${{escHtml(st.report_filename || 'SBI Word Report')}}</strong> is ready for review.`;
      prevBox.classList.add('hidden');
      deskBox.innerHTML = `
        <button type="button" onclick="switchTab('tab-report')" class="btn btn-primary flex-1" style="padding:6px 10px;font-size:11px;"><i class="fa-solid fa-file-contract"></i> View Final Report</button>
        <a href="${{escHtml(st.download_url || '#')}}" class="btn btn-green" style="padding:6px 10px;font-size:11px;"><i class="fa-solid fa-file-word"></i> .docx</a>`;
      deskBox.classList.remove('hidden');
    }} else if (st.stage === 'stopped') {{
      pop.classList.remove('hidden');
      pop.style.borderColor = '#94A3B8';
      document.getElementById('side-pop-icon').className = 'w-7 h-7 rounded-full bg-slate-600 text-white flex items-center justify-center shrink-0';
      document.getElementById('side-pop-icon').innerHTML = '<i class="fa-solid fa-pause"></i>';
      document.getElementById('side-pop-title').className = 'text-xs font-extrabold text-slate-200 uppercase tracking-wide truncate';
      document.getElementById('side-pop-title').innerText = 'Autopilot Stopped — Portals Remaining';
      document.getElementById('side-pop-pct').innerHTML = pctLabel;
      document.getElementById('side-pop-msg').innerText = st.current_detail || 'Progress saved. Remaining portals stay pending.';
      prevBox.classList.add('hidden');
      deskBox.innerHTML = `
        <button type="button" onclick="startLiveWatchAutopilot(false)" class="btn btn-amber flex-1" style="padding:6px 10px;font-size:11px;"><i class="fa-solid fa-play"></i> Resume Remaining Steps</button>`;
      deskBox.classList.remove('hidden');
    }} else if (st.stage === 'error' || st.error) {{
      pop.classList.remove('hidden');
      pop.style.borderColor = '#F43F5E';
      document.getElementById('side-pop-icon').className = 'w-7 h-7 rounded-full bg-rose-600 text-white flex items-center justify-center shrink-0';
      document.getElementById('side-pop-icon').innerHTML = '<i class="fa-solid fa-rotate-right"></i>';
      document.getElementById('side-pop-title').className = 'text-xs font-extrabold text-rose-300 uppercase tracking-wide truncate';
      document.getElementById('side-pop-title').innerText = st.current_title || 'Autopilot Paused';
      document.getElementById('side-pop-pct').innerHTML = pctLabel;
      document.getElementById('side-pop-msg').innerText = st.error || st.current_detail || 'Temporary interruption occurred.';
      prevBox.classList.add('hidden');
      deskBox.innerHTML = `
        <button type="button" onclick="startLiveWatchAutopilot(false)" class="btn btn-amber flex-1" style="padding:6px 10px;font-size:11px;"><i class="fa-solid fa-rotate-right"></i> Retry Remaining Steps</button>`;
      deskBox.classList.remove('hidden');
    }} else {{
      pop.classList.remove('hidden');
      pop.style.borderColor = '#38BDF8';
      document.getElementById('side-pop-icon').className = 'w-7 h-7 rounded-full bg-sky-500 text-white flex items-center justify-center shrink-0';
      document.getElementById('side-pop-icon').innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i>';
      document.getElementById('side-pop-title').className = 'text-xs font-extrabold text-sky-300 uppercase tracking-wide truncate';
      document.getElementById('side-pop-title').innerText = st.current_title || 'Working Live...';
      document.getElementById('side-pop-pct').innerHTML = pctLabel;
      document.getElementById('side-pop-msg').innerText = st.current_detail || 'Running verification checks automatically...';
      prevBox.classList.add('hidden');
      if (st.desktop_isolated) {{
        deskBox.classList.add('hidden');
      }} else {{
        if (deskBox.dataset.mode !== 'working') {{
          deskBox.dataset.mode = 'working';
          deskBox.innerHTML = defaultDesktopBtns;
        }}
        deskBox.classList.remove('hidden');
      }}
    }}
    if (_SIDE_POP_MINIMIZED) pop.classList.add('hidden');
  }}
  const sbPct = document.getElementById('sidebar-ap-pct');
  if (sbPct) sbPct.innerText = `${{pct}}%`;

  if (st.beep_seq && Number(st.beep_seq) > _LAST_BEEP_SEQ) {{
    _LAST_BEEP_SEQ = Number(st.beep_seq);
    playAutopilotChime('captcha');
  }}
}}

function renderSidePopupPreviewQueue() {{
  const box = document.getElementById('side-pop-preview-actions');
  if (!box) return;
  const checks = (ACTIVE_CASE && ACTIVE_CASE.verification_checks) || [];
  const nextPending = checks.find(c => c.status === 'PENDING_CAPTCHA');
  if (!nextPending) {{
    box.innerHTML = `<div class="text-xs text-emerald-300 font-semibold">All CAPTCHA portals verified! <button type="button" onclick="switchTab('tab-report')" class="underline ml-1">Open Final Report &rarr;</button></div>`;
    return;
  }}
  const idx = checks.indexOf(nextPending);
  const kind = portalKindForCheck(nextPending.check_name);
  const url = (kind === 'igr_property') ? 'https://freesearchigrservice.maharashtra.gov.in/' : (nextPending.evidence_url || 'https://freesearchigrservice.maharashtra.gov.in/');
  const chips = portalTargetFields(kind).map(([k, v]) =>
    `<button type="button" onclick="copyPortalChip(this, '${{escHtml(v)}}', '${{escHtml(k)}}')" class="px-1.5 py-0.5 rounded bg-slate-800 border border-slate-600 text-[10px] text-amber-200 hover:bg-slate-700">${{escHtml(k)}}: <strong>${{escHtml(v)}}</strong></button>`
  ).join(' ');
  box.innerHTML = `
    <div class="text-[11px] font-bold text-white">Next Remaining Step: ${{escHtml(nextPending.check_name)}}</div>
    <div class="flex flex-wrap gap-1">${{chips}}</div>
    <div class="flex gap-1.5 pt-1">
      <button type="button" onclick="openPrefilledPortal(${{idx}}, '${{kind}}', '${{escHtml(url)}}', '${{escHtml(nextPending.check_name)}}')" class="btn btn-amber flex-1" style="padding:5px 8px;font-size:11px;"><i class="fa-solid fa-up-right-from-square"></i> Open Portal &amp; Copy</button>
      <button type="button" onclick="quickSaveSidePortal(${{idx}}, '${{escHtml(nextPending.check_name)}}', '${{escHtml(url)}}')" class="btn btn-green" style="padding:5px 8px;font-size:11px;">✓ Done &amp; Next &rarr;</button>
    </div>
    <input id="side-pop-note-input" type="text" placeholder="Optional note (default: Verified Clean on portal)" class="w-full px-2 py-1 rounded bg-slate-800 border border-slate-600 text-[11px] text-white placeholder-slate-400">
  `;
}}

async function quickSaveSidePortal(idx, checkName, url) {{
  const inp = document.getElementById('side-pop-note-input');
  const dt = (inp && inp.value.trim()) ? inp.value.trim() : `Verified clean in guided portal check (${{url}})`;
  const fmtEl = document.getElementById('report-format-select');
  const res = await fetch('/api/update-portal-check', {{
    method: 'POST',
    headers: {{ 'Content-Type': 'application/json' }},
    body: JSON.stringify({{
      doc_key: ACTIVE_CASE.doc_key,
      case_key: ACTIVE_CASE.case_key,
      pdf_path: ACTIVE_CASE.pdf_path,
      report_format: fmtEl ? fmtEl.value : 'sbi',
      check_name: checkName,
      status: 'VERIFIED',
      details: dt,
      evidence_url: url
    }})
  }});
  const data = await res.json();
  if (data && data.success) {{
    applyPayloadToUI(data);
    renderSidePopupPreviewQueue();
    const stillPending = (data.verification_checks || []).some(c => c.status === 'PENDING_CAPTCHA');
    if (!stillPending) {{
      playAutopilotChime('done');
      switchTab('tab-report');
    }} else {{
      playAutopilotChime('captcha');
    }}
  }}
}}

async function sendAutopilotControl(action) {{
  if (!_AUTOPILOT_TOKEN) return;
  const msgEl = document.getElementById('side-pop-msg');
  if (action === 'refill' && msgEl) {{
    msgEl.innerText = 'Re-filling current portal form fields...';
  }} else if (action === 'next' && msgEl) {{
    msgEl.innerText = 'Skipping current portal & jumping to next...';
  }} else if (action === 'stop' && msgEl) {{
    msgEl.innerText = 'Stopping Watch Mode cleanly...';
  }}
  const res = await fetch('/api/autopilot-control', {{
    method: 'POST',
    headers: {{ 'Content-Type': 'application/json' }},
    body: JSON.stringify({{ token: _AUTOPILOT_TOKEN, action }})
  }});
  try {{
    const j = await res.json();
    if (msgEl && !j.ok) {{
      msgEl.innerText = 'Control unavailable: ' + (j.error || 'session closed');
    }}
  }} catch (e) {{}}
}}

async function refreshActiveCaseSilently(caseKey, pdfPath, reportFormat) {{
  const res = await fetch('/api/load-case', {{
    method: 'POST',
    headers: {{ 'Content-Type': 'application/json' }},
    body: JSON.stringify({{ case_key: caseKey || ACTIVE_CASE.case_key, pdf_path: pdfPath !== undefined ? pdfPath : ACTIVE_CASE.pdf_path, report_format: reportFormat || 'sbi', live_api: true }})
  }});
  const data = await res.json();
  if (data && data.success) {{
    applyPayloadToUI(data);
    refreshWorkspace();
  }}
}}

let _INBOX_QUEUE = [];
let _ACTIVE_INBOX_REL = '';
let _INBOX_BATCH_TOTAL = 0;

function updateInboxBatchBanner() {{
  const bEl = document.getElementById('ap-batch-banner');
  const tEl = document.getElementById('ap-batch-text');
  if (!bEl || !tEl) return;
  if (_ACTIVE_INBOX_REL && _INBOX_BATCH_TOTAL > 1) {{
    const doneIdx = _INBOX_BATCH_TOTAL - _INBOX_QUEUE.length;
    bEl.classList.remove('hidden');
    tEl.innerHTML = `<i class="fa-solid fa-layer-group mr-1"></i>Batch Queue: Processing Case <strong>${{doneIdx}}/${{_INBOX_BATCH_TOTAL}}</strong> (${{escHtml(_ACTIVE_INBOX_REL)}}) &bull; ${{_INBOX_QUEUE.length}} remaining after this`;
  }} else {{
    bEl.classList.add('hidden');
  }}
}}

async function startInboxAutopilot(folderRel, isFromBatch) {{
  if (!isFromBatch) {{
    _INBOX_QUEUE = [];
    _INBOX_BATCH_TOTAL = 1;
  }}
  _ACTIVE_INBOX_REL = folderRel;
  updateInboxBatchBanner();
  unlockAutopilotAudio();
  switchTab('tab-verify');
  const fmtEl = document.getElementById('report-format-select');
  const fmt = fmtEl ? fmtEl.value : 'sbi';
  const res = await fetch('/api/inbox-start-case', {{
    method: 'POST',
    headers: {{ 'Content-Type': 'application/json' }},
    body: JSON.stringify({{
      folder_rel: folderRel,
      report_format: fmt,
      portal_mode: getPortalMode(),
    }}),
  }});
  const out = await res.json();
  if (out && out.success && out.token) {{
    _LAST_BEEP_SEQ = 0;
    handleAutopilotStartResult(out, out.case_key || 'upload', out.pdf_path, fmt);
  }} else {{
    _ACTIVE_INBOX_REL = '';
    updateInboxBatchBanner();
  }}
}}

function handleAutopilotStartResult(out, caseKey, pdfPath, reportFormat) {{
  if (out && out.done && out.snapshot) {{
    _AUTOPILOT_TOKEN = out.token;
    const apCard = document.getElementById('autopilot-live-card');
    if (apCard) {{
      apCard.classList.remove('hidden');
      apCard.scrollIntoView({{ behavior: 'smooth', block: 'nearest' }});
    }}
    renderAutopilotSnapshot(out.snapshot);
    if (out.case_payload && out.case_payload.success) {{
      applyPayloadToUI(out.case_payload);
      const statusDiv = document.getElementById('upload-status');
      if (statusDiv) {{
        const vCnt = (out.case_payload.verification_checks || []).filter(c => c.status === 'VERIFIED').length;
        statusDiv.innerHTML = `<div class="bg-emerald-50 border border-emerald-200 rounded-lg p-2.5 text-xs text-emerald-900 font-semibold"><i class="fa-solid fa-circle-check mr-1"></i> Phase 1 Complete (${{vCnt}} verified) &amp; Word Report Ready!</div>`;
      }}
    }}
    if (out.snapshot.stage === 'preview_guided') renderSidePopupPreviewQueue();
    return;
  }}
  startAutopilotPolling(out.token, caseKey, pdfPath, reportFormat);
}}

async function startBatchInboxQueue() {{
  await refreshWorkspace();
  const ready = (WORKSPACE.inbox_cases || []).filter(x => x.has_pdf && !x.completed).map(x => x.folder_rel);
  if (!ready.length) {{
    const stEl = document.getElementById('inbox-scan-status');
    if (stEl) stEl.innerHTML = '<span class="text-amber-300">No pending cases with PDFs in _INBOX. Drop folders &amp; click Scan first.</span>';
    return;
  }}
  _INBOX_QUEUE = ready.slice(1);
  _INBOX_BATCH_TOTAL = ready.length;
  await startInboxAutopilot(ready[0], true);
}}

function startAutopilotPolling(token, caseKey, pdfPath, reportFormat) {{
  _AUTOPILOT_TOKEN = token;
  if (_AUTOPILOT_TIMER) clearInterval(_AUTOPILOT_TIMER);
  const apCard = document.getElementById('autopilot-live-card');
  if (apCard) {{
    apCard.classList.remove('hidden');
    apCard.scrollIntoView({{ behavior: 'smooth', block: 'nearest' }});
  }}
  let refreshedPhase1 = false;
  const poll = async () => {{
    try {{
      const res = await fetch(`/api/autopilot-status/${{encodeURIComponent(token)}}`);
      const st = await res.json();
      renderAutopilotSnapshot(st);
      if ((st.stage === 'preview_guided' || st.stage === 'phase2_open') && !refreshedPhase1) {{
        refreshedPhase1 = true;
        await refreshActiveCaseSilently(caseKey, pdfPath, reportFormat);
        if (st.stage === 'preview_guided') renderSidePopupPreviewQueue();
      }}
      if (st.done) {{
        clearInterval(_AUTOPILOT_TIMER);
        _AUTOPILOT_TIMER = null;
        await refreshActiveCaseSilently(caseKey, pdfPath, reportFormat);
        if (st.final_report_ready) {{
          playAutopilotChime('done');
          if (_ACTIVE_INBOX_REL) {{
            const finishedRel = _ACTIVE_INBOX_REL;
            _ACTIVE_INBOX_REL = '';
            try {{
              const mRes = await fetch('/api/inbox-mark-done', {{
                method: 'POST',
                headers: {{ 'Content-Type': 'application/json' }},
                body: JSON.stringify({{ folder_rel: finishedRel }}),
              }});
              const mJson = await mRes.json();
              if (mJson && mJson.workspace) {{
                WORKSPACE = mJson.workspace;
                renderWorkspaceTab();
              }}
            }} catch (e) {{}}
            if (_INBOX_QUEUE.length > 0) {{
              const nextRel = _INBOX_QUEUE.shift();
              setTimeout(() => startInboxAutopilot(nextRel, true), 1500);
              return;
            }}
            updateInboxBatchBanner();
          }}
          switchTab('tab-report');
        }} else if (st.stage === 'preview_guided') {{
          renderSidePopupPreviewQueue();
        }}
      }}
    }} catch (e) {{}}
  }};
  poll();
  _AUTOPILOT_TIMER = setInterval(poll, 900);
}}

async function startUploadWithAutopilot(file) {{
  const statusDiv = document.getElementById('upload-status');
  statusDiv.classList.remove('hidden');
  statusDiv.innerHTML = `<div class="bg-sky-50 border border-sky-200 rounded-lg p-2.5 text-xs text-sky-900"><i class="fa-solid fa-robot fa-spin mr-1"></i> Progress: <strong id="sidebar-ap-pct">4%</strong> &mdash; Watch-Mode Autopilot for <strong>${{escHtml(file.name)}}</strong></div>`;
  switchTab('tab-verify');

  const formData = new FormData();
  formData.append('file', file);
  const fmtEl = document.getElementById('report-format-select');
  const fmt = fmtEl ? fmtEl.value : 'sbi';
  formData.append('report_format', fmt);
  formData.append('portal_mode', getPortalMode());
  const res = await fetch('/api/autopilot-start-upload', {{ method: 'POST', body: formData }});
  const out = await readJsonSafe(res);
  if (!out.success || !out.token) {{
    statusDiv.innerHTML = `<div class="bg-rose-50 border border-rose-200 rounded-lg p-2.5 text-xs text-rose-900">Autopilot start failed: ${{escHtml(out.error || 'Unknown error')}}</div>`;
    return;
  }}
  _LAST_BEEP_SEQ = 0;
  handleAutopilotStartResult(out, out.case_key || 'upload', out.pdf_path, fmt);
}}

async function startLiveWatchAutopilot(forceRecheck) {{
  unlockAutopilotAudio();
  const fmtEl = document.getElementById('report-format-select');
  const fmt = fmtEl ? fmtEl.value : 'sbi';
  switchTab('tab-verify');
  const res = await fetch('/api/autopilot-start', {{
    method: 'POST',
    headers: {{ 'Content-Type': 'application/json' }},
    body: JSON.stringify({{
      case_key: (ACTIVE_CASE && ACTIVE_CASE.case_key) || 'demo_primary',
      pdf_path: ACTIVE_CASE ? ACTIVE_CASE.pdf_path : null,
      report_format: fmt,
      force_recheck: Boolean(forceRecheck),
      portal_mode: getPortalMode(),
    }})
  }});
  const out = await readJsonSafe(res);
  if (out && out.success && out.token) {{
    _LAST_BEEP_SEQ = 0;
    handleAutopilotStartResult(out, out.case_key, out.pdf_path, fmt);
  }}
}}

async function refreshAiKeyBadge() {{
  try {{
    const r = await fetch('/api/settings');
    const st = await r.json();
    const dot = document.getElementById('ai-keys-dot');
    const btn = document.getElementById('ai-keys-btn');
    const activeExtras = [
      st.gemini_enabled ? 'Gemini' : '',
      st.openai_enabled ? 'ChatGPT' : '',
      st.anthropic_enabled ? 'Claude AI' : '',
      st.serper_configured ? 'Serper' : '',
      st.ecourts_configured ? 'eCourts API' : '',
      st.bhulekh_configured ? 'Bhulekh API' : '',
      st.kyc_configured ? 'KYC API' : '',
    ].filter(Boolean);
    if (dot) dot.className = activeExtras.length
      ? 'w-2 h-2 rounded-full bg-emerald-400 inline-block animate-pulse'
      : 'w-2 h-2 rounded-full bg-amber-400 inline-block';
    if (btn) btn.title = activeExtras.length
      ? `Active Paid APIs: ${{activeExtras.join(', ')}}`
      : 'Configure optional Gemini / ChatGPT / Claude & Self-Serve Paid APIs';
    const draftSel = document.getElementById('draft-review-provider');
    if (draftSel && !draftSel.dataset.userPicked && st.ai_review_provider) {{
      draftSel.value = st.ai_review_provider;
    }}
    return st;
  }} catch (e) {{ return {{}}; }}
}}

async function reviewAndFinalizeDraft() {{
  const btn = document.getElementById('review-finalize-btn');
  const stEl = document.getElementById('draft-review-status');
  const prov = document.getElementById('draft-review-provider')?.value || 'auto';
  const fmt = document.getElementById('report-format-select')?.value || ACTIVE_CASE.report_format || 'sbi';
  if (btn) btn.disabled = true;
  if (stEl) {{
    stEl.innerHTML = `<div class="p-2.5 rounded-lg bg-sky-50 border border-sky-200 text-sky-900"><i class="fa-solid fa-wand-magic-sparkles fa-spin mr-1.5"></i>Running AI cross-audit &amp; polishing Flow of Title + Final Title Opinion (${{escHtml(prov.toUpperCase())}})...</div>`;
  }}
  try {{
    const res = await fetch('/api/review-finalize-draft', {{
      method: 'POST',
      headers: {{ 'Content-Type': 'application/json' }},
      body: JSON.stringify({{
        case_key: ACTIVE_CASE.case_key || 'demo_primary',
        pdf_path: ACTIVE_CASE.pdf_path || null,
        report_format: fmt,
        review_provider: prov,
      }}),
    }});
    const out = await res.json();
    if (!res.ok || !out || !out.success) {{
      const errMsg = (out && out.error) || ('HTTP ' + res.status);
      if (stEl) stEl.innerHTML = `<div class="p-2.5 rounded-lg bg-rose-50 border border-rose-200 text-rose-900"><i class="fa-solid fa-triangle-exclamation mr-1"></i>${{escHtml(errMsg)}} &mdash; Open <strong>AI &amp; API Keys</strong> to add Gemini, ChatGPT, or Claude credentials.</div>`;
      return;
    }}
    applyPayloadToUI(out);
    const rv = out.review_result || {{}};
    const parts = [
      rv.flow_updated ? 'Flow of Title refined' : '',
      rv.opinion_updated ? 'Final Opinion finalized' : '',
    ].filter(Boolean).join(' + ') || 'Cross-audit completed';
    if (stEl) {{
      stEl.innerHTML = `<div class="p-2.5 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-900"><strong>&#10003; Draft Reviewed &amp; Finalized by ${{escHtml(rv.provider || 'AI')}} (${{escHtml(rv.model || '')}})</strong> &bull; Accuracy: <strong>${{rv.score || 95}}/100</strong> (${{escHtml(rv.verdict || 'VERIFIED')}}${{rv.cached ? ' &bull; Cached $0' : ''}}) &bull; ${{escHtml(parts)}}. Updated Word (.docx) is ready!</div>`;
    }}
  }} catch (err) {{
    if (stEl) stEl.innerHTML = `<div class="p-2.5 rounded-lg bg-rose-50 border border-rose-200 text-rose-900">Review failed: ${{escHtml(err.message)}}</div>`;
  }} finally {{
    if (btn) btn.disabled = false;
  }}
}}

async function openAiSettingsModal() {{
  const modal = document.getElementById('ai-settings-modal');
  if (!modal) return;
  modal.classList.remove('hidden');
  modal.style.display = 'flex';
  const stEl = document.getElementById('set-save-status');
  if (stEl) stEl.innerHTML = '';
  try {{
    const st = await refreshAiKeyBadge();
    const extSel = document.getElementById('set-extract-provider');
    if (extSel) extSel.value = st.ai_extract_provider || 'auto';
    const revSel = document.getElementById('set-review-provider');
    if (revSel) revSel.value = st.ai_review_provider || 'auto';
    const effSel = document.getElementById('set-efficiency-mode');
    if (effSel) effSel.value = st.ai_efficiency_mode || 'smart';
    const uStatsEl = document.getElementById('ai-usage-summary');
    if (uStatsEl) {{
      const us = st.ai_usage_stats || {{}};
      uStatsEl.innerText = `Paid Calls: ${{us.paid_calls || 0}} | Cache Hits ($0): ${{us.cache_hits || 0}} | Free-Skipped Portals/Passes: ${{us.skipped_free_hits || 0}} | Vision Pages Saved: ${{us.vision_pages_saved || 0}} | Est. Spend: $${{Number(us.estimated_usd || 0).toFixed(4)}}`;
    }}

    const antInp = document.getElementById('set-anthropic-key');
    if (antInp) {{ antInp.value = ''; antInp.placeholder = st.anthropic_configured ? `Saved: ${{st.anthropic_masked}} (paste new key to replace)` : 'sk-ant-api03-...'; }}
    const modSel = document.getElementById('set-anthropic-model');
    if (modSel && st.anthropic_model) modSel.value = st.anthropic_model;
    const enChk = document.getElementById('set-anthropic-enabled');
    if (enChk) enChk.checked = (st.anthropic_configured ? Boolean(st.anthropic_enabled) : true);
    const visChk = document.getElementById('set-anthropic-vision-enabled');
    if (visChk) visChk.checked = (st.anthropic_vision_enabled !== false);

    const oaInp = document.getElementById('set-openai-key');
    if (oaInp) {{ oaInp.value = ''; oaInp.placeholder = st.openai_configured ? `Saved: ${{st.openai_masked}} (paste new key to replace)` : 'sk-proj-...'; }}
    const oaSel = document.getElementById('set-openai-model');
    if (oaSel && st.openai_model) oaSel.value = st.openai_model;
    const oaEn = document.getElementById('set-openai-enabled');
    if (oaEn) oaEn.checked = (st.openai_configured ? Boolean(st.openai_enabled) : true);
    const oaVis = document.getElementById('set-openai-vision-enabled');
    if (oaVis) oaVis.checked = (st.openai_vision_enabled !== false);

    const gemInp = document.getElementById('set-gemini-key');
    if (gemInp) {{ gemInp.value = ''; gemInp.placeholder = st.gemini_configured ? `Saved: ${{st.gemini_masked}} (paste new key to replace)` : 'AIza...'; }}
    const gemSel = document.getElementById('set-gemini-model');
    if (gemSel && st.gemini_model) gemSel.value = st.gemini_model;
    const gemEn = document.getElementById('set-gemini-enabled');
    if (gemEn) gemEn.checked = (st.gemini_configured ? Boolean(st.gemini_enabled) : true);
    const gemVis = document.getElementById('set-gemini-vision-enabled');
    if (gemVis) gemVis.checked = (st.gemini_vision_enabled !== false);

    const serInp = document.getElementById('set-serper-key');
    if (serInp) {{ serInp.value = ''; serInp.placeholder = st.serper_configured ? `Saved: ${{st.serper_masked}}` : 'Optional Serper API key'; }}
    const ecUrl = document.getElementById('set-ecourts-url');
    if (ecUrl) ecUrl.value = st.ecourts_api_url || '';
    const ecKey = document.getElementById('set-ecourts-key');
    if (ecKey) {{ ecKey.value = ''; ecKey.placeholder = st.ecourts_configured ? `Saved: ${{st.ecourts_masked}}` : 'Optional eCourtsIndia / Surepass Bearer Key'; }}
    const bhUrl = document.getElementById('set-bhulekh-url');
    if (bhUrl) bhUrl.value = st.bhulekh_api_url || '';
    const bhKey = document.getElementById('set-bhulekh-key');
    if (bhKey) {{ bhKey.value = ''; bhKey.placeholder = st.bhulekh_configured ? `Saved: ${{st.bhulekh_masked}}` : 'Optional MahaBhulekh 7/12 API Token'; }}
    const kycUrl = document.getElementById('set-kyc-url');
    if (kycUrl) kycUrl.value = st.kyc_api_url || '';
    const kycInp = document.getElementById('set-kyc-key');
    if (kycInp) {{ kycInp.value = ''; kycInp.placeholder = st.kyc_configured ? `Saved: ${{st.kyc_masked}}` : 'Optional KYC Bearer / API Key'; }}
  }} catch (err) {{
    if (stEl) stEl.innerHTML = `<span class="text-rose-400">Could not load saved settings (${{escHtml(err.message)}}).</span>`;
  }}
}}

function closeAiSettingsModal() {{
  const modal = document.getElementById('ai-settings-modal');
  if (modal) {{
    modal.classList.add('hidden');
    modal.style.display = 'none';
  }}
}}

async function saveAiSettings() {{
  const stEl = document.getElementById('set-save-status');
  if (stEl) stEl.innerHTML = `<span class="text-sky-300"><i class="fa-solid fa-spinner fa-spin mr-1"></i>Saving configuration...</span>`;
  const payload = {{
    ai_extract_provider: document.getElementById('set-extract-provider')?.value || 'auto',
    ai_review_provider: document.getElementById('set-review-provider')?.value || 'auto',
    ai_efficiency_mode: document.getElementById('set-efficiency-mode')?.value || 'smart',
    anthropic_api_key: (document.getElementById('set-anthropic-key')?.value || '').trim(),
    anthropic_model: document.getElementById('set-anthropic-model')?.value || 'claude-sonnet-4-20250514',
    anthropic_enabled: Boolean(document.getElementById('set-anthropic-enabled')?.checked),
    anthropic_vision_enabled: Boolean(document.getElementById('set-anthropic-vision-enabled')?.checked),
    openai_api_key: (document.getElementById('set-openai-key')?.value || '').trim(),
    openai_model: document.getElementById('set-openai-model')?.value || 'gpt-4o',
    openai_enabled: Boolean(document.getElementById('set-openai-enabled')?.checked),
    openai_vision_enabled: Boolean(document.getElementById('set-openai-vision-enabled')?.checked),
    gemini_api_key: (document.getElementById('set-gemini-key')?.value || '').trim(),
    gemini_model: document.getElementById('set-gemini-model')?.value || 'gemini-2.5-flash',
    gemini_enabled: Boolean(document.getElementById('set-gemini-enabled')?.checked),
    gemini_vision_enabled: Boolean(document.getElementById('set-gemini-vision-enabled')?.checked),
    serper_api_key: (document.getElementById('set-serper-key')?.value || '').trim(),
    ecourts_api_url: (document.getElementById('set-ecourts-url')?.value || '').trim(),
    ecourts_api_key: (document.getElementById('set-ecourts-key')?.value || '').trim(),
    bhulekh_api_url: (document.getElementById('set-bhulekh-url')?.value || '').trim(),
    bhulekh_api_key: (document.getElementById('set-bhulekh-key')?.value || '').trim(),
    kyc_api_url: (document.getElementById('set-kyc-url')?.value || '').trim(),
    kyc_api_key: (document.getElementById('set-kyc-key')?.value || '').trim(),
  }};
  try {{
    const res = await fetch('/api/settings', {{
      method: 'POST',
      headers: {{ 'Content-Type': 'application/json' }},
      body: JSON.stringify(payload),
    }});
    const out = await res.json();
    if (res.ok && out && out.success) {{
      await refreshAiKeyBadge();
      const s = out.settings || {{}};
      const aiSummary = [
        s.gemini_enabled ? 'Gemini ✓' : '',
        s.openai_enabled ? 'ChatGPT ✓' : '',
        s.anthropic_enabled ? 'Claude ✓' : '',
      ].filter(Boolean).join(', ') || 'Free Mode';
      if (stEl) stEl.innerHTML = `<span class="text-emerald-400 font-semibold">Saved cleanly! AI: ${{escHtml(aiSummary)}} | Review: ${{escHtml((s.ai_review_provider || 'auto').toUpperCase())}} | eCourts API: ${{s.ecourts_configured ? 'SET ✓' : 'Off'}}</span>`;
      setTimeout(() => closeAiSettingsModal(), 950);
    }} else {{
      if (stEl) stEl.innerHTML = `<span class="text-rose-400">Save failed: ${{escHtml((out && out.error) || ('HTTP ' + res.status))}}</span>`;
    }}
  }} catch (err) {{
    if (stEl) stEl.innerHTML = `<span class="text-rose-400">Save request error: ${{escHtml(err.message)}}</span>`;
  }}
}}

async function testAiSettings() {{
  const stEl = document.getElementById('set-save-status');
  if (stEl) stEl.innerHTML = `<span class="text-sky-300"><i class="fa-solid fa-spinner fa-spin mr-1"></i>Testing saved API connections...</span>`;
  try {{
    const res = await fetch('/api/settings/test', {{ method: 'POST' }});
    const out = await res.json();
    const c = (out && out.connections) || {{}};
    const badges = Object.entries(c).filter(([_, v]) => v && v.configured).map(([k, v]) =>
      `<span class="inline-block px-2 py-0.5 rounded mr-1 mb-1 ${{v.ok ? 'bg-emerald-500/20 text-emerald-300 border border-emerald-400/40' : 'bg-rose-500/20 text-rose-300 border border-rose-400/40'}}">${{k.toUpperCase()}}: ${{escHtml(v.message || (v.ok ? 'OK' : 'Fail'))}}</span>`
    );
    if (stEl) stEl.innerHTML = badges.length ? badges.join('') : `<span class="text-slate-400">No paid keys saved yet. Paste key above and click Save &amp; Activate first.</span>`;
  }} catch (err) {{
    if (stEl) stEl.innerHTML = `<span class="text-rose-400">Test failed: ${{escHtml(err.message)}}</span>`;
  }}
}}

async function scanInboxDossiers() {{
  const stEl = document.getElementById('inbox-scan-status');
  if (stEl) stEl.innerHTML = `<span class="text-sky-300"><i class="fa-solid fa-spinner fa-spin mr-1"></i>Scanning _INBOX folders &amp; running Free + Paid APIs...</span>`;
  const fmtEl = document.getElementById('report-format-select');
  const res = await fetch('/api/inbox-scan', {{
    method: 'POST',
    headers: {{ 'Content-Type': 'application/json' }},
    body: JSON.stringify({{ report_format: fmtEl ? fmtEl.value : 'sbi' }}),
  }});
  const out = await res.json();
  if (out && out.success) {{
    if (out.workspace) WORKSPACE = out.workspace;
    renderWorkspaceTab();
    renderSidebar();
    const listHtml = (out.processed || []).map(p => `<span class="text-emerald-400 mr-2">&#10003; ${{escHtml(p.inbox_folder)}} (${{p.pending_portals.length}} CAPTCHA(s) left)</span>`).join('');
    if (stEl) stEl.innerHTML = `Processed: <strong>${{out.processed_count}}</strong> new | Already Ready: <strong>${{out.already_ready_count}}</strong> ${{listHtml}}`;
  }} else if (stEl) {{
    stEl.innerHTML = `<span class="text-rose-400">${{escHtml((out && out.error) || 'Inbox scan failed')}}</span>`;
  }}
}}

(function restoreUiPrefs() {{
  try {{
    const aw = localStorage.getItem('maha_auto_watch');
    const awEl = document.getElementById('auto-watch-toggle');
    if (awEl && aw !== null) awEl.checked = (aw === '1');
    const em = localStorage.getItem('maha_essential_mode');
    const emEl = document.getElementById('essential-mode-toggle');
    if (emEl && em !== null) emEl.checked = (em === '1');
  }} catch (e) {{}}
}})();
refreshAiKeyBadge();
</script>

<!-- MINIMALIST SCI-FI AI & EXTERNAL API PROVISION MODAL -->
<div id="ai-settings-modal" onclick="if(event.target===this) closeAiSettingsModal();" class="no-print hidden fixed inset-0 z-50 flex items-center justify-center bg-black/75 p-4" style="backdrop-filter:blur(6px);">
  <div class="ai-modal-card w-full max-w-2xl max-h-[90vh] overflow-y-auto rounded-2xl border border-sky-400/40 bg-slate-950 text-slate-100 p-5 space-y-4 shadow-2xl" style="box-shadow:0 0 36px rgba(56,189,248,0.22);">
    <div class="flex items-center justify-between border-b border-sky-500/20 pb-3">
      <div class="flex items-center gap-2.5">
        <div class="bot-orb" style="width:32px;height:32px;"><i class="fa-solid fa-brain text-xs"></i></div>
        <div>
          <h3 class="text-sm font-bold text-white m-0">AI Models (ChatGPT / Gemini / Claude) &amp; Verification APIs</h3>
          <p class="text-[11px] text-slate-400 m-0">Configure keys for extraction, OCR &amp; reviewing/finalizing drafts (stored locally)</p>
        </div>
      </div>
      <button type="button" onclick="closeAiSettingsModal()" class="text-slate-400 hover:text-white text-sm px-2 py-1 rounded bg-white/5">&times;</button>
    </div>

    <div class="space-y-3 text-xs">
      <div class="ai-modal-panel p-3 rounded-xl bg-slate-900/90 border border-sky-500/25 space-y-2.5">
        <div class="flex items-center justify-between flex-wrap gap-2">
          <span class="font-bold text-sky-300">1. Multi-AI Engines (Extraction, Vision OCR &amp; Draft Review / Finalizing)</span>
          <span class="text-[10.5px] text-slate-400">Auto-fails over if one key has $0 balance</span>
        </div>

        <div class="grid grid-cols-1 md:grid-cols-3 gap-2 bg-slate-950/70 border border-slate-800 rounded-lg p-2">
          <div>
            <label class="block text-[10.5px] text-slate-400 mb-1">Extraction &amp; Vision OCR AI</label>
            <select id="set-extract-provider" class="w-full px-2.5 py-1.5 rounded-lg bg-slate-950 border border-slate-700 text-slate-200 text-xs">
              <option value="auto">Auto (Claude &rarr; ChatGPT &rarr; Gemini)</option>
              <option value="anthropic">Anthropic Claude</option>
              <option value="openai">OpenAI ChatGPT</option>
              <option value="gemini">Google Gemini</option>
            </select>
          </div>
          <div>
            <label class="block text-[10.5px] text-slate-400 mb-1">Review &amp; Finalize Draft AI</label>
            <select id="set-review-provider" class="w-full px-2.5 py-1.5 rounded-lg bg-slate-950 border border-slate-700 text-slate-200 text-xs">
              <option value="auto">Auto (Gemini &rarr; ChatGPT &rarr; Claude)</option>
              <option value="gemini">Google Gemini (Recommended)</option>
              <option value="openai">OpenAI ChatGPT</option>
              <option value="anthropic">Anthropic Claude</option>
            </select>
          </div>
          <div>
            <label class="block text-[10.5px] text-slate-400 mb-1">Free-First Efficiency Mode</label>
            <select id="set-efficiency-mode" class="w-full px-2.5 py-1.5 rounded-lg bg-slate-950 border border-slate-700 text-emerald-300 text-xs" title="Covers max checks free locally; uses paid AI strictly for accuracy/gaps">
              <option value="smart">Smart Free-First (Recommended)</option>
              <option value="gaps_only">Gaps Only + Final Review (Min Cost)</option>
              <option value="full">Full Deep Audit + Vision</option>
            </select>
          </div>
        </div>
        <div id="ai-usage-summary" class="text-[10.5px] px-2.5 py-1.5 rounded-lg bg-emerald-950/40 border border-emerald-500/25 text-emerald-300">Paid Calls: 0 | Cache Hits ($0): 0 | Free-Skipped: 0 | Vision Pages Saved: 0</div>

        <div class="grid grid-cols-1 md:grid-cols-2 gap-2.5">
          <div class="p-2.5 rounded-lg bg-slate-950/80 border border-emerald-500/30 space-y-1.5">
            <div class="flex items-center justify-between gap-1">
              <span class="font-bold text-emerald-300">OpenAI ChatGPT API</span>
              <div class="flex items-center gap-2 text-[10.5px] text-slate-300">
                <label class="flex items-center gap-1 cursor-pointer"><input type="checkbox" id="set-openai-vision-enabled" checked> Vision</label>
                <label class="flex items-center gap-1 cursor-pointer"><input type="checkbox" id="set-openai-enabled" checked> On</label>
              </div>
            </div>
            <input id="set-openai-key" type="password" autocomplete="off" placeholder="sk-proj-..." class="w-full px-2.5 py-1.5 rounded-lg bg-slate-950 border border-slate-700 text-white text-xs">
            <select id="set-openai-model" class="w-full px-2.5 py-1 rounded-lg bg-slate-950 border border-slate-700 text-slate-200 text-xs">
              <option value="gpt-4o">GPT-4o (High Accuracy + Vision)</option>
              <option value="gpt-4.1">GPT-4.1 (Flagship Draft Review)</option>
              <option value="gpt-4o-mini">GPT-4o Mini (Lowest Cost)</option>
            </select>
          </div>

          <div class="p-2.5 rounded-lg bg-slate-950/80 border border-indigo-400/35 space-y-1.5">
            <div class="flex items-center justify-between gap-1">
              <span class="font-bold text-indigo-300">Google Gemini API</span>
              <div class="flex items-center gap-2 text-[10.5px] text-slate-300">
                <label class="flex items-center gap-1 cursor-pointer"><input type="checkbox" id="set-gemini-vision-enabled" checked> Vision</label>
                <label class="flex items-center gap-1 cursor-pointer"><input type="checkbox" id="set-gemini-enabled" checked> On</label>
              </div>
            </div>
            <input id="set-gemini-key" type="password" autocomplete="off" placeholder="AIza..." class="w-full px-2.5 py-1.5 rounded-lg bg-slate-950 border border-slate-700 text-white text-xs">
            <select id="set-gemini-model" class="w-full px-2.5 py-1 rounded-lg bg-slate-950 border border-slate-700 text-slate-200 text-xs">
              <option value="gemini-2.5-flash">Gemini 2.5 Flash (Fast + Free/Low Cost)</option>
              <option value="gemini-2.5-pro">Gemini 2.5 Pro (Deep Legal Review)</option>
              <option value="gemini-2.0-flash">Gemini 2.0 Flash</option>
            </select>
          </div>
        </div>

        <div class="p-2.5 rounded-lg bg-slate-950/80 border border-slate-700/80 space-y-1.5">
          <div class="flex items-center justify-between flex-wrap gap-2">
            <span class="font-bold text-sky-300">Anthropic Claude API</span>
            <div class="flex items-center gap-3 text-[11px] text-slate-300">
              <label class="flex items-center gap-1 cursor-pointer" title="Scan sparse/Marathi/handwritten pages &amp; PNG/JPG attachments with Claude Vision">
                <input type="checkbox" id="set-anthropic-vision-enabled" checked> Vision OCR
              </label>
              <label class="flex items-center gap-1 cursor-pointer">
                <input type="checkbox" id="set-anthropic-enabled" checked> Enable
              </label>
            </div>
          </div>
          <div class="grid grid-cols-1 md:grid-cols-2 gap-1.5">
            <input id="set-anthropic-key" type="password" autocomplete="off" placeholder="sk-ant-api03-..." class="w-full px-2.5 py-1.5 rounded-lg bg-slate-950 border border-slate-700 text-white text-xs">
            <select id="set-anthropic-model" class="w-full px-2.5 py-1.5 rounded-lg bg-slate-950 border border-slate-700 text-slate-200 text-xs">
              <option value="claude-sonnet-4-20250514">Claude Sonnet 4 (Highest Accuracy)</option>
              <option value="claude-3-7-sonnet-latest">Claude 3.7 Sonnet</option>
              <option value="claude-3-5-haiku-latest">Claude 3.5 Haiku (Lowest Cost)</option>
            </select>
          </div>
        </div>
      </div>

      <div class="ai-modal-panel p-3 rounded-xl bg-slate-900/70 border border-slate-700/70 space-y-2 max-h-48 overflow-y-auto">
        <div class="font-bold text-slate-200">2. Self-Serve Litigation, 7/12 Land &amp; Corporate KYC APIs (Auto-Skips CAPTCHAs)</div>
        <input id="set-serper-key" type="password" autocomplete="off" placeholder="Optional Serper API Key (Builder Fraud / NCLT Web Screening)" class="w-full px-3 py-1.5 rounded-lg bg-slate-950 border border-slate-700 text-white text-xs">
        <div class="grid grid-cols-1 md:grid-cols-2 gap-1.5">
          <input id="set-ecourts-url" type="text" placeholder="eCourts API URL (blank = eCourtsIndia default)" class="w-full px-2.5 py-1.5 rounded-lg bg-slate-950 border border-slate-700 text-white text-xs">
          <input id="set-ecourts-key" type="password" autocomplete="off" placeholder="eCourts API Key (auto-runs eCourts)" class="w-full px-2.5 py-1.5 rounded-lg bg-slate-950 border border-slate-700 text-white text-xs">
        </div>
        <div class="grid grid-cols-1 md:grid-cols-2 gap-1.5">
          <input id="set-bhulekh-url" type="text" placeholder="MahaBhulekh 7/12 API URL (Surepass / Gridlines)" class="w-full px-2.5 py-1.5 rounded-lg bg-slate-950 border border-slate-700 text-white text-xs">
          <input id="set-bhulekh-key" type="password" autocomplete="off" placeholder="Bhulekh 7/12 API Token (skips OTP)" class="w-full px-2.5 py-1.5 rounded-lg bg-slate-950 border border-slate-700 text-white text-xs">
        </div>
        <div class="grid grid-cols-1 md:grid-cols-2 gap-1.5">
          <input id="set-kyc-url" type="text" placeholder="Corporate/PAN KYC URL (Surepass / Karza)" class="w-full px-2.5 py-1.5 rounded-lg bg-slate-950 border border-slate-700 text-white text-xs">
          <input id="set-kyc-key" type="password" autocomplete="off" placeholder="KYC Bearer / API Key" class="w-full px-2.5 py-1.5 rounded-lg bg-slate-950 border border-slate-700 text-white text-xs">
        </div>
      </div>
    </div>

    <div id="set-save-status" class="text-xs min-h-[16px]"></div>
    <div class="flex justify-between items-center gap-2 pt-1 flex-wrap">
      <button type="button" onclick="testAiSettings()" class="btn btn-light"><i class="fa-solid fa-plug-circle-check"></i> Test Saved Keys</button>
      <div class="flex gap-2">
        <button type="button" onclick="closeAiSettingsModal()" class="btn btn-light">Cancel</button>
        <button type="button" onclick="saveAiSettings()" class="btn btn-primary"><i class="fa-solid fa-check"></i> Save &amp; Activate</button>
      </div>
    </div>
  </div>
</div>
</body>
</html>"""
    return html


if __name__ == "__main__":
    import uvicorn
    uvicorn.run("app:app", host="127.0.0.1", port=8000, reload=True)
