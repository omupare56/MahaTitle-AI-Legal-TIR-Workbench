"""
core/igr_visible_bridge.py
==========================
Zero-touch bridge between the FastAPI dashboard and IGR_VISIBLE_OCR.

Public API:
    run_igr_visible_for_case(case_key, sp, year, doc_no, status_file) -> dict
        Runs the full IGR workflow (opens browser, fills form, OCR-solves CAPTCHA,
        extracts grid, downloads Index-II, saves logs).
        Writes live progress to status_file (JSON) for dashboard polling.

    _build_params(sp, year, doc_no) -> dict       (helper, used by the above)
    _write_status(status_file, payload) -> None   (helper, used by the above)

This module assumes IGR_VISIBLE_OCR.run_visible_from_params exists and returns
the standard result dict (success / records / comparison / logs / screenshots).
"""

from __future__ import annotations

import datetime as _dt
import json
import os
import re
import time
from typing import Any

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUTPUT_DIR = os.path.join(BASE_DIR, "output")


# ---------------------------------------------------------------------------
# Status writer (atomic — dashboard polls while this writes)
# ---------------------------------------------------------------------------
def _write_status(status_file: str, payload: dict) -> None:
    try:
        os.makedirs(os.path.dirname(status_file), exist_ok=True)
        tmp = status_file + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)
        os.replace(tmp, status_file)
    except Exception:
        # Never let a status write kill the workflow
        pass


# ---------------------------------------------------------------------------
# Param mapping (sp from extracted PDF → IGR_VISIBLE_OCR params)
# ---------------------------------------------------------------------------
def _doc_no_numeric(raw: Any) -> str:
    """'TNN6-2385-2024' → '2385'; '18957' → '18957'."""
    if not raw:
        return ""
    s = str(raw).strip()
    if s.isdigit():
        return s
    m = re.search(r"(\d{2,6})", s)
    return m.group(1) if m else s


def _build_params(sp: dict, year: str, doc_no: str) -> dict:
    """Build the params dict that IGR_VISIBLE_OCR.run_visible_from_params expects."""
    district = (sp.get("district") or "").strip()
    sro_name = (sp.get("sro_name") or sp.get("taluka") or "").strip()

    # Build SRO candidate list — English + Devanagari + common spellings
    candidates: list[str] = []
    if sro_name:
        candidates.append(sro_name)
    extra = list(sp.get("sro_aliases") or [])
    candidates.extend(extra)

    if "Panvel" in sro_name or "panvel" in sro_name.lower():
        candidates += ["Panvel 4", "Joint S.R.Panvel 4", "Joint S.R. Panvel 4",
                       "पनवेल ४", "पणवेल ४", "पन्वेल ४"]
    if "Thane" in sro_name or "thane" in sro_name.lower():
        candidates += ["ठाणे", "ठाणे १", "ठाणे २"]

    return {
        "district": district,
        "sro_name": sro_name or "Panvel",
        "sro_candidates": [c for c in candidates if c],
        "year": str(year),
        "doc_no": _doc_no_numeric(doc_no),
        "plot_no": str(sp.get("plot_no") or ""),
        "flat_no": str(sp.get("flat_no") or ""),
        "sector_no": str(sp.get("sector_no") or ""),
        "doc_key": str(sp.get("doc_key") or ""),
    }


# ---------------------------------------------------------------------------
# Main entry point
# ---------------------------------------------------------------------------
def run_igr_visible_for_case(
    case_key: str,
    sp: dict,
    year: str,
    doc_no: str,
    status_file: str,
) -> dict:
    """
    Run the full IGR workflow for one case.

    Parameters
    ----------
    case_key    : str  — e.g. "gavhane", "TEST_CASE"
    sp          : dict — search_params from _build_case_payload / _case_json_payload
                         must contain at least: district, and either sro_name or taluka
    year        : str  — "2024" / "2026"
    doc_no      : str  — "18957" or "TNN6-2385-2024"
    status_file : str  — path to JSON status file polled by the dashboard

    Returns
    -------
    dict — {success, records, comparison, logs, screenshots, error, captcha_attempts}
    """
    # Initial status
    _write_status(status_file, {
        "case_key": case_key,
        "stage": "starting",
        "detail": "",
        "attempt": 0,
        "ts": time.time(),
        "error": None,
        "done": False,
        "success": False,
    })

    # Case-scoped evidence folder
    stamp = _dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    run_dir = os.path.join(OUTPUT_DIR, str(case_key), "igr_logs", stamp)
    os.makedirs(run_dir, exist_ok=True)

    # Build params
    params = _build_params(sp, year, doc_no)

    # Status callback — writes status file on every stage transition
    def _cb(s: dict):
        stage = s.get("stage", "")
        _write_status(status_file, {
            "case_key": case_key,
            "stage": stage,
            "detail": s.get("detail", ""),
            "attempt": s.get("attempt", 0),
            "ts": s.get("ts", time.time()),
            "error": s.get("detail") if stage == "error" else None,
            "done": stage == "done",
            "success": stage == "done",
        })

    # Import the module (lazy — the FastAPI app may start even if playwright isn't ready)
    try:
        from IGR_VISIBLE_OCR import run_visible_from_params
    except Exception as e:
        err = f"cannot import IGR_VISIBLE_OCR: {e}"
        _write_status(status_file, {
            "case_key": case_key,
            "stage": "error",
            "detail": err,
            "attempt": 0,
            "ts": time.time(),
            "error": err,
            "done": True,
            "success": False,
        })
        return {"success": False, "error": err}

    # Run the workflow
    try:
        result = run_visible_from_params(
            params=params,
            run_dir=run_dir,
            status_cb=_cb,
            enable_manual_captcha_fallback=True,
            manual_captcha_timeout_s=300,
        )
    except Exception as e:
        err = str(e)
        _write_status(status_file, {
            "case_key": case_key,
            "stage": "error",
            "detail": err,
            "attempt": 0,
            "ts": time.time(),
            "error": err,
            "done": True,
            "success": False,
        })
        return {"success": False, "error": err}

    # Persist verdict via existing verifier (best-effort)
    try:
        from core.verifier import save_manual_portal_override
        if result.get("success") and result.get("comparison"):
            comp = result["comparison"]
            save_manual_portal_override(
                doc_key=params.get("doc_key") or doc_no,
                check_name="IGR Maharashtra Index II & Encumbrance Search (13 Yrs)",
                status=comp.get("verdict", "UNKNOWN"),
                details=comp.get("summary", ""),
                source="freesearchigrservice.maharashtra.gov.in (IGR_VISIBLE_OCR)",
                evidence_url="https://freesearchigrservice.maharashtra.gov.in/",
                extra_data={
                    "igr_rows": (result.get("records") or [])[:25],
                    "log_files": result.get("logs") or {},
                    "screenshots": result.get("screenshots") or [],
                    "manual_captcha_used": result.get("manual_captcha_used", False),
                },
            )
    except Exception as e:
        result.setdefault("warnings", []).append(f"verifier persist failed: {e}")

    # Final status
    _write_status(status_file, {
        "case_key": case_key,
        "stage": "done" if result.get("success") else "error",
        "detail": (result.get("comparison") or {}).get("verdict", ""),
        "attempt": result.get("captcha_attempts", 0),
        "ts": time.time(),
        "error": result.get("error"),
        "done": True,
        "success": result.get("success", False),
        "verdict": (result.get("comparison") or {}).get("verdict", ""),
        "manual_captcha_used": result.get("manual_captcha_used", False),
    })

    return result


# ---------------------------------------------------------------------------
# Legacy compatibility shims
# ---------------------------------------------------------------------------
# The old bridge (before Task 7) exposed these functions. If anything in
# app.py still imports them (grep will tell us in Task 8), the imports won't
# break as long as the names exist. These are minimal stubs.

def map_search_params_to_igr_fields(params: dict) -> dict:
    """Legacy shim — returns the params dict expected by IGR_VISIBLE_OCR."""
    doc_no = params.get("doc_no") or ""
    reg_date = params.get("reg_date") or ""
    year = params.get("search_year") or ""
    if not year:
        m = re.search(r"\b(19\d{2}|20\d{2})\b", str(reg_date))
        if m:
            year = m.group(1)
        else:
            m2 = re.search(r"[-/](\d{4})\b", str(doc_no))
            year = m2.group(1) if m2 else "2024"
    return _build_params(params, str(year), str(doc_no))


def resolve_or_create_igr_case_paths(params: dict) -> dict:
    """Legacy shim — returns the case-scoped evidence paths."""
    case_key = str(params.get("case_key") or params.get("doc_key") or "UNKNOWN")
    case_dir = os.path.join(OUTPUT_DIR, case_key, "igr_logs")
    os.makedirs(case_dir, exist_ok=True)
    return {"case_dir": case_dir}


# Legacy no-op shims (kept so old imports in app.py don't break)
def prefill_doc_mode_with_visible_ocr(page, params):
    return (False, [], "use IGR_VISIBLE_OCR.run_visible_from_params instead")


def read_visible_portal_content_with_ocr(page, params=None):
    return []


def normalize_grid_rows_for_filter(rows):
    return rows or []


def filter_and_deduplicate_igr_results(rows, **kwargs):
    return rows or []


def persist_igr_visible_logs(*args, **kwargs):
    return None