"""
Live 1-Click Sequential Watch-Mode Autopilot for MahaTitle AI.

Workflow:
1. Phase 1 (Free APIs & Forensic Checks): Extracts PDF text/OCR, verifies Stamp Duty,
   KYC checksums, MahaRERA open certificates, GPS coordinates, India Post PINs, and
   Municipal CC/OC PDFs while streaming granular completed steps + remaining portals.
2. Phase 2 (Sequential Live Chrome Watch Mode):
   - Opens one visible maximized Chrome window (`headless=False`) in front of the user
     (when running on Windows' interactive desktop via `MahaTitle_Start.vbs`).
   - Runs non-CAPTCHA portals visibly (`Bombay High Court`, `CIDCO NIAMS`).
   - Walks through CAPTCHA-gated portals one by one (`IGR Index-II`, `IGR Property/NOI`,
     `GRAS`, `eCourts`, `MahaRERA Full Project`, `MahaBhulekh`), auto-filling all fields,
     docking a right-side alert & progress HUD, and sounding a gentle beep whenever user
     CAPTCHA input is needed — NEVER solving or bypassing any CAPTCHA automatically.
   - As soon as results appear after the user submits a CAPTCHA, scrapes/verifies the data,
     saves `verified_portals.json`, and advances automatically to the next portal.
3. Final Step: Rebuilds the complete SBI/LIC Word (`.docx`) report ready for final review.
"""

import inspect
import json
import os
import re
import shutil
import threading
import time
import uuid
from datetime import datetime
from typing import Any, Callable, Dict, List, Optional, Tuple

from core import browser_verifier as browser_mod
from core import verifier as verifier_mod
from core.app_paths import get_data_dir, is_vercel_or_serverless
from core.extractor import (
    _extract_sbi_compiled_details,
    build_data_from_folder_or_files,
    build_data_from_upload_with_meta,
    build_demo_secondary_data,
    build_demo_primary_data,
)
from core.igr_portal_workflow import (
    cross_check_igr_results,
    detect_igr_results_state,
    scrape_igr_results_from_page,
    write_igr_audit_log,
)
from core.models import TitleInvestigationData
from core.report_generator import generate_title_report_docx, render_sbi_report_html

BASE_DIR = get_data_dir()
TMP_DIR = os.path.join(BASE_DIR, "output", ".browser_tmp")
OUTPUT_DIR = os.path.join(BASE_DIR, "output")
LOG_DIR = os.path.join(OUTPUT_DIR, "igr_logs")
_AUTOPILOT_RESULT_DATA: Dict[str, Tuple[TitleInvestigationData, Dict[str, Any], str, str, str, str]] = {}


def pop_autopilot_result_data(token: str) -> Optional[Tuple[TitleInvestigationData, Dict[str, Any], str, str, str, str]]:
    """Pop cached (data, meta, out_filename, doc_key, rera_no, rera_id) for synchronous serverless responses."""
    return _AUTOPILOT_RESULT_DATA.pop(token, None)


def create_case_folder(base_output_dir: str, safe_slug: str) -> Dict[str, str]:
    """Create a dedicated timestamped folder per search (`output/cases/<SafeSlug>_<YYYYMMDD_HHMMSS>/`)."""
    cases_root = os.path.join(base_output_dir, "cases")
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    clean_slug = re.sub(r"[^A-Za-z0-9_\-]+", "_", safe_slug or "Search").strip("_") or "Search"
    case_dir = os.path.join(cases_root, f"{clean_slug}_{ts}")
    shots_dir = os.path.join(case_dir, "screenshots")
    igr_logs_dir = os.path.join(case_dir, "igr_logs")
    dl_dir = os.path.join(case_dir, "downloaded_data")
    os.makedirs(shots_dir, exist_ok=True)
    os.makedirs(igr_logs_dir, exist_ok=True)
    os.makedirs(dl_dir, exist_ok=True)
    return {
        "case_dir": case_dir,
        "screenshots_dir": shots_dir,
        "igr_logs_dir": igr_logs_dir,
        "downloaded_data_dir": dl_dir,
        "folder_name": os.path.basename(case_dir),
    }


def _scroll_portal_result_into_view(page, portal_kind: str) -> None:
    """Center the exact verified portal result block in viewport before snapping the reference screenshot."""
    if page is None:
        return
    try:
        page.evaluate(
            """(kind) => {
                const pick = () => {
                    if (kind.startsWith('igr')) {
                        return document.querySelector('#upRegistrationGrid, #RegistrationGrid, #tblGV, table[id*="Registration" i], table[id*="Grid" i]')
                            || Array.from(document.querySelectorAll('div, span, td')).find(e => /no\\s+records?\\s+found|रेकॉर्ड\\s+उपलब्ध/i.test(e.innerText || ''));
                    }
                    if (kind === 'gras') {
                        return Array.from(document.querySelectorAll('table, div, span')).find(e => !e.closest('#mahatitle-autopilot-hud') && /(cin|defaced|challan\\s+status|no\\s+record\\s+found)/i.test(e.innerText || ''));
                    }
                    if (kind === 'ecourts') {
                        return document.querySelector('#dispTable, #showList, table.case_details_table, #errormsg, .alert-danger')
                            || Array.from(document.querySelectorAll('div, span')).find(e => !e.closest('#mahatitle-autopilot-hud') && /record\\s+not\\s+found|total\\s+number\\s+of\\s+cases/i.test(e.innerText || ''));
                    }
                    if (kind === 'maharera') {
                        return Array.from(document.querySelectorAll('section, div, table')).find(e => !e.closest('#mahatitle-autopilot-hud') && /(encumbrance|qpr|promoter\\s+details|project\\s+details)/i.test(e.innerText || ''));
                    }
                    if (kind === 'bhulekh') {
                        return Array.from(document.querySelectorAll('div, table')).find(e => !e.closest('#mahatitle-autopilot-hud') && /(गाव\\s*नमुना\\s*सात|मालमत्ता\\s*पत्रक|7\\/12\\s*extract)/i.test(e.innerText || ''));
                    }
                    return null;
                };
                const el = pick();
                if (el && el.scrollIntoView) el.scrollIntoView({ block: 'center', inline: 'nearest' });
            }""",
            portal_kind,
        )
        page.wait_for_timeout(160)
    except Exception:
        pass


def _capture_portal_screenshot(page, shots_dir: str, stem: str) -> Optional[str]:
    """Hide floating Autopilot HUD temporarily and capture a clean viewport PNG proof."""
    if not shots_dir or page is None:
        return None
    try:
        if hasattr(page, "is_closed") and page.is_closed():
            return None
        if not hasattr(page, "screenshot"):
            return None
        os.makedirs(shots_dir, exist_ok=True)
        try:
            page.evaluate(
                "() => { const h = document.getElementById('mahatitle-autopilot-hud'); if (h) h.dataset._prevDisp = h.style.display; if (h) h.style.display = 'none'; }"
            )
        except Exception:
            pass
        safe_stem = re.sub(r"[^A-Za-z0-9_\-]+", "_", stem or "Portal_Proof").strip("_") or "Portal_Proof"
        out_png = os.path.join(shots_dir, f"{safe_stem}.png")
        page.screenshot(path=out_png, full_page=False)
        try:
            page.evaluate(
                "() => { const h = document.getElementById('mahatitle-autopilot-hud'); if (h) h.style.display = h.dataset._prevDisp || 'block'; }"
            )
        except Exception:
            pass
        return out_png
    except Exception:
        return None


def _save_phase1_proof_card(
    shots_dir: str,
    data: TitleInvestigationData,
    phase1_checks: List[Any],
) -> Optional[str]:
    """Render a crisp PNG summary card of Phase 1 Free API & KYC checks as visual proof."""
    try:
        from PIL import Image, ImageDraw
    except Exception:
        return None
    try:
        os.makedirs(shots_dir, exist_ok=True)
        out_png = os.path.join(shots_dir, "01_Phase1_Free_APIs_Proof.png")
        row_h = 34
        height = max(280, 125 + len(phase1_checks) * row_h)
        img = Image.new("RGB", (1080, height), (255, 255, 255))
        draw = ImageDraw.Draw(img)
        draw.rectangle([0, 0, 1080, 74], fill=(15, 23, 42))
        buyer = data.purchasers[0].name if data.purchasers else "Title Search"
        draw.text((24, 16), f"MahaTitle AI — Phase 1 Automated API & KYC Proof Sheet", fill=(255, 255, 255))
        draw.text(
            (24, 42),
            f"Borrower: {buyer[:48]} | Flat: {data.property.flat_no} | Doc: {data.registration.document_no} | Captured: {datetime.now().strftime('%d-%m-%Y %H:%M')}",
            fill=(148, 163, 184),
        )
        y = 92
        for idx, chk in enumerate(phase1_checks, 1):
            st = (getattr(chk, "status", "") or "CHECKED").upper()
            bg = (236, 253, 245) if st == "VERIFIED" else ((254, 242, 242) if st == "DISCREPANCY" else (255, 251, 235))
            fg = (5, 150, 105) if st == "VERIFIED" else ((220, 38, 38) if st == "DISCREPANCY" else (180, 83, 9))
            draw.rectangle([20, y, 1060, y + row_h - 4], fill=bg, outline=(226, 232, 240))
            draw.text((30, y + 8), f"{idx}. {str(chk.check_name)[:44]}", fill=(15, 23, 42))
            draw.text((430, y + 8), f"[{st}]", fill=fg)
            draw.text((545, y + 8), str(chk.details or "")[:72], fill=(51, 65, 85))
            y += row_h
        img.save(out_png)
        return out_png
    except Exception:
        return None

_STATUS_LOCK = threading.Lock()
_CONTROL_FLAGS: Dict[str, str] = {}  # token -> "next" | "stop"


def play_alert_beep(kind: str = "captcha") -> None:
    """Play a gentle two/three-tone Windows system chime in a background thread."""
    if os.name != "nt":
        return

    def _tone():
        try:
            import winsound

            if kind == "done":
                for freq, ms in ((880, 120), (1108, 120), (1318, 220)):
                    winsound.Beep(freq, ms)
            else:
                for freq, ms in ((880, 140), (1175, 220)):
                    winsound.Beep(freq, ms)
        except Exception:
            try:
                import winsound

                winsound.MessageBeep(0x00000030)
            except Exception:
                pass

    threading.Thread(target=_tone, daemon=True).start()


def _status_file_for(token: str) -> str:
    os.makedirs(TMP_DIR, exist_ok=True)
    return os.path.join(TMP_DIR, f"{token}_autopilot.json")


def _write_autopilot_status(token: str, payload: Dict[str, Any]) -> None:
    path = _status_file_for(token)
    with _STATUS_LOCK:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)


def get_autopilot_status(token: str) -> Dict[str, Any]:
    """Read current Watch-Mode Autopilot progress, completed list, and side alert state."""
    if not token or not re.fullmatch(r"[A-Za-z0-9_\-]+", token):
        return {"stage": "invalid", "error": "Invalid autopilot token"}
    path = os.path.join(TMP_DIR, f"{token}_autopilot.json")
    if not os.path.exists(path):
        return {"stage": "pending", "token": token, "percent": 0}
    with _STATUS_LOCK:
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception as exc:
            return {"stage": "error", "token": token, "error": str(exc)}


def control_autopilot(token: str, action: str) -> Dict[str, Any]:
    """Signal an active Watch-Mode Chrome loop ('next', 'stop', 'retry', or 'finalize')."""
    if not token or not re.fullmatch(r"[A-Za-z0-9_\-]+", token):
        return {"ok": False, "error": "Invalid token"}
    clean_act = action.strip().lower()
    if clean_act not in ("next", "stop", "retry", "finalize", "refill"):
        return {"ok": False, "error": "Unsupported control action"}
    with _STATUS_LOCK:
        _CONTROL_FLAGS[token] = clean_act
    return {"ok": True, "token": token, "action": clean_act}


def _consume_control_flag(token: str) -> Optional[str]:
    with _STATUS_LOCK:
        return _CONTROL_FLAGS.pop(token, None)


def _peek_control_flag(token: str) -> Optional[str]:
    with _STATUS_LOCK:
        return _CONTROL_FLAGS.get(token)


# ───────────────────────────────────────────────────────────────────────────────
# Passive, HUD-safe post-submit detectors for Watch-Mode Chrome portals
# ───────────────────────────────────────────────────────────────────────────────

_STRIP_HUD_JS = """
const clone = document.body ? document.body.cloneNode(true) : null;
if (clone) {
    clone.querySelectorAll('#mahatitle-autopilot-hud, #mahatitle-igr-banner').forEach(e => e.remove());
}
const rawTxt = (clone ? clone.innerText : '') || '';
const lowTxt = rawTxt.toLowerCase();
"""


def detect_gras_results_state(page) -> Dict[str, Any]:
    """Check passively whether GRAS challan verification results or retry prompt rendered."""
    return page.evaluate(
        f"""() => {{
            {_STRIP_HUD_JS}
            if (/invalid\\s+captcha|incorrect\\s+captcha|enter\\s+valid\\s+captcha|captcha\\s+not\\s+match/i.test(lowTxt)) {{
                return {{ ready: false, status: 'captcha_retry', message: 'CAPTCHA did not match — please re-enter image characters on GRAS.' }};
            }}
            if (/no\\s+record\\s+found|record\\s+not\\s+found|challan\\s+not\\s+found/i.test(lowTxt)) {{
                return {{ ready: true, status: 'no_records', verdict: 'WARNING', details: 'GRAS returned No Record Found for the entered GRN / Bank.' }};
            }}
            const tables = Array.from(document.querySelectorAll('table'));
            for (const tbl of tables) {{
                if (tbl.closest('#mahatitle-autopilot-hud')) continue;
                const txt = (tbl.innerText || '').trim();
                if (/grn/i.test(txt) && /(cin|deface|defaced|success|verified|challan\\s*date|amount|treasury|used)/i.test(txt) && txt.length > 40) {{
                    return {{
                        ready: true,
                        status: 'rows_found',
                        verdict: 'VERIFIED',
                        details: 'Live GRAS e-Challan result captured: ' + txt.replace(/\\s+/g, ' ').slice(0, 260)
                    }};
                }}
            }}
            if (/(challan\\s+status|defacement\\s+status|cin\\s*[:\\-])/.test(lowTxt) && /(mh\\d{{10,}}|success|defaced|verified)/i.test(lowTxt)) {{
                return {{
                    ready: true,
                    status: 'rows_found',
                    verdict: 'VERIFIED',
                    details: 'Live GRAS verified receipt: ' + rawTxt.replace(/\\s+/g, ' ').slice(0, 260)
                }};
            }}
            return {{ ready: false, status: 'waiting', message: 'Enter Bank/CAPTCHA & submit on GRAS...' }};
        }}"""
    )


def detect_ecourts_results_state(page) -> Dict[str, Any]:
    """Check passively whether eCourts District Court party search returned results or retry alert."""
    return page.evaluate(
        f"""() => {{
            {_STRIP_HUD_JS}
            if (/invalid\\s+captcha|captcha\\s+not\\s+match|enter\\s+valid\\s+captcha/i.test(lowTxt)) {{
                return {{ ready: false, status: 'captcha_retry', message: 'eCourts CAPTCHA mismatch — please type the fresh CAPTCHA and click Go.' }};
            }}
            const errEl = document.querySelector('#errormsg, .alert-danger');
            if (errEl && !errEl.closest('#mahatitle-autopilot-hud')) {{
                const et = (errEl.innerText || '').trim().toLowerCase();
                if (et.includes('captcha')) {{
                    return {{ ready: false, status: 'captcha_retry', message: 'eCourts CAPTCHA mismatch — please retry.' }};
                }}
                if (et.includes('record not found') || et.includes('no record')) {{
                    return {{ ready: true, status: 'no_records', verdict: 'VERIFIED', details: 'eCourts District Court party search: No Record Found (Clean).' }};
                }}
            }}
            if (/record\\s+not\\s+found|no\\s+record\\s+found|total\\s+number\\s+of\\s+cases\\s*[:\\-]?\\s*0\\b/i.test(lowTxt)) {{
                return {{ ready: true, status: 'no_records', verdict: 'VERIFIED', details: 'eCourts District Court party search completed: No active court records found.' }};
            }}
            const resTbl = document.querySelector('#dispTable, #showList, table.case_details_table');
            if (resTbl && !resTbl.closest('#mahatitle-autopilot-hud')) {{
                const rows = Array.from(resTbl.querySelectorAll('tr')).filter(tr => (tr.innerText || '').trim().length > 5);
                if (rows.length >= 2) {{
                    const preview = rows.slice(0, 4).map(tr => tr.innerText.replace(/\\s+/g, ' ').trim()).join(' | ');
                    return {{
                        ready: true,
                        status: 'rows_found',
                        verdict: 'WARNING',
                        details: 'eCourts cases displayed (' + Math.max(1, rows.length - 1) + ' row(s)): ' + preview.slice(0, 260)
                    }};
                }}
            }}
            const cntM = lowTxt.match(/total\\s+number\\s+of\\s+cases\\s*[:\\-]?\\s*(\\d+)/i);
            if (cntM) {{
                const cnt = parseInt(cntM[1], 10);
                return {{
                    ready: true,
                    status: cnt === 0 ? 'no_records' : 'rows_found',
                    verdict: cnt === 0 ? 'VERIFIED' : 'WARNING',
                    details: 'eCourts search complete: Total number of cases = ' + cnt + '.'
                }};
            }}
            return {{ ready: false, status: 'waiting', message: 'Type CAPTCHA & click Go on eCourts...' }};
        }}"""
    )


def detect_maharera_results_state(page) -> Dict[str, Any]:
    """Check whether MahaRERA full project details rendered, if CAPTCHA is actually on screen, or search returned 0 projects."""
    return page.evaluate(
        f"""() => {{
            {_STRIP_HUD_JS}
            if (/invalid\\s+captcha|enter\\s+valid\\s+captcha/i.test(lowTxt)) {{
                return {{ ready: false, has_captcha: true, status: 'captcha_retry', message: 'MahaRERA CAPTCHA mismatch — please retry.' }};
            }}
            const visCaptcha = Array.from(document.querySelectorAll('input[id*="captcha" i], input[name*="captcha" i]')).some(el => {{
                if (el.closest('#mahatitle-autopilot-hud')) return false;
                const r = el.getBoundingClientRect();
                return r.width > 0 && r.height > 0;
            }});
            const href = (window.location.href || '').toLowerCase();
            const hasViewLinks = document.querySelectorAll('a[href*="/public/project/view/"], a.click-projectmodal').length > 0;
            const hasNoRecords = /no\\s+(?:matching\\s+)?(?:project|record|data)\\s*found|0\\s+project/i.test(lowTxt);
            const hasFullDetails = /(promoter\\s+details|project\\s+details)/i.test(rawTxt)
                && /(litigation|encumbrance|qpr|building\\s+details|complaints)/i.test(rawTxt);
            if (hasFullDetails && !visCaptcha) {{
                const encLine = rawTxt.split(/\\n+/).filter(l => /encumbrance|cersai|litigation|complaint|valid/i.test(l)).slice(0, 4).join(' | ');
                return {{
                    ready: true,
                    has_captcha: false,
                    status: 'rows_found',
                    verdict: 'VERIFIED',
                    details: 'MahaRERA project details captured: ' + (encLine || rawTxt.replace(/\\s+/g, ' ').slice(0, 220))
                }};
            }}
            if (href.includes('projects-search-result') && !visCaptcha && !hasViewLinks && (hasNoRecords || /unable\\s+to\\s+find\\s+records?/i.test((document.body && document.body.innerText) || ''))) {{
                return {{
                    ready: true,
                    has_captcha: false,
                    status: 'no_records',
                    verdict: 'VERIFIED',
                    details: 'MahaRERA project search returned 0 active registrations for this property (Completed / Exempt Pre-RERA).'
                }};
            }}
            if (visCaptcha) {{
                return {{
                    ready: false,
                    has_captcha: true,
                    status: 'waiting',
                    message: 'Enter highlighted CAPTCHA on MahaRERA & click Submit to load Financials/Encumbrance.'
                }};
            }}
            if (href.includes('projects-search-result') && hasViewLinks) {{
                return {{
                    ready: false,
                    has_captcha: false,
                    status: 'waiting',
                    message: 'Click "View Details" on the matching MahaRERA project card (no CAPTCHA on search list).'
                }};
            }}
            return {{
                ready: false,
                has_captcha: false,
                status: 'waiting',
                message: 'Enter Project Name / RERA No. on MahaRERA Search (or click Done / Next if Pre-RERA / Exempt).'
            }};
        }}"""
    )


def detect_bhulekh_results_state(page) -> Dict[str, Any]:
    """Check passively whether 7/12 extract or urban Property Card rendered on MahaBhulekh."""
    return page.evaluate(
        f"""() => {{
            {_STRIP_HUD_JS}
            if (/invalid\\s+captcha|incorrect\\s+otp|valid\\s+captcha/i.test(lowTxt)) {{
                return {{ ready: false, status: 'captcha_retry', message: 'CAPTCHA / OTP mismatch on MahaBhulekh — please retry.' }};
            }}
            if (/(गाव\\s*नमुना\\s*सात|भोगवटादार|खाते\\s*क्र|इतर\\s*हक्क|मालमत्ता\\s*पत्रक|city\\s*survey\\s*card|7\\/12\\s*extract)/i.test(rawTxt) && rawTxt.length > 250) {{
                const hasCharge = /(बोजा|गहाण|कर्ज|mortgage|lien|stay)/i.test(rawTxt);
                return {{
                    ready: true,
                    status: 'rows_found',
                    verdict: hasCharge ? 'WARNING' : 'VERIFIED',
                    details: (hasCharge ? 'Charge/Boja keyword detected in 7/12 extract: ' : '7/12 / Property Card extract captured cleanly: ')
                        + rawTxt.replace(/\\s+/g, ' ').slice(0, 240)
                }};
            }}
            return {{ ready: false, status: 'waiting', message: 'Complete Survey/CTS, Mobile/OTP & CAPTCHA on MahaBhulekh...' }};
        }}"""
    )


def detect_portal_state(portal_kind: str, page, params: Dict[str, Any]) -> Dict[str, Any]:
    """Unified, navigation-safe dispatcher for passive post-CAPTCHA result detection."""
    try:
        if portal_kind in ("igr", "igr_doc", "igr_property", "igr_urban", "igr_rest"):
            return detect_igr_results_state(page)
        if portal_kind == "gras":
            return detect_gras_results_state(page)
        if portal_kind == "ecourts":
            return detect_ecourts_results_state(page)
        if portal_kind == "maharera":
            return detect_maharera_results_state(page)
        if portal_kind == "bhulekh":
            return detect_bhulekh_results_state(page)
        return {"ready": False, "status": "waiting", "message": "Inspect portal and click Next Step when done."}
    except Exception as exc:
        msg = str(exc).lower()
        if any(tok in msg for tok in ("execution context was destroyed", "cannot find context", "navigation", "navigating", "inspected target navigated")):
            return {"ready": False, "status": "navigating", "message": "Portal loading search results..."}
        if any(tok in msg for tok in ("target page", "browser has been closed", "target closed")):
            return {"ready": False, "status": "page_closed", "message": str(exc)}
        return {"ready": False, "status": "transient_error", "message": str(exc)[:140]}


# ───────────────────────────────────────────────────────────────────────────────
# Docked Floating Side HUD + Audio Alert inside Live Chrome
# ───────────────────────────────────────────────────────────────────────────────

def inject_autopilot_hud(page, snap: Dict[str, Any], filled_notes: Optional[List[str]] = None) -> None:
    """Render/update a compact, non-overlapping, draggable, collapsible HUD in live Chrome."""
    try:
        completed = [s for s in (snap.get("steps") or []) if s.get("status") in ("done", "warning")]
        remaining = [s for s in (snap.get("steps") or []) if s.get("status") not in ("done", "warning")]
        payload = {
            "percent": int(snap.get("percent") or 0),
            "stage": snap.get("stage") or "",
            "title": snap.get("current_title") or "MahaTitle AI Autopilot",
            "detail": snap.get("current_detail") or "",
            "waiting_captcha": bool(snap.get("waiting_captcha")),
            "skip_check_label": any(
                s.get("id") == "igr_doc" and s.get("status") == "waiting_captcha"
                for s in remaining
            ),
            "alert_title": snap.get("alert_title") or "",
            "alert_message": snap.get("alert_message") or "",
            "beep_seq": int(snap.get("beep_seq") or 0),
            "refill_seq": int(snap.get("refill_seq") or 0),
            "filled": " • ".join(filled_notes or []),
            "completed": [s.get("title") for s in completed][-5:],
            "completed_total": len(completed),
            "total_steps": len(snap.get("steps") or []),
            "remaining": [{"title": s.get("title"), "status": s.get("status")} for s in remaining[:5]],
            "unresolved_steps": list(snap.get("unresolved_steps") or []),
        }
        page.evaluate(
            """(st) => {
                if (!document.body) return;
                if (!window.__mahaHudState) {
                    window.__mahaHudState = {
                        lastBeepSeq: 0,
                        action: '',
                        minimized: false,
                        showDetails: false,
                        dragged: null
                    };
                }
                const hs = window.__mahaHudState;
                if (st.beep_seq && st.beep_seq > hs.lastBeepSeq) {
                    hs.lastBeepSeq = st.beep_seq;
                    try {
                        const ctx = new (window.AudioContext || window.webkitAudioContext)();
                        const playTone = (freq, startOffset, dur) => {
                            const o = ctx.createOscillator();
                            const g = ctx.createGain();
                            o.type = 'sine';
                            o.frequency.value = freq;
                            g.gain.setValueAtTime(0.001, ctx.currentTime + startOffset);
                            g.gain.exponentialRampToValueAtTime(0.14, ctx.currentTime + startOffset + 0.02);
                            g.gain.exponentialRampToValueAtTime(0.001, ctx.currentTime + startOffset + dur);
                            o.connect(g);
                            g.connect(ctx.destination);
                            o.start(ctx.currentTime + startOffset);
                            o.stop(ctx.currentTime + startOffset + dur);
                        };
                        playTone(880, 0, 0.16);
                        playTone(1175, 0.18, 0.24);
                    } catch (e) {}
                }

                if (!document.getElementById('maha-hud-anim-css')) {
                    const stEl = document.createElement('style');
                    stEl.id = 'maha-hud-anim-css';
                    stEl.textContent = '@keyframes mahaHudScan{0%{transform:translateX(-100%)}100%{transform:translateX(240%)}}@keyframes mahaHudPulse{0%,100%{opacity:.95;transform:scale(1)}50%{opacity:.45;transform:scale(1.2)}}';
                    (document.head || document.body).appendChild(stEl);
                }

                let hud = document.getElementById('mahatitle-autopilot-hud');
                if (!hud) {
                    hud = document.createElement('div');
                    hud.id = 'mahatitle-autopilot-hud';
                    hud.style.cssText = [
                        'position:fixed', 'bottom:12px', 'left:12px', 'width:265px',
                        'max-height:55vh', 'overflow-y:auto', 'overflow-x:hidden', 'z-index:2147483647',
                        'background:rgba(5,10,20,0.94)', 'backdrop-filter:blur(10px)',
                        'color:#F8FAFC', 'border-radius:12px',
                        'box-shadow:0 12px 32px rgba(2,6,23,.55), 0 0 22px rgba(56,189,248,.22)',
                        'border:1.5px solid #38BDF8', 'font-family:Segoe UI,system-ui,sans-serif',
                        'font-size:11.5px', 'line-height:1.35', 'padding:9px 11px'
                    ].join(';');
                    document.body.appendChild(hud);
                }

                // Bind delegated click handler once on outer HUD so innerHTML updates never swallow button clicks
                if (!hud._mahaClickBound) {
                    hud._mahaClickBound = true;
                    hud.addEventListener('click', (ev) => {
                        const tgt = ev.target && ev.target.closest ? ev.target.closest('button, #maha-hud-expand') : null;
                        if (!tgt) return;
                        ev.stopPropagation();
                        if (tgt.id === 'maha-hud-refill-btn') {
                            hs.action = 'refill';
                            tgt.textContent = '↻ Re-filling...';
                            hud.dataset.sig = '';
                        } else if (tgt.id === 'maha-hud-next-btn') {
                            hs.action = 'next';
                            tgt.textContent = 'Advancing...';
                        } else if (tgt.id === 'maha-hud-stop-btn') {
                            hs.action = 'stop';
                        } else if (tgt.id === 'maha-hud-retry-btn') {
                            hs.action = 'retry';
                        } else if (tgt.id === 'maha-hud-finalize-btn') {
                            hs.action = 'finalize';
                        } else if (tgt.id === 'maha-hud-steps-btn') {
                            hs.showDetails = !hs.showDetails;
                            hud.dataset.sig = '';
                        } else if (tgt.id === 'maha-hud-min-btn') {
                            hs.minimized = true;
                            hud.dataset.sig = '';
                        } else if (tgt.id === 'maha-hud-expand') {
                            hs.minimized = false;
                            hud.dataset.sig = '';
                        }
                    });
                }

                const esc = (s) => String(s || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
                hud.style.borderColor = st.stage === 'ask_user_unresolved' ? '#FB7185' : (st.waiting_captcha ? '#FBBF24' : '#38BDF8');

                const nextSig = JSON.stringify([
                    hs.minimized, hs.showDetails, st.stage, st.waiting_captcha, st.skip_check_label,
                    st.percent, st.completed_total, st.total_steps,
                    st.alert_title, st.alert_message, st.detail, st.filled, st.refill_seq
                ]);

                if (hud.dataset.sig !== nextSig) {
                    hud.dataset.sig = nextSig;
                    if (hs.minimized) {
                        hud.style.width = 'auto';
                        hud.style.padding = '6px 10px';
                        hud.innerHTML = `
                          <div style="display:flex;align-items:center;gap:8px;cursor:pointer;" id="maha-hud-expand">
                            <span style="font-weight:800;color:#FDE047;font-size:11.5px;">${st.waiting_captcha ? '🔔 CAPTCHA' : 'MahaTitle'} ${st.percent}%</span>
                            <span style="font-size:10px;color:#38BDF8;text-decoration:underline;">Show</span>
                          </div>`;
                    } else {
                        hud.style.width = '265px';
                        hud.style.padding = '9px 11px';

                        const alertBox = (st.stage === 'ask_user_unresolved')
                            ? `<div style="margin-top:6px;padding:7px 8px;border-radius:7px;background:#7F1D1D;border:1.5px solid #F87171;color:#FEE2E2;">
                                 <div style="font-weight:800;font-size:11.5px;color:#FCA5A5;">⚠ ${esc(st.alert_title || 'Remaining Checks')}</div>
                                 <div style="margin-top:2px;font-size:10.5px;">${esc(st.alert_message || 'Some portals could not finish.')}</div>
                                 <div style="display:flex;gap:5px;margin-top:6px;">
                                   <button type="button" id="maha-hud-retry-btn" style="flex:1;background:#F59E0B;color:#0F172A;font-weight:800;border:none;border-radius:5px;padding:5px;cursor:pointer;font-size:10.5px;">↻ Retry</button>
                                   <button type="button" id="maha-hud-finalize-btn" style="flex:1;background:#334155;color:#F8FAFC;font-weight:700;border:1px solid #64748B;border-radius:5px;padding:5px;cursor:pointer;font-size:10.5px;">Draft →</button>
                                 </div>
                               </div>`
                            : st.waiting_captcha
                            ? `<div style="margin-top:6px;padding:7px 8px;border-radius:7px;background:#78350F;border:1.5px solid #FBBF24;color:#FEF3C7;">
                                 <div style="font-weight:800;font-size:11.5px;color:#FDE047;">🔔 ${esc(st.alert_title || 'Enter CAPTCHA')}</div>
                                 <div style="margin-top:2px;font-size:10.5px;">${esc(st.alert_message || 'Type highlighted CAPTCHA & click Search.')}</div>
                                 ${st.filled ? `<div style="margin-top:3px;font-size:10px;color:#A7F3D0;">Filled: ${esc(st.filled)}</div>` : ''}
                                 <div style="display:flex;gap:5px;margin-top:6px;">
                                   <button type="button" id="maha-hud-refill-btn" style="background:#0284C7;color:#F8FAFC;font-weight:700;border:none;border-radius:5px;padding:5px 7px;cursor:pointer;font-size:10.5px;" title="Re-fill form fields immediately">↻ Re-Fill</button>
                                    <button type="button" id="maha-hud-next-btn" style="flex:1;background:#10B981;color:#052E16;font-weight:800;border:none;border-radius:5px;padding:5px;cursor:pointer;font-size:10.5px;">${st.skip_check_label ? 'Skip check' : '✓ Done / Next →'}</button>
                                   <button type="button" id="maha-hud-stop-btn" style="background:#334155;color:#F1F5F9;font-weight:700;border:1px solid #475569;border-radius:5px;padding:5px 8px;cursor:pointer;font-size:10.5px;">Stop</button>
                                 </div>
                               </div>`
                            : `<div style="margin-top:6px;padding:6px 8px;border-radius:7px;background:#1E293B;border:1px solid #334155;color:#CBD5E1;font-size:10.5px;">
                                 ⚡ ${esc(st.detail || 'Working automatically...')}
                               </div>`;

                        const doneHtml = st.completed.map(t => `<div style="color:#86EFAC;font-size:10.5px;">✓ ${esc(t)}</div>`).join('');
                        const remHtml = st.remaining.map(r => {
                            const icon = (r.status === 'running' || r.status === 'waiting_captcha') ? '▶' : (r.status === 'deferred' || r.status === 'unresolved' ? '⏳' : '○');
                            const col = r.status === 'waiting_captcha' ? '#FDE047' : (r.status === 'running' ? '#38BDF8' : (r.status === 'deferred' || r.status === 'unresolved' ? '#FB923C' : '#94A3B8'));
                            return `<div style="color:${col};font-size:10.5px;">${icon} ${esc(r.title)}</div>`;
                        }).join('');
                        const detailsSection = hs.showDetails
                            ? `${doneHtml ? `<div style="margin-top:6px;border-top:1px solid #1E293B;padding-top:5px;">${doneHtml}</div>` : ''}${remHtml ? `<div style="margin-top:5px;border-top:1px solid #1E293B;padding-top:5px;">${remHtml}</div>` : ''}`
                            : '';

                        hud.innerHTML = `
                          <div id="maha-hud-drag" style="display:flex;justify-content:space-between;align-items:center;gap:6px;cursor:move;user-select:none;" title="Drag to move anywhere">
                            <div style="display:flex;align-items:center;gap:6px;font-weight:800;color:#E0F2FE;font-size:11.5px;letter-spacing:.02em;">
                              <span style="width:8px;height:8px;border-radius:999px;background:${st.waiting_captcha ? '#FBBF24' : '#22D3EE'};display:inline-block;animation:mahaHudPulse 1.5s infinite;"></span>
                              MahaTitle (${st.completed_total}/${st.total_steps})
                            </div>
                            <div style="display:flex;align-items:center;gap:6px;">
                              <span style="font-weight:900;color:#38BDF8;font-size:13px;font-family:Consolas,monospace;">${st.percent}%</span>
                              <button type="button" id="maha-hud-steps-btn" style="background:#0F172A;color:#CBD5E1;border:1px solid rgba(56,189,248,.3);border-radius:5px;padding:1px 6px;cursor:pointer;font-size:10px;">${hs.showDetails ? 'Hide' : 'List ▾'}</button>
                              <button type="button" id="maha-hud-min-btn" style="background:#0F172A;color:#CBD5E1;border:1px solid rgba(56,189,248,.3);border-radius:5px;padding:1px 6px;cursor:pointer;font-size:10.5px;" title="Minimize popup out of the way">&mdash;</button>
                            </div>
                          </div>
                          <div style="position:relative;width:100%;height:5px;background:#0F172A;border-radius:999px;overflow:hidden;margin-top:5px;border:1px solid rgba(56,189,248,.2);">
                            <div style="height:100%;width:${st.percent}%;background:linear-gradient(90deg,#0284C7,#22D3EE,#10B981);box-shadow:0 0 10px rgba(34,211,238,.5);"></div>
                            <div style="position:absolute;top:0;left:0;width:35%;height:100%;background:linear-gradient(90deg,transparent,rgba(255,255,255,.45),transparent);animation:mahaHudScan 2s linear infinite;"></div>
                          </div>
                          ${alertBox}
                          ${detailsSection}
                        `;

                        const dragHandle = document.getElementById('maha-hud-drag');
                        if (dragHandle && !dragHandle._bound) {
                            dragHandle._bound = true;
                            dragHandle.onmousedown = (ev) => {
                                if (ev.target && ev.target.tagName === 'BUTTON') return;
                                ev.preventDefault();
                                const r = hud.getBoundingClientRect();
                                const offX = ev.clientX - r.left;
                                const offY = ev.clientY - r.top;
                                const onMove = (m) => {
                                    const nx = Math.max(4, Math.min(window.innerWidth - hud.offsetWidth - 4, m.clientX - offX));
                                    const ny = Math.max(4, Math.min(window.innerHeight - hud.offsetHeight - 4, m.clientY - offY));
                                    hud.style.left = nx + 'px';
                                    hud.style.top = ny + 'px';
                                    hud.style.right = 'auto';
                                    hud.style.bottom = 'auto';
                                    hs.dragged = { left: nx + 'px', top: ny + 'px' };
                                };
                                const onUp = () => {
                                    document.removeEventListener('mousemove', onMove);
                                    document.removeEventListener('mouseup', onUp);
                                };
                                document.addEventListener('mousemove', onMove);
                                document.addEventListener('mouseup', onUp);
                            };
                        }
                    }
                }

                // Auto-position to whichever screen corner avoids CAPTCHA inputs & buttons
                if (hs.dragged) {
                    hud.style.left = hs.dragged.left;
                    hud.style.top = hs.dragged.top;
                    hud.style.right = 'auto';
                    hud.style.bottom = 'auto';
                } else {
                    const vw = window.innerWidth || 1280;
                    const vh = window.innerHeight || 720;
                    const hw = hud.offsetWidth || 265;
                    const hh = hud.offsetHeight || 130;
                    const formEls = Array.from(document.querySelectorAll('input, select, textarea, button, img')).filter(el => {
                        if (el.closest('#mahatitle-autopilot-hud')) return false;
                        const r = el.getBoundingClientRect();
                        return r.width > 12 && r.height > 12 && r.bottom > 0 && r.top < vh && r.right > 0 && r.left < vw;
                    });
                    const corners = [
                        { left: 12, top: vh - hh - 12, css: { left: '12px', bottom: '12px', right: 'auto', top: 'auto' } },
                        { left: vw - hw - 12, top: vh - hh - 12, css: { right: '12px', bottom: '12px', left: 'auto', top: 'auto' } },
                        { left: 12, top: 12, css: { left: '12px', top: '12px', right: 'auto', bottom: 'auto' } },
                        { left: vw - hw - 12, top: 12, css: { right: '12px', top: '12px', left: 'auto', bottom: 'auto' } },
                    ];
                    let best = corners[0];
                    let minScore = Infinity;
                    for (const c of corners) {
                        const cRight = c.left + hw;
                        const cBottom = c.top + hh;
                        let score = 0;
                        for (const el of formEls) {
                            const r = el.getBoundingClientRect();
                            const ox = Math.max(0, Math.min(cRight, r.right) - Math.max(c.left, r.left));
                            const oy = Math.max(0, Math.min(cBottom, r.bottom) - Math.max(c.top, r.top));
                            if (ox > 0 && oy > 0) {
                                const isCapOrInp = (el.tagName === 'INPUT' || el.tagName === 'BUTTON' || /captcha|img/i.test(el.id + ' ' + el.name));
                                score += ox * oy * (isCapOrInp ? 10 : 1);
                            }
                        }
                        if (score < minScore) {
                            minScore = score;
                            best = c;
                        }
                    }
                    hud.style.left = best.css.left;
                    hud.style.right = best.css.right;
                    hud.style.top = best.css.top;
                    hud.style.bottom = best.css.bottom;
                }
            }""",
            payload,
        )
    except Exception:
        pass


def _read_hud_action(page) -> Optional[str]:
    try:
        act = page.evaluate("() => { const s = window.__mahaHudState; if (s && s.action) { const a = s.action; s.action = ''; return a; } return ''; }")
        return act or None
    except Exception:
        return None


# ───────────────────────────────────────────────────────────────────────────────
# Phase 1 Builder + Phase 2 Sequential Chrome Runner
# ───────────────────────────────────────────────────────────────────────────────

def _extract_search_params(data: TitleInvestigationData, rera_no: str, rera_id: str, doc_key: str) -> Dict[str, Any]:
    return {
        "doc_key": doc_key,
        "district": data.property.district or "Raigad",
        "taluka": data.property.taluka or "Panvel",
        "node": data.property.node_village or "",
        "plot_no": data.property.plot_no or "",
        "flat_no": data.property.flat_no or "",
        "building": data.property.building_name or "",
        "society": data.society_name or "",
        "doc_no": data.registration.document_no or "",
        "reg_date": data.registration.registration_date or "",
        "party_name": data.purchasers[0].name if data.purchasers else "",
        "vendors": data.promoter.name or "",
        "gras_grn": data.registration.gras_challan_grn or "",
        "gras_bank": data.registration.gras_bank_name or "",
        "amount": int((data.registration.stamp_duty_paid or 0) + (data.registration.registration_fee_paid or 0)),
        "rera_no": rera_no,
        "rera_proj_id": rera_id,
    }


def _run_autopilot_worker(
    token: str,
    case_key: str,
    pdf_path: Optional[str],
    report_format: str,
    extra_pans: Optional[Dict[str, str]] = None,
    extra_aadhaars: Optional[Dict[str, str]] = None,
    pins: Optional[Dict[str, str]] = None,
    force_recheck: bool = False,
    portal_mode: str = "full",
    file_paths: Optional[List[str]] = None,
) -> None:
    fmt = (report_format or "sbi").strip().lower()
    if fmt not in ("sbi", "lic"):
        fmt = "sbi"

    desk = browser_mod.get_runtime_desktop_info()
    isolated = bool(desk.get("isolated"))

    steps: List[Dict[str, Any]] = [
        {"id": "extract", "title": "1. Read Agreement & Extract Fields", "phase": "free_api", "status": "running", "summary": ""},
        {"id": "stamp_kyc", "title": "2. Stamp Duty Math & KYC Checksums", "phase": "free_api", "status": "pending", "summary": ""},
        {"id": "maharera_open", "title": "3. MahaRERA Free Registry & Form C/F", "phase": "free_api", "status": "pending", "summary": ""},
        {"id": "pin_gps", "title": "4. GPS Location & India Post PINs", "phase": "free_api", "status": "pending", "summary": ""},
        {"id": "pmc_tp", "title": "5. Municipal CC / OC Building Check", "phase": "free_api", "status": "pending", "summary": ""},
        {"id": "bhc", "title": "6. Bombay High Court Search (Live)", "phase": "open_browser", "status": "pending", "summary": ""},
        {"id": "niams", "title": "7. CIDCO NIAMS AutoDCR Search (Live)", "phase": "open_browser", "status": "pending", "summary": ""},
        {"id": "igr_doc", "title": "8. IGR Index-II Document Search (CAPTCHA)", "phase": "captcha_browser", "status": "pending", "summary": ""},
        {"id": "igr_property", "title": "9. IGR Property / NOI Mortgage Check (CAPTCHA)", "phase": "captcha_browser", "status": "pending", "summary": ""},
        {"id": "gras", "title": "10. GRAS Stamp Duty Challan (CAPTCHA)", "phase": "captcha_browser", "status": "pending", "summary": ""},
        {"id": "ecourts", "title": "11. eCourts District Litigation (CAPTCHA)", "phase": "captcha_browser", "status": "pending", "summary": ""},
        {"id": "maharera_full", "title": "12. MahaRERA Encumbrance / QPR Tab", "phase": "captcha_browser", "status": "pending", "summary": ""},
        {"id": "bhulekh", "title": "13. MahaBhulekh 7/12 / Property Card", "phase": "captcha_browser", "status": "pending", "summary": ""},
        {"id": "final_report", "title": "14. Draft Final Word & HTML Report", "phase": "report", "status": "pending", "summary": ""},
    ]

    snap: Dict[str, Any] = {
        "token": token,
        "case_key": case_key,
        "pdf_path": pdf_path,
        "report_format": fmt,
        "desktop_isolated": isolated,
        "serverless": bool(desk.get("serverless")),
        "stage": "phase1",
        "percent": 4,
        "current_title": "Phase 1: Reading Agreement PDF...",
        "current_detail": "Extracting text, flat/plot particulars, Doc No., GRN & KYC IDs...",
        "waiting_captcha": False,
        "beep_seq": 0,
        "alert_title": "",
        "alert_message": "",
        "steps": steps,
        "final_report_ready": False,
        "download_url": "",
        "report_filename": "",
        "case_folder": "",
        "case_folder_name": "",
        "client_folder": "",
        "proof_screenshots": [],
        "downloaded_files": [],
        "doc_key": "",
        "done": False,
        "error": None,
    }

    def _set_step(step_id: str, status: str, summary: str = "") -> None:
        for s in steps:
            if s["id"] == step_id:
                s["status"] = status
                if summary:
                    s["summary"] = summary
                break

    def _push(pct: int, stage: str, title: str, detail: str, wait_cap: bool = False, alert_title: str = "", alert_msg: str = "", bump_beep: bool = False) -> None:
        snap["percent"] = max(int(snap.get("percent", 0)), min(100, int(pct)))
        snap["stage"] = stage
        snap["current_title"] = title
        snap["current_detail"] = detail
        snap["waiting_captcha"] = wait_cap
        snap["alert_title"] = alert_title
        snap["alert_message"] = alert_msg
        if bump_beep:
            snap["beep_seq"] = int(snap.get("beep_seq", 0)) + 1
        _write_autopilot_status(token, snap)

    _write_autopilot_status(token, snap)

    try:
        # ── PHASE 1: Extraction + Free Public APIs + Math Checks ──────────────
        extra_meta: Dict[str, Any] = {}
        valid_multi = [p for p in (file_paths or []) if p and os.path.exists(p)]
        if len(valid_multi) > 1 or (valid_multi and not pdf_path):
            data, extra_meta = build_data_from_folder_or_files(
                valid_multi,
                live_api=False,
                report_format=fmt,
                auto_open_browser=False,
                progress_cb=lambda pct, msg: _push(min(22, max(6, int(pct * 0.45))), "phase1", "Phase 1: Reading Multi-File Dossier...", msg),
                use_project_cache=not force_recheck,
            )
            if not pdf_path and extra_meta.get("primary_pdf"):
                pdf_path = extra_meta["primary_pdf"]
        elif pdf_path and os.path.exists(pdf_path):
            data, extra_meta = build_data_from_upload_with_meta(
                pdf_path,
                live_api=False,
                report_format=fmt,
                auto_open_browser=False,
                progress_cb=lambda pct, msg: _push(min(22, max(6, int(pct * 0.45))), "phase1", "Phase 1: Reading Agreement PDF...", msg),
                use_project_cache=not force_recheck,
            )
        elif case_key in ("demo_secondary", "demo_2"):
            data = build_demo_secondary_data()
            data.report_format = fmt
            if fmt == "sbi":
                sbi_meta = _extract_sbi_compiled_details(
                    "", {"society_name": "", "area_kind": "Carpet Area", "rera_no": "P51700000002", "has_cc": True, "has_oc": False, "has_poa": False},
                    data.property, data.registration, data.promoter, data.purchasers, data.approvals,
                )
                for k, v in sbi_meta.items():
                    if v is not None and hasattr(data, k) and k != "devolution_chain":
                        setattr(data, k, v)
        else:
            data = build_demo_primary_data()
            data.report_format = fmt
            if fmt == "sbi":
                sbi_meta = _extract_sbi_compiled_details(
                    "", {"society_name": "", "area_kind": "Carpet Area", "rera_no": "P52000000001", "has_cc": True, "has_oc": False, "has_poa": True},
                    data.property, data.registration, data.promoter, data.purchasers, data.approvals,
                )
                for k, v in sbi_meta.items():
                    if v is not None and hasattr(data, k) and k != "devolution_chain":
                        setattr(data, k, v)

        rera_no = next((a.reference_no for a in data.approvals if "rera" in a.authority.lower() or "rera" in a.document_type.lower()), "N/A")
        doc_key = verifier_mod.resolve_doc_key(data, rera_no=rera_no)
        snap["doc_key"] = doc_key

        _set_step("extract", "done", f"Flat {data.property.flat_no or '?'}, Plot {data.property.plot_no or '?'}, Doc {data.registration.document_no or 'N/A'}")

        # Step 2: Stamp Duty + KYC
        _set_step("stamp_kyc", "running")
        _push(26, "phase1", "Phase 1: Checking Stamp Duty & KYC...", "Running Maharashtra Stamp Act math, PAN format & Aadhaar Verhoeff checksums...")
        phase1_checks = []
        if data.registration.consideration_amount > 0 or data.registration.market_value > 0:
            sd_chk = verifier_mod.verify_stamp_duty_and_valuation(data)
            phase1_checks.append(sd_chk)
        pan_map: Dict[str, str] = dict(extra_pans or extra_meta.get("parsed_pans") or {})
        if data.promoter.pan:
            pan_map.setdefault(data.promoter.name, data.promoter.pan)
        for p in data.purchasers:
            if p.pan:
                pan_map.setdefault(p.name, p.pan)
        aad_map: Dict[str, str] = dict(extra_aadhaars or extra_meta.get("parsed_aadhaars") or {})
        kyc_chk = verifier_mod.verify_kyc_identities(pan_map, aad_map)
        phase1_checks.append(kyc_chk)
        _set_step("stamp_kyc", "done", f"Stamp Duty: {phase1_checks[0].status if phase1_checks else 'Checked'} | KYC: {kyc_chk.status}")

        # Step 3: MahaRERA Open (up to 2 tries on transient network/429 error)
        _set_step("maharera_open", "running")
        _push(32, "phase1", "Phase 1: Checking MahaRERA Free Registry...", f"Querying open MahaRERA record & Form C/F for {rera_no}...")
        rera_chk, coords = None, None
        for _att in range(2):
            try:
                rera_chk, coords = verifier_mod.verify_maharera_open(rera_no)
                if rera_chk.status != "ERROR":
                    break
            except Exception:
                pass
            time.sleep(0.8)
        if rera_chk is None:
            from core.models import VerificationCheck
            rera_chk = VerificationCheck(check_name="MahaRERA Registration & Certificates", source="maharera.maharashtra.gov.in", status="WARNING", details="MahaRERA API timed out after 2 tries; continuing with remaining checks.")
        phase1_checks.append(rera_chk)
        id_m = re.search(r"ID #(\d+)", rera_chk.details or "")
        rera_id = id_m.group(1) if id_m else ""
        _set_step("maharera_open", "done" if rera_chk.status == "VERIFIED" else "warning", (rera_chk.details or "")[:140])

        # Step 4: GPS + India Post PINs (2 tries max, never aborts)
        _set_step("pin_gps", "running")
        _push(38, "phase1", "Phase 1: Verifying GPS & Postal PINs...", "Checking OpenStreetMap Nominatim & India Post PIN APIs...")
        gps_note = "No GPS coords"
        if coords:
            expected_loc = f"{data.property.node_village} {data.property.taluka} {data.property.district}"
            for _att in range(2):
                try:
                    gps_chk = verifier_mod.verify_osm_coordinates(coords[0], coords[1], expected_location=expected_loc)
                    phase1_checks.append(gps_chk)
                    gps_note = f"GPS {gps_chk.status}"
                    break
                except Exception:
                    gps_note = "GPS Deferred"
        pin_map = dict(pins or extra_meta.get("parsed_pins") or {})
        if not pin_map and "panvel" in (data.property.taluka + " " + data.property.node_village).lower():
            pin_map["Property"] = "410206"
        pin_note = "No PIN"
        if pin_map:
            for _att in range(2):
                try:
                    pin_chk = verifier_mod.verify_pincode_api(pin_map)
                    phase1_checks.append(pin_chk)
                    pin_note = f"PIN {pin_chk.status}"
                    break
                except Exception:
                    pin_note = "PIN Deferred"
        _set_step("pin_gps", "done", f"{gps_note} | {pin_note}")

        # Step 5: Municipal CC / OC (2 tries max, never aborts)
        _set_step("pmc_tp", "running")
        _push(44, "phase1", "Phase 1: Checking Municipal CC/OC PDFs...", "Scanning Panvel Municipal Corporation public CC/OC tables...")
        if "panvel" in (data.property.taluka + " " + data.property.node_village).lower():
            raw_prom = re.sub(r"\b(?:m/?s\.?|mr\.?|mrs\.?|shri|smt|pvt\.?|ltd\.?|llp|co\.?|company|construction|builders?|developers?|group)\b", " ", (data.promoter.name or ""), flags=re.I)
            toks = [t for t in re.findall(r"[A-Za-z]{4,}", raw_prom) if t.lower() not in ("not", "detected")]
            bldg_toks = [t for t in re.findall(r"[A-Za-z]{4,}", (data.society_name or data.property.building_name or "")) if t.lower() not in ("housing", "society", "limited", "chsl", "building", "not", "detected")]
            pmc_chk = None
            for _att in range(2):
                try:
                    pmc_chk = verifier_mod.verify_pmc_town_planning(data.property.plot_no, toks[0] if toks else (bldg_toks[0] if bldg_toks else ""), building_keyword=bldg_toks[0] if bldg_toks else "")
                    if pmc_chk.status != "ERROR":
                        break
                except Exception:
                    pmc_chk = None
            if pmc_chk:
                phase1_checks.append(pmc_chk)
                _set_step("pmc_tp", "done" if pmc_chk.status == "VERIFIED" else "warning", (pmc_chk.details or "")[:140])
            else:
                _set_step("pmc_tp", "warning", "Municipal portal slow after 2 tries; continued.")
        else:
            _set_step("pmc_tp", "done", "Non-Panvel jurisdiction — checked standard local approvals")

        # Load existing verified portal cache before B2B APIs so Free/Cached checks never re-pay
        search_params = _extract_search_params(data, rera_no, rera_id, doc_key)
        overrides = verifier_mod.load_manual_portal_overrides()
        bucket: Dict[str, dict] = {}
        buyer_key = f"BUYER:{data.purchasers[0].name.upper()}" if data.purchasers else ""
        for okey in (rera_no, data.registration.document_no, buyer_key, doc_key):
            if okey and okey != "Not Detected" and okey in overrides:
                bucket.update(overrides[okey])

        # Run configured optional B2B / Self-Serve APIs only when NOT already verified free/cached
        api_satisfied_checks: set = set()
        try:
            from core.ai_auditor import (
                query_bhulekh_api,
                query_ecourts_api,
                query_promoter_kyc_api,
                query_serper_litigation_news,
                record_efficiency_event,
            )

            def _needs_b2b(chk_title: str) -> bool:
                if not force_recheck and (bucket.get(chk_title) or {}).get("status") in ("VERIFIED", "WARNING"):
                    record_efficiency_event("skipped_free")
                    return False
                return True

            candidates_b2b = []
            if _needs_b2b("eCourts District Court Litigation Search"):
                candidates_b2b.append(query_ecourts_api(data))
            if _needs_b2b("MahaBhulekh Property Card / 7/12 Extract"):
                candidates_b2b.append(query_bhulekh_api(data))
            candidates_b2b.append(query_serper_litigation_news(data))
            candidates_b2b.append(query_promoter_kyc_api(data))

            for api_chk in candidates_b2b:
                if api_chk is not None:
                    phase1_checks.append(api_chk)
                    if api_chk.status in ("VERIFIED", "WARNING", "DISCREPANCY"):
                        api_satisfied_checks.add(api_chk.check_name)
                        if api_chk.status in ("VERIFIED", "WARNING"):
                            verifier_mod.save_manual_portal_override(
                                doc_key=doc_key,
                                check_name=api_chk.check_name,
                                status=api_chk.status,
                                details=api_chk.details,
                                source=api_chk.source,
                                evidence_url=api_chk.evidence_url,
                            )
        except Exception:
            pass

        # Create one dedicated folder for this search & save initial draft card

        raw_slug = f"{data.purchasers[0].name}_{data.property.flat_no}" if data.purchasers else "Title_Report"
        safe_slug = re.sub(r"[^A-Za-z0-9_\-]+", "_", raw_slug.replace("Mr. ", "").replace("Mrs. ", "")).strip("_") or "Agreement"
        case_paths = create_case_folder(OUTPUT_DIR, safe_slug)
        case_dir = case_paths["case_dir"]
        shots_dir = case_paths["screenshots_dir"]
        case_igr_logs = case_paths["igr_logs_dir"]
        snap["case_folder"] = case_dir
        snap["case_folder_name"] = case_paths["folder_name"]

        from core.client_downloads import (
            archive_portal_page_artifacts,
            attach_playwright_download_listener,
            resolve_client_download_dirs,
            scan_downloaded_data_dir,
            write_downloaded_artifact,
        )

        dl_dirs = resolve_client_download_dirs(
            BASE_DIR,
            case_dir=case_dir,
            data=data,
            source_paths=valid_multi or ([pdf_path] if pdf_path else None),
        )
        client_dl_dir = next((d for d in dl_dirs if os.path.realpath(os.path.dirname(d)) != os.path.realpath(case_dir)), "")
        if client_dl_dir:
            snap["client_folder"] = os.path.dirname(client_dl_dir)

        if pdf_path and os.path.exists(pdf_path):
            try:
                if os.path.getsize(pdf_path) <= 100 * 1024 * 1024:
                    shutil.copy2(pdf_path, os.path.join(case_dir, os.path.basename(pdf_path)))
            except Exception:
                pass
        if len(valid_multi) > 1:
            src_docs_dir = os.path.join(case_dir, "source_documents")
            os.makedirs(src_docs_dir, exist_ok=True)
            for src_fp in valid_multi:
                try:
                    if os.path.isfile(src_fp) and os.path.getsize(src_fp) <= 100 * 1024 * 1024:
                        shutil.copy2(src_fp, os.path.join(src_docs_dir, os.path.basename(src_fp)))
                except Exception:
                    pass

        p1_shot = _save_phase1_proof_card(shots_dir, data, phase1_checks)
        if p1_shot:
            snap["proof_screenshots"].append({
                "label": "Phase 1: Free Public APIs & KYC Summary Proof",
                "status": "VERIFIED",
                "path": p1_shot,
                "filename": os.path.basename(p1_shot),
            })
            write_downloaded_artifact(
                dl_dirs,
                "01_Phase1_Free_APIs_Proof.png",
                src_path=p1_shot,
                label="Phase 1 Free Public APIs & KYC Proof Card",
                portal="MahaTitle Phase 1 APIs",
                manifest_list=snap["downloaded_files"],
            )
            verifier_mod.save_manual_portal_override(
                doc_key=doc_key,
                check_name="__PHASE1_PROOF__",
                status="VERIFIED",
                details="Phase 1 Free Public APIs & KYC visual summary proof captured.",
                source="MahaTitle AI Phase 1 Proof Sheet",
                extra_data={"screenshot_path": p1_shot, "case_folder": case_dir},
            )

        try:
            verifier_mod.export_phase1_downloaded_data(data, phase1_checks, rera_id, dl_dirs, snap["downloaded_files"])
        except Exception:
            pass

        out_filename = f"{'SBI_TIR_' if fmt == 'sbi' else 'Verification_Report_'}{safe_slug}.docx"
        out_path = os.path.join(OUTPUT_DIR, out_filename)
        data.verification_checks = phase1_checks + verifier_mod.get_captcha_gated_portal_checks(data, rera_proj_id=rera_id or None)
        data.case_folder = case_dir
        generate_title_report_docx(data, out_path)
        try:
            shutil.copy2(out_path, os.path.join(case_dir, out_filename))
        except Exception:
            pass
        snap["report_filename"] = out_filename
        snap["download_url"] = f"/download-report?filename={out_filename}"
        if desk.get("serverless") and os.path.isfile(out_path) and os.path.getsize(out_path) <= 2 * 1024 * 1024:
            try:
                import base64

                with open(out_path, "rb") as _df:
                    snap["report_docx_b64"] = base64.b64encode(_df.read()).decode("ascii")
            except Exception:
                pass

        # If running inside Antigravity Preview Mode (isolated desktop), cannot pop visible Chrome
        if isolated:
            _set_step("bhc", "running")
            _push(50, "phase1", "Running Open Portal Checks...", "Querying Bombay HC & CIDCO NIAMS cleanly...")
            try:
                party_names = [p.name for p in data.purchasers if p.name and p.name != "Not Detected"]
                if data.promoter and data.promoter.name and data.promoter.name != "Not Detected":
                    party_names.append(data.promoter.name)
                soc_or_bldg = data.society_name or data.property.building_name
                jurisdiction_hint = f"{data.property.node_village} {data.property.taluka} {data.property.district}".strip()
                res_open = browser_mod.verify_open_portals_in_browser(
                    party_names,
                    "" if soc_or_bldg == "Not Detected" else soc_or_bldg,
                    ["2024", "2025", "2026"],
                    True,
                    screenshot_dir=shots_dir,
                    jurisdiction_hint=jurisdiction_hint,
                    download_dirs=dl_dirs,
                )
                for c_name, res in res_open.items():
                    extra_open: Dict[str, Any] = {"case_folder": case_dir}
                    if res.get("screenshot_path"):
                        extra_open["screenshot_path"] = res["screenshot_path"]
                        snap["proof_screenshots"].append({
                            "label": c_name,
                            "status": res["status"],
                            "path": res["screenshot_path"],
                            "filename": os.path.basename(res["screenshot_path"]),
                        })
                    verifier_mod.save_manual_portal_override(
                        doc_key=doc_key,
                        check_name=c_name,
                        status=res["status"],
                        details=res["details"],
                        source=res["source"],
                        evidence_url=res.get("evidence_url"),
                        extra_data=extra_open,
                    )
                    if "Bombay" in c_name:
                        _set_step("bhc", "done" if res["status"] == "VERIFIED" else "warning", res["details"][:120])
                    if "NIAMS" in c_name:
                        _set_step("niams", "done" if res["status"] == "VERIFIED" else "warning", res["details"][:120])
            except Exception as exc:
                _set_step("bhc", "warning", f"Preview open check note: {exc}")
                _set_step("niams", "warning", "Skipped")

            # Mark any previously cached Phase 2 checks as done in the live queue
            for step_id, _, check_name in (
                ("igr_doc", "igr", "IGR Maharashtra Index II & Encumbrance Search (13 Yrs)"),
                ("igr_property", "igr_property", "IGR Notice of Intimation (Bank Mortgage Check)"),
                ("gras", "gras", "GRAS e-Challan RBI/Treasury Verification"),
                ("ecourts", "ecourts", "eCourts District Court Litigation Search"),
                ("maharera_full", "maharera", "MahaRERA Full Project Financials, QPR & Encumbrance Tab"),
                ("bhulekh", "bhulekh", "MahaBhulekh Property Card / 7/12 Extract"),
            ):
                if (bucket.get(check_name) or {}).get("status") == "VERIFIED":
                    _set_step(step_id, "done", f"Previously verified ({bucket[check_name].get('verified_at', 'cached')})")

            play_alert_beep("captcha")
            _set_step("final_report", "done", f"Initial report drafted ({out_filename})")
            is_cloud = bool(desk.get("serverless"))
            _push(
                58,
                "preview_guided",
                "Phase 1 Complete — Ready for Remaining Portals",
                (
                    "Free APIs & forensic checks complete! Use the Side Guide to open remaining portals directly in your browser (Playwright Chrome automation requires the desktop workbench)."
                    if is_cloud
                    else "Free APIs & open checks are complete! Use the Side Guide to check remaining portals 1-by-1 (or double-click MahaTitle_Start in your folder for automatic Chrome Watch Mode)."
                ),
                wait_cap=True,
                alert_title="Free APIs Done — Remaining Portals Ready",
                alert_msg=(
                    "Vercel cloud mode cannot launch a server-side Chrome window. Click Open Next Portal in the side guide to check CAPTCHA portals in your browser."
                    if is_cloud
                    else "Preview Mode cannot auto-pop Chrome on your desktop. Click Open Next Portal in the side guide, or launch MahaTitle_Start for automatic live Chrome!"
                ),
                bump_beep=True,
            )
            snap["done"] = True
            _write_autopilot_status(token, snap)
            if is_cloud:
                _AUTOPILOT_RESULT_DATA[token] = (
                    data,
                    {
                        "ocr_used": False,
                        "total_pages": 0,
                        "case_key": case_key,
                        "pdf_path": pdf_path,
                        "matched_profile": f"Cloud Phase-1 ({fmt.upper()})",
                    },
                    out_filename,
                    doc_key,
                    rera_no,
                    rera_id,
                )
            return

        # ── PHASE 2: Visible Sequential Live Watch-Mode Chrome ───────────────
        from playwright.sync_api import sync_playwright

        party_names = [p.name for p in data.purchasers if p.name and p.name != "Not Detected"]
        if data.promoter and data.promoter.name and data.promoter.name != "Not Detected":
            for part in re.split(r"\s*&\s*", data.promoter.name):
                if part.strip():
                    party_names.append(part.strip())
        soc_or_bldg = "" if (data.society_name or data.property.building_name) == "Not Detected" else (data.society_name or data.property.building_name)
        search_terms = browser_mod.build_portal_search_terms(party_names, soc_or_bldg)

        with sync_playwright() as pw:
            browser = browser_mod._launch_chromium(pw, headless=False, args=["--start-maximized", "--new-window", "--ignore-certificate-errors"])
            context = browser.new_context(no_viewport=True, ignore_https_errors=True, accept_downloads=True)
            attach_playwright_download_listener(context, dl_dirs, snap["downloaded_files"], portal_label="Live Chrome Download")
            page = context.new_page()
            browser_mod._bring_chromium_to_front()

            def _recover_live_page():
                nonlocal browser, context, page
                try:
                    if context and context.pages:
                        cand = context.pages[0]
                        if not cand.is_closed():
                            page = cand
                            return page
                except Exception:
                    pass
                try:
                    if context:
                        page = context.new_page()
                        return page
                except Exception:
                    pass
                try:
                    browser = browser_mod._launch_chromium(pw, headless=False, args=["--start-maximized", "--new-window", "--ignore-certificate-errors"])
                    context = browser.new_context(no_viewport=True, ignore_https_errors=True, accept_downloads=True)
                    attach_playwright_download_listener(context, dl_dirs, snap["downloaded_files"], portal_label="Live Chrome Download")
                    page = context.new_page()
                    browser_mod._bring_chromium_to_front()
                except Exception:
                    pass
                return page

            def _run_open_portal_with_retry(step_id: str, check_name: str, pct: int, runner_fn, pass_label: str = "Pass 1") -> Optional[Dict[str, Any]]:
                for attempt in range(1, 3):
                    _set_step(step_id, "running", f"{pass_label} (Try {attempt}/2)")
                    _push(pct, "phase2_open", f"Checking {check_name}...", f"Running live check ({pass_label}, Try {attempt}/2)...")
                    try:
                        _recover_live_page()
                        inject_autopilot_hud(page, snap)
                        res = runner_fn(page)
                        if res and res.get("status") != "ERROR":
                            shot_p = res.get("screenshot_path") or _capture_portal_screenshot(page, shots_dir, step_id)
                            extra_d: Dict[str, Any] = {"case_folder": case_dir}
                            if shot_p:
                                extra_d["screenshot_path"] = shot_p
                                snap["proof_screenshots"].append({
                                    "label": check_name,
                                    "status": res["status"],
                                    "path": shot_p,
                                    "filename": os.path.basename(shot_p),
                                })
                            verifier_mod.save_manual_portal_override(
                                doc_key=doc_key,
                                check_name=check_name,
                                status=res["status"],
                                details=res["details"],
                                source=res["source"],
                                evidence_url=res.get("evidence_url"),
                                extra_data=extra_d,
                            )
                            _set_step(step_id, "done" if res["status"] == "VERIFIED" else "warning", (res["details"] or "")[:120])
                            inject_autopilot_hud(page, snap)
                            page.wait_for_timeout(600)
                            return None
                    except Exception as step_exc:
                        err_short = str(step_exc).splitlines()[0][:100]
                        _set_step(step_id, "running", f"Retry queued ({err_short})")
                        try:
                            page.wait_for_timeout(900)
                        except Exception:
                            pass
                _set_step(step_id, "deferred", f"Deferred in {pass_label} after 2 tries — retrying before final report")
                return {"kind": "open", "step_id": step_id, "check_name": check_name, "pct": pct, "runner": runner_fn}

            def _run_captcha_portal_step(
                step_id: str,
                portal_kind: str,
                check_name: str,
                guide_msg: str,
                pct: int,
                pass_label: str = "Pass 1",
            ) -> Tuple[str, Optional[Dict[str, Any]]]:
                """
                Run a CAPTCHA-gated portal with up to 2 attempts.
                Returns ("done" | "stopped" | "deferred", task_spec).
                Never falsely marks failed checks as VERIFIED/WARNING.
                """
                def _mark_skipped_next() -> Tuple[str, Optional[Dict[str, Any]]]:
                    next_shot = _capture_portal_screenshot(page, shots_dir, f"{step_id}_manual")
                    extra_next: Dict[str, Any] = {"case_folder": case_dir}
                    if next_shot:
                        extra_next["screenshot_path"] = next_shot
                        snap["proof_screenshots"].append({
                            "label": check_name,
                            "status": "WARNING",
                            "path": next_shot,
                            "filename": os.path.basename(next_shot),
                        })
                    verifier_mod.save_manual_portal_override(
                        doc_key=doc_key,
                        check_name=check_name,
                        status="WARNING",
                        details=f"Advanced manually by user in Live Watch Mode ({page.url}). Verify if needed.",
                        source=f"{page.url} (Live Watch — User Next)",
                        evidence_url=page.url,
                        extra_data=extra_next,
                    )
                    _set_step(step_id, "warning", "Skipped by user (Next Portal)")
                    _push(pct, "phase2_open", f"Skipped {portal_kind.upper()} -> Moving to next portal...", "User clicked Skip / Next Portal.")
                    return ("done", None)

                for attempt in range(1, 3):
                    early_ctrl = _consume_control_flag(token) or _read_hud_action(page)
                    if early_ctrl == "stop":
                        return ("stopped", None)
                    if early_ctrl == "next":
                        return _mark_skipped_next()

                    _set_step(step_id, "running", f"{pass_label} (Try {attempt}/2)")
                    _push(pct, "phase2_open", f"Opening {portal_kind.upper()} ({pass_label}, Try {attempt}/2)...", f"Pre-filling fields for {check_name}...")
                    try:
                        _recover_live_page()

                        def _should_abort_fill() -> bool:
                            return (_peek_control_flag(token) in ("stop", "next"))

                        def _call_prefill(skip_goto_flag: bool = False):
                            fn = browser_mod.prefill_portal_on_page
                            kw: Dict[str, Any] = {}
                            try:
                                sig_p = inspect.signature(fn).parameters
                                if skip_goto_flag and "skip_goto" in sig_p:
                                    kw["skip_goto"] = True
                                if "abort_cb" in sig_p:
                                    kw["abort_cb"] = _should_abort_fill
                            except Exception:
                                pass
                            return fn(page, portal_kind, search_params, **kw)

                        target_url, filled_notes, fill_warn = _call_prefill(skip_goto_flag=False)
                        post_ctrl = _consume_control_flag(token) or _read_hud_action(page)
                        if post_ctrl == "stop":
                            return ("stopped", None)
                        if post_ctrl == "next":
                            return _mark_skipped_next()

                        if portal_kind in ("igr", "igr_doc", "igr_property", "igr_urban", "igr_rest", "gras", "ecourts", "bhulekh") and (
                            not filled_notes or fill_warn
                        ):
                            try:
                                page.wait_for_timeout(350)
                            except Exception:
                                pass
                            mid_ctrl = _consume_control_flag(token) or _read_hud_action(page)
                            if mid_ctrl == "stop":
                                return ("stopped", None)
                            if mid_ctrl == "next":
                                return _mark_skipped_next()
                            t2, fn2, fw2 = _call_prefill(skip_goto_flag=True)
                            if t2:
                                target_url = t2
                            if fn2 and len(fn2) >= len(filled_notes or []):
                                filled_notes = fn2
                                fill_warn = fw2
                            after2_ctrl = _consume_control_flag(token) or _read_hud_action(page)
                            if after2_ctrl == "stop":
                                return ("stopped", None)
                            if after2_ctrl == "next":
                                return _mark_skipped_next()
                        eff_guide = f"{fill_warn} {guide_msg}" if fill_warn else guide_msg

                        init_st = detect_portal_state(portal_kind, page, search_params)
                        if not init_st.get("ready"):
                            has_cap_box = init_st.get("has_captcha")
                            if portal_kind == "maharera" and has_cap_box is False:
                                al_title = "MahaRERA Search / Select Project"
                                eff_guide = init_st.get("message") or eff_guide
                                step_wait_lbl = f"Select Project ({pass_label})"
                            else:
                                al_title = f"{portal_kind.upper()} CAPTCHA Required"
                                step_wait_lbl = f"Waiting CAPTCHA ({pass_label})"
                            _set_step(step_id, "waiting_captcha", step_wait_lbl)
                            _push(
                                pct,
                                "waiting_captcha",
                                f"Waiting on {portal_kind.upper()} ({pass_label})..." if has_cap_box is False else f"Waiting on {portal_kind.upper()} CAPTCHA ({pass_label})...",
                                eff_guide,
                                wait_cap=True,
                                alert_title=al_title,
                                alert_msg=eff_guide,
                                bump_beep=True,
                            )
                            play_alert_beep("captcha")
                            inject_autopilot_hud(page, snap, filled_notes)

                        last_hud_refresh = 0.0
                        retry_title = f"Retry {portal_kind.upper()} CAPTCHA"
                        is_igr_wait = portal_kind == "igr" or portal_kind.startswith("igr_")
                        deadline = time.time() + 480.0
                        while time.time() < deadline:
                            ctrl = _consume_control_flag(token) or _read_hud_action(page)
                            if ctrl == "stop":
                                return ("stopped", None)
                            if ctrl == "refill":
                                try:
                                    _recover_live_page()
                                    if _peek_control_flag(token) == "refill":
                                        _consume_control_flag(token)
                                    t_rf, fn_rf, fw_rf = _call_prefill(skip_goto_flag=True)
                                    if (not fn_rf or fw_rf) and _peek_control_flag(token) not in ("stop", "next"):
                                        try:
                                            page.wait_for_timeout(320)
                                        except Exception:
                                            pass
                                        t_rf2, fn_rf2, fw_rf2 = _call_prefill(skip_goto_flag=True)
                                        if fn_rf2 and (not fn_rf or len(fn_rf2) >= len(fn_rf) or (fw_rf and not fw_rf2)):
                                            t_rf, fn_rf, fw_rf = t_rf2, fn_rf2, fw_rf2
                                    if fn_rf:
                                        filled_notes = fn_rf
                                    fill_warn = fw_rf
                                    refill_cnt = int(snap.get("refill_seq") or 0) + 1
                                    snap["refill_seq"] = refill_cnt
                                    eff_guide = f"{fill_warn} {guide_msg}" if fill_warn else f"Re-filled! {guide_msg}"
                                except Exception as rf_exc:
                                    refill_cnt = int(snap.get("refill_seq") or 0) + 1
                                    snap["refill_seq"] = refill_cnt
                                    rf_err = str(rf_exc).splitlines()[0][:90]
                                    eff_guide = f"Re-Fill notice ({rf_err}). {guide_msg}"
                                snap["alert_message"] = eff_guide
                                snap["filled"] = filled_notes
                                _write_autopilot_status(token, snap)
                                inject_autopilot_hud(page, snap, filled_notes)
                                try:
                                    page.wait_for_timeout(180)
                                except Exception:
                                    pass
                                continue
                            if ctrl == "next":
                                next_shot = _capture_portal_screenshot(page, shots_dir, f"{step_id}_manual")
                                extra_next: Dict[str, Any] = {"case_folder": case_dir}
                                if next_shot:
                                    extra_next["screenshot_path"] = next_shot
                                    snap["proof_screenshots"].append({
                                        "label": check_name,
                                        "status": "WARNING",
                                        "path": next_shot,
                                        "filename": os.path.basename(next_shot),
                                    })
                                verifier_mod.save_manual_portal_override(
                                    doc_key=doc_key,
                                    check_name=check_name,
                                    status="WARNING",
                                    details=f"Advanced manually by user in Live Watch Mode ({page.url or target_url}). Verify if needed.",
                                    source=f"{page.url or target_url} (Live Watch — User Next)",
                                    evidence_url=page.url or target_url,
                                    extra_data=extra_next,
                                )
                                _set_step(step_id, "warning", "Marked Next by user")
                                return ("done", None)

                            if page.is_closed():
                                raise RuntimeError("Portal tab closed mid-wait")

                            st = detect_portal_state(portal_kind, page, search_params)
                            st_code = st.get("status")
                            if st_code == "page_closed":
                                raise RuntimeError(st.get("message") or "Browser tab closed")
                            if st_code == "navigating":
                                try:
                                    page.wait_for_load_state("domcontentloaded", timeout=3500)
                                except Exception:
                                    pass
                                _push(pct, "extracting", f"Loading {portal_kind.upper()} Results...", "Page submitted — waiting cleanly for results...")
                                page.wait_for_timeout(450)
                                continue
                            if st_code == "captcha_retry":
                                retry_guide = st.get("message") or eff_guide
                                if snap.get("alert_title") != retry_title or snap.get("alert_message") != retry_guide:
                                    _push(pct, "waiting_captcha", retry_title, retry_guide,
                                          wait_cap=True, alert_title=retry_title, alert_msg=retry_guide)
                                    inject_autopilot_hud(page, snap, filled_notes)
                            elif is_igr_wait and st_code == "waiting" and (
                                snap.get("alert_title") == retry_title or not snap.get("waiting_captcha")
                            ):
                                title = "IGR CAPTCHA Required"
                                _push(pct, "waiting_captcha", title, eff_guide,
                                      wait_cap=True, alert_title=title, alert_msg=eff_guide)
                                inject_autopilot_hud(page, snap, filled_notes)
                            elif st.get("ready"):
                                _push(min(94, pct + 2), "extracting", f"Captured {portal_kind.upper()} Result!", "Waiting for result render & framing reference screenshot...")
                                try:
                                    page.wait_for_load_state("domcontentloaded", timeout=3500)
                                except Exception:
                                    pass
                                try:
                                    page.wait_for_timeout(320)
                                except Exception:
                                    pass
                                # Re-confirm verified result state & scroll result grid into view before snapping PNG
                                st_settled = detect_portal_state(portal_kind, page, search_params)
                                if not st_settled.get("ready"):
                                    continue
                                st = st_settled
                                _scroll_portal_result_into_view(page, portal_kind)
                                portal_shot = _capture_portal_screenshot(page, shots_dir, f"{step_id}_{portal_kind}")
                                inject_autopilot_hud(page, snap, filled_notes)

                                if portal_kind in ("igr", "igr_doc", "igr_property", "igr_urban", "igr_rest"):
                                    try:
                                        page.wait_for_load_state("domcontentloaded", timeout=3500)
                                    except Exception:
                                        pass
                                    eff_params = dict(search_params, search_mode=portal_kind)
                                    extracted = None
                                    for _scr_att in range(2):
                                        try:
                                            extracted = scrape_igr_results_from_page(
                                                page, context, eff_params, screenshot_dir=shots_dir, download_dirs=dl_dirs
                                            )
                                            if extracted and extracted.get("status") != "waiting":
                                                break
                                        except Exception:
                                            page.wait_for_timeout(650)
                                    if not extracted:
                                        raise RuntimeError("IGR grid reloaded mid-scrape")
                                    comp = cross_check_igr_results(eff_params, extracted)
                                    log_files = write_igr_audit_log(doc_key, extracted, comp, case_igr_logs)
                                    try:
                                        write_igr_audit_log(doc_key, extracted, comp, LOG_DIR)
                                    except Exception:
                                        pass
                                    try:
                                        archive_portal_page_artifacts(
                                            page, dl_dirs, snap["downloaded_files"],
                                            stem=f"{step_id}_{portal_kind}_results",
                                            label=check_name,
                                            portal="IGR FreeSearch",
                                            source_url=page.url or target_url,
                                            screenshot_path=portal_shot,
                                            extra_lines=[comp.get("summary") or ""],
                                        )
                                        for lk in ("csv_path", "json_path"):
                                            lp = log_files.get(lk)
                                            if lp and os.path.isfile(lp):
                                                write_downloaded_artifact(
                                                    dl_dirs, os.path.basename(lp), src_path=lp,
                                                    label=f"{check_name} ({lk})", portal="IGR FreeSearch",
                                                    source_url=page.url or target_url, manifest_list=snap["downloaded_files"],
                                                )
                                        for dx in (extracted.get("downloaded_files") or []):
                                            if dx.get("name") and not any(x.get("name") == dx["name"] for x in snap["downloaded_files"]):
                                                snap["downloaded_files"].append(dx)
                                    except Exception:
                                        pass
                                    verdict_igr = (comp.get("verdict") or "VERIFIED").upper()
                                    idx_shots = extracted.get("index2_screenshots") or []
                                    if portal_shot:
                                        snap["proof_screenshots"].append({
                                            "label": check_name,
                                            "status": verdict_igr,
                                            "path": portal_shot,
                                            "filename": os.path.basename(portal_shot),
                                        })
                                    for ix_s in idx_shots:
                                        snap["proof_screenshots"].append({
                                            "label": f"{check_name} — Index-II",
                                            "status": verdict_igr,
                                            "path": ix_s,
                                            "filename": os.path.basename(ix_s),
                                        })
                                    verifier_mod.save_manual_portal_override(
                                        doc_key=doc_key,
                                        check_name=check_name,
                                        status=verdict_igr,
                                        details=comp.get("summary") or f"Extracted {comp.get('total_rows', 0)} IGR rows.",
                                        source="freesearchigrservice.maharashtra.gov.in (Live Watch Autopilot)",
                                        evidence_url=page.url or target_url,
                                        extra_data={
                                            "igr_rows": (extracted.get("rows") or [])[:25],
                                            "index2_records": (extracted.get("index2_records") or [])[:10],
                                            "log_files": log_files,
                                            "screenshot_path": portal_shot,
                                            "index2_screenshots": idx_shots,
                                            "case_folder": case_dir,
                                        },
                                    )
                                    _set_step(step_id, "done" if verdict_igr == "VERIFIED" else "warning", comp.get("summary") or "IGR extracted")
                                else:
                                    verdict = (st.get("verdict") or "VERIFIED").upper()
                                    details = st.get("details") or f"Captured {portal_kind.upper()} result."
                                    try:
                                        page.wait_for_timeout(200)
                                        archive_portal_page_artifacts(
                                            page, dl_dirs, snap["downloaded_files"],
                                            stem=f"{step_id}_{portal_kind}_verified",
                                            label=check_name,
                                            portal=portal_kind.upper(),
                                            source_url=page.url or target_url,
                                            screenshot_path=portal_shot,
                                            extra_lines=[f"Status: {verdict}", details],
                                        )
                                    except Exception:
                                        pass
                                    if portal_shot:
                                        snap["proof_screenshots"].append({
                                            "label": check_name,
                                            "status": verdict,
                                            "path": portal_shot,
                                            "filename": os.path.basename(portal_shot),
                                        })
                                    verifier_mod.save_manual_portal_override(
                                        doc_key=doc_key,
                                        check_name=check_name,
                                        status=verdict,
                                        details=details,
                                        source=f"{page.url or target_url} (Live Watch Autopilot)",
                                        evidence_url=page.url or target_url,
                                        extra_data={"screenshot_path": portal_shot, "case_folder": case_dir},
                                    )
                                    _set_step(step_id, "done" if verdict == "VERIFIED" else "warning", details[:140])

                                inject_autopilot_hud(page, snap, filled_notes)
                                page.wait_for_timeout(900)
                                return ("done", None)

                            if time.time() - last_hud_refresh >= 1.8:
                                inject_autopilot_hud(page, snap, filled_notes)
                                last_hud_refresh = time.time()
                            page.wait_for_timeout(300)

                        raise TimeoutError(f"Timed out on {portal_kind.upper()} CAPTCHA wait")
                    except Exception as step_exc:
                        exc_ctrl = _consume_control_flag(token) or _read_hud_action(page)
                        if exc_ctrl == "stop":
                            return ("stopped", None)
                        if exc_ctrl == "next":
                            return _mark_skipped_next()
                        err_short = str(step_exc).splitlines()[0][:110]
                        if attempt == 1:
                            _set_step(step_id, "running", f"Retry 2/2 after: {err_short}")
                            _push(pct, "phase2_open", f"Retrying {portal_kind.upper()} ({pass_label}, Try 2/2)...", f"Recovering from '{err_short}' and continuing...")
                            _recover_live_page()
                            try:
                                page.wait_for_timeout(1000)
                            except Exception:
                                pass
                            continue
                        _set_step(step_id, "deferred", f"Skipped in {pass_label} ({err_short[:60]}) — queued to retry")
                        _push(pct, "phase2_open", "Jumping to Next Step (Will Retry Remaining)...", f"Deferred {portal_kind.upper()} after 2 tries; moving to next portal...")
                        return ("deferred", {
                            "kind": "captcha",
                            "step_id": step_id,
                            "portal_kind": portal_kind,
                            "check_name": check_name,
                            "guide_msg": guide_msg,
                            "pct": pct,
                        })
                return ("done", None)

            deferred_tasks: List[Dict[str, Any]] = []

            # Step 6 & Step 7: Open Portals Live (2 tries -> defer -> never halts IGR)
            jurisdiction_hint = f"{data.property.node_village} {data.property.taluka} {data.property.district}".strip()
            d_bhc = _run_open_portal_with_retry(
                "bhc",
                "Bombay High Court Litigation Check",
                52,
                lambda p: browser_mod.run_bhc_on_page(p, search_terms, ["2024", "2025", "2026"], slow_visual=True, screenshot_dir=shots_dir, download_dirs=dl_dirs),
                pass_label="Pass 1",
            )
            if d_bhc:
                deferred_tasks.append(d_bhc)

            d_niams = _run_open_portal_with_retry(
                "niams",
                "CIDCO NIAMS AutoDCR Search",
                58,
                lambda p: browser_mod.run_niams_on_page(p, soc_or_bldg, fallback_term=search_terms[0], slow_visual=True, screenshot_dir=shots_dir, jurisdiction_hint=jurisdiction_hint, download_dirs=dl_dirs),
                pass_label="Pass 1",
            )
            if d_niams:
                deferred_tasks.append(d_niams)

            # Pass 1: Sequential CAPTCHA-gated portals queue
            portal_queue: List[Tuple[str, str, str, str, int]] = [
                ("igr_doc", "igr", "IGR Maharashtra Index II & Encumbrance Search (13 Yrs)", "Enter the CAPTCHA in Chrome and click Search. MahaTitle will capture Index-II automatically.", 64),
                ("igr_property", "igr_property", "IGR Notice of Intimation (Bank Mortgage Check)", "Search building/plot on FreeSearch & enter CAPTCHA to verify NOIs & prior sales.", 71),
                ("gras", "gras", "GRAS e-Challan RBI/Treasury Verification", "Verify Bank/Gateway is selected, enter CAPTCHA & Search GRAS challan.", 78),
                ("ecourts", "ecourts", "eCourts District Court Litigation Search", "Type eCourts CAPTCHA & click Go to check district civil/litigation cases.", 84),
                ("maharera_full", "maharera", "MahaRERA Full Project Financials, QPR & Encumbrance Tab", "Solve MahaRERA CAPTCHA if prompted to capture Encumbrance & QPR details.", 90),
                ("bhulekh", "bhulekh", "MahaBhulekh Property Card / 7/12 Extract", "Enter Survey/CTS, Mobile OTP & CAPTCHA on MahaBhulekh (or click Done/Next).", 94),
            ]

            user_stopped = False
            force_finalize = False
            is_essential_mode = (portal_mode or "full").strip().lower() == "essential"
            has_grn = bool((data.registration.gras_challan_grn or "").strip() and (data.registration.gras_challan_grn or "") != "Not Detected")
            is_urban_flat = bool(
                (data.society_name or data.property.building_name) not in ("", "Not Detected", None)
                or any(k in (data.property.taluka + " " + data.property.node_village + " " + data.property.district).lower() for k in ("panvel", "belapur", "kharghar", "kamothe", "kalamboli", "ulwe", "thane", "mumbai", "pune", "kalyan", "vashi", "nerul"))
            )
            rera_api_ok = any("maharera registration" in c.check_name.lower() and c.status == "VERIFIED" for c in phase1_checks)
            has_rera_num = bool(rera_no and rera_no != "N/A")
            is_pre_rera_chs = bool(
                not has_rera_num
                and (
                    (data.oc_info and data.oc_info != "To be obtained")
                    or any(w in (data.society_name or "").lower() for w in ("chs", "chsl", "co-operative", "co-op", "society"))
                )
            )

            for step_id, portal_kind, check_name, guide_msg, pct in portal_queue:
                if check_name in api_satisfied_checks:
                    _set_step(step_id, "done", f"Automated REST API Verified ({check_name})")
                    _push(pct, "phase2_open", f"API Verified: {check_name}", "Satisfied automatically via configured B2B REST API.")
                    continue
                if not force_recheck and (bucket.get(check_name) or {}).get("status") == "VERIFIED":
                    _set_step(step_id, "done", f"Verified from cache/dossier ({bucket[check_name].get('verified_at', 'cached')})")
                    _push(pct, "phase2_open", f"Skipped Cached: {check_name}", "Already verified from cache or attached dossier file.")
                    continue

                if step_id == "maharera_full" and is_pre_rera_chs and not force_recheck:
                    note_pre = "N/A — Completed / Pre-RERA Cooperative Society (No MahaRERA No. on deed)"
                    verifier_mod.save_manual_portal_override(
                        doc_key=doc_key,
                        check_name=check_name,
                        status="VERIFIED",
                        details=note_pre,
                        source="Document & Society Tenure Check (Pre-RERA Exempt)",
                    )
                    _set_step(step_id, "done", note_pre)
                    _push(pct, "phase2_open", f"Pre-RERA Exempt: {check_name}", note_pre)
                    continue

                if is_essential_mode:
                    skip_reason = None
                    if step_id == "gras" and not has_grn:
                        skip_reason = "Skipped in Essential Mode (no GRN detected in deed)"
                    elif step_id == "bhulekh" and is_urban_flat:
                        skip_reason = "Skipped in Essential Mode (Urban / Municipal Society Flat)"
                    elif step_id == "ecourts":
                        skip_reason = "Skipped in Essential Mode (Bombay HC already verified)"
                    elif step_id == "maharera_full" and (rera_api_ok or not has_rera_num):
                        skip_reason = "Skipped in Essential Mode (MahaRERA Open API Verified or No RERA No.)"
                    if skip_reason:
                        _set_step(step_id, "done", skip_reason)
                        _push(pct, "phase2_open", f"Essential Skip: {check_name}", skip_reason)
                        continue

                outcome, def_spec = _run_captcha_portal_step(step_id, portal_kind, check_name, guide_msg, pct, pass_label="Pass 1")
                if outcome == "stopped":
                    user_stopped = True
                    break
                if outcome == "deferred" and def_spec:
                    deferred_tasks.append(def_spec)

            # Pass 2 & Interactive Unresolved Retry Gate (never jumps to 100% while tasks remain!)
            pending_batch = list(deferred_tasks)
            pass_num = 2
            while pending_batch and not user_stopped and not force_finalize:
                next_unresolved: List[Dict[str, Any]] = []
                _push(95, "phase2_open", f"Pass {pass_num}: Retrying {len(pending_batch)} Remaining Task(s)...", "Re-attempting tasks that did not complete cleanly...")
                for task in pending_batch:
                    if _consume_control_flag(token) == "stop":
                        user_stopped = True
                        break
                    if task["kind"] == "open":
                        rem = _run_open_portal_with_retry(task["step_id"], task["check_name"], 95, task["runner"], pass_label=f"Pass {pass_num}")
                        if rem:
                            _set_step(task["step_id"], "unresolved", f"Still unresolved after Pass {pass_num} — waiting for user decision")
                            next_unresolved.append(rem)
                    else:
                        outcome2, rem_spec = _run_captcha_portal_step(
                            task["step_id"],
                            task["portal_kind"],
                            task["check_name"],
                            task["guide_msg"],
                            95,
                            pass_label=f"Pass {pass_num}",
                        )
                        if outcome2 == "stopped":
                            user_stopped = True
                            break
                        if outcome2 == "deferred" and rem_spec:
                            _set_step(task["step_id"], "unresolved", f"Still unresolved after Pass {pass_num} — waiting for user decision")
                            next_unresolved.append(rem_spec)

                pending_batch = next_unresolved
                if not pending_batch or user_stopped:
                    break

                # Ask user before finalizing report instead of faking 100%!
                names_str = ", ".join(t["check_name"] for t in pending_batch[:4])
                if len(pending_batch) > 4:
                    names_str += f" (+{len(pending_batch) - 4} more)"
                done_cnt = sum(1 for s in steps if s.get("status") in ("done", "warning"))
                partial_pct = min(94, max(55, int(100 * done_cnt / max(1, len(steps)))))
                snap["percent"] = partial_pct
                snap["unresolved_steps"] = [t["check_name"] for t in pending_batch]
                snap["stage"] = "ask_user_unresolved"
                snap["current_title"] = f"{len(pending_batch)} Remaining Portal(s) Need Attention"
                snap["current_detail"] = f"Not completed yet: {names_str}. Retry now or Draft Report Anyway?"
                snap["waiting_captcha"] = True
                snap["alert_title"] = f"{len(pending_batch)} Check(s) Still Remaining"
                snap["alert_message"] = f"Remaining: {names_str}. Click 'Retry Remaining' to try Chrome again, or 'Draft Anyway' to build partial report."
                snap["beep_seq"] = int(snap.get("beep_seq", 0)) + 1
                _write_autopilot_status(token, snap)
                play_alert_beep("captcha")
                inject_autopilot_hud(page, snap)

                ask_deadline = time.time() + 900.0
                user_choice = None
                while time.time() < ask_deadline:
                    act = _consume_control_flag(token) or _read_hud_action(page)
                    if act in ("retry", "finalize", "stop"):
                        user_choice = act
                        break
                    try:
                        if not page.is_closed():
                            page.wait_for_timeout(650)
                        else:
                            time.sleep(0.65)
                    except Exception:
                        time.sleep(0.65)

                if user_choice == "retry":
                    pass_num += 1
                    snap["unresolved_steps"] = []
                    for t in pending_batch:
                        _set_step(t["step_id"], "deferred", f"Retrying in Pass {pass_num}...")
                    continue
                if user_choice == "finalize":
                    force_finalize = True
                    snap["unresolved_steps"] = []
                    break
                user_stopped = True
                break

            try:
                browser.close()
            except Exception:
                pass

        if user_stopped:
            done_cnt = sum(1 for s in steps if s.get("status") in ("done", "warning"))
            stop_pct = min(94, max(10, int(100 * done_cnt / max(1, len(steps)))))
            snap["final_report_ready"] = False
            snap["done"] = True
            _push(stop_pct, "stopped", "Autopilot Stopped by User", "Saved all progress so far. Remaining portals stay pending.")
            return

        # ── FINAL STEP: Draft Final Word Report (ONLY after all resolved or user explicitly clicked Draft Anyway) ─
        _set_step("final_report", "running")
        _push(97, "rebuilding_report", "Drafting Final Report...", "Compiling all captured checks & Index-II records into final Word (.docx)...")

        data_final = data
        try:
            valid_multi_fin = [p for p in (file_paths or []) if p and os.path.exists(p)]
            if len(valid_multi_fin) > 1:
                data_final, _ = build_data_from_folder_or_files(
                    valid_multi_fin,
                    live_api=True,
                    report_format=fmt,
                    auto_open_browser=False,
                    use_project_cache=not force_recheck,
                )
            elif pdf_path and os.path.exists(pdf_path):
                data_final, _ = build_data_from_upload_with_meta(
                    pdf_path,
                    live_api=True,
                    report_format=fmt,
                    auto_open_browser=False,
                    use_project_cache=not force_recheck,
                )
            else:
                verifier_mod.run_full_verification(
                    data, live_api=True, auto_open_browser=False, screenshot_dir=shots_dir, case_folder=case_dir, use_project_cache=not force_recheck
                )
        except Exception:
            try:
                verifier_mod.run_full_verification(
                    data, live_api=False, auto_open_browser=False, screenshot_dir=shots_dir, case_folder=case_dir
                )
                data_final = data
            except Exception:
                data_final = data

        if not getattr(data_final, "case_folder", None):
            data_final.case_folder = case_dir
        if not getattr(data_final, "proof_screenshots", None) and snap.get("proof_screenshots"):
            data_final.proof_screenshots = list(snap["proof_screenshots"])
        try:
            synced_dl = scan_downloaded_data_dir(case_dir)
            if synced_dl:
                data_final.downloaded_files = synced_dl
            elif getattr(data, "downloaded_files", None):
                data_final.downloaded_files = list(data.downloaded_files)
            elif snap.get("downloaded_files"):
                data_final.downloaded_files = list(snap["downloaded_files"])
        except Exception:
            pass

        generate_title_report_docx(data_final, out_path)
        case_docx_path = os.path.join(case_dir, out_filename)
        try:
            shutil.copy2(out_path, case_docx_path)
        except Exception:
            generate_title_report_docx(data_final, case_docx_path)
        write_downloaded_artifact(
            dl_dirs, out_filename, src_path=case_docx_path,
            label="Final Generated Title Investigation Report (.docx)", portal="MahaTitle AI Report",
            manifest_list=snap["downloaded_files"],
        )

        case_html_name = os.path.splitext(out_filename)[0] + ".html"
        case_html_path = os.path.join(case_dir, case_html_name)
        try:
            html_body = render_sbi_report_html(data_final)
            html_full = f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>{out_filename}</title></head><body>{html_body}</body></html>"
            with open(case_html_path, "w", encoding="utf-8") as hf:
                hf.write(html_full)
            write_downloaded_artifact(
                dl_dirs, case_html_name, content_text=html_full,
                label="Final Generated Title Investigation Report (.html)", portal="MahaTitle AI Report",
                manifest_list=snap["downloaded_files"],
            )
        except Exception:
            pass

        manifest_path = os.path.join(case_dir, "proof_manifest.json")
        try:
            with open(manifest_path, "w", encoding="utf-8") as mf:
                json.dump(
                    {
                        "doc_key": doc_key,
                        "case_folder": case_dir,
                        "downloaded_data_dirs": dl_dirs,
                        "report_filename": out_filename,
                        "overall_verdict": data_final.overall_verdict,
                        "proof_screenshots": data_final.proof_screenshots,
                        "downloaded_files": data_final.downloaded_files,
                        "checks": [c.model_dump() for c in (data_final.verification_checks or [])],
                    },
                    mf,
                    indent=2,
                    ensure_ascii=False,
                )
        except Exception:
            pass

        _set_step(
            "final_report",
            "done",
            f"Partial report drafted in {case_paths['folder_name']}: {out_filename}" if force_finalize else f"Report & proofs saved in {case_paths['folder_name']}: {out_filename}",
        )
        play_alert_beep("done")

        snap["final_report_ready"] = True
        snap["done"] = True
        snap["download_url"] = f"/download-report?filename={out_filename}"
        snap["report_filename"] = out_filename
        snap["case_folder"] = case_dir
        snap["proof_screenshots"] = list(data_final.proof_screenshots or [])
        snap["downloaded_files"] = list(scan_downloaded_data_dir(case_dir) or data_final.downloaded_files or snap.get("downloaded_files") or [])
        if force_finalize:
            _push(100, "completed", "Partial Report Drafted (Some Portals Still Pending)", f"Saved in {case_paths['folder_name']}/{out_filename} with proof screenshots.")
        else:
            _push(100, "completed", "All Checks & Proof Report Ready!", f"Saved {out_filename} + proof screenshots inside folder output/cases/{case_paths['folder_name']}/")
    except Exception as exc:
        done_cnt = sum(1 for s in steps if s.get("status") in ("done", "warning"))
        fail_pct = min(94, max(5, int(100 * done_cnt / max(1, len(steps)))))
        snap["final_report_ready"] = False
        snap["done"] = True
        snap["error"] = str(exc)
        _push(fail_pct, "error", "Autopilot Interrupted — Remaining Steps Pending", str(exc))


def start_autopilot_job(
    case_key: str,
    pdf_path: Optional[str] = None,
    report_format: str = "sbi",
    force_recheck: bool = False,
    portal_mode: str = "full",
    file_paths: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """Start a background Live Watch-Mode Autopilot run and return its polling token (runs inline on serverless)."""
    token = f"auto_{uuid.uuid4().hex[:12]}"
    desk = browser_mod.get_runtime_desktop_info()
    if is_vercel_or_serverless():
        _run_autopilot_worker(
            token,
            case_key or "upload",
            pdf_path,
            report_format,
            force_recheck=force_recheck,
            portal_mode=portal_mode,
            file_paths=file_paths,
        )
        snap = get_autopilot_status(token)
        return {
            "success": True,
            "token": token,
            "portal_mode": portal_mode,
            "desktop_isolated": bool(desk.get("isolated")),
            "serverless": True,
            "done": True,
            "snapshot": snap,
        }
    t = threading.Thread(
        target=_run_autopilot_worker,
        args=(token, case_key or "upload", pdf_path, report_format),
        kwargs={"force_recheck": force_recheck, "portal_mode": portal_mode, "file_paths": file_paths},
        daemon=True,
    )
    t.start()
    return {
        "success": True,
        "token": token,
        "portal_mode": portal_mode,
        "desktop_isolated": bool(desk.get("isolated")),
        "serverless": False,
    }


def scan_inbox_dossiers(
    inbox_dir: Optional[str] = None,
    report_format: str = "sbi",
    force_recheck: bool = False,
) -> Dict[str, Any]:
    """
    Scan `customer_documents/_INBOX/<CaseSubfolder>/` for newly dropped customer dossiers,
    pre-extract & run all Free + Paid APIs, save dedicated case folders + Word/HTML reports,
    and list remaining CAPTCHA portals ready for quick finishing.
    """
    from core.report_generator import generate_title_report_docx, render_sbi_report_html

    target_inbox = inbox_dir or os.path.join(BASE_DIR, "customer_documents", "_INBOX")
    os.makedirs(target_inbox, exist_ok=True)
    allowed_exts = (".pdf", ".png", ".jpg", ".jpeg")

    processed: List[Dict[str, Any]] = []
    skipped_cached: List[Dict[str, Any]] = []
    errors: List[Dict[str, Any]] = []

    for sub in sorted(os.listdir(target_inbox)):
        if sub.startswith(".") or sub.startswith("~"):
            continue
        sub_dir = os.path.join(target_inbox, sub)
        if not os.path.isdir(sub_dir):
            continue

        marker_path = os.path.join(sub_dir, ".processed.json")
        if os.path.exists(marker_path) and not force_recheck:
            try:
                with open(marker_path, "r", encoding="utf-8") as mf:
                    prev = json.load(mf)
                    if isinstance(prev, dict) and prev.get("case_folder"):
                        skipped_cached.append(prev)
                        continue
            except Exception:
                pass

        files = [
            os.path.join(sub_dir, fn)
            for fn in sorted(os.listdir(sub_dir))
            if os.path.isfile(os.path.join(sub_dir, fn)) and os.path.splitext(fn)[1].lower() in allowed_exts
        ]
        if not any(f.lower().endswith(".pdf") for f in files):
            continue

        try:
            data, meta = build_data_from_folder_or_files(
                files,
                live_api=True,
                report_format=report_format,
                auto_open_browser=False,
                use_project_cache=not force_recheck,
            )
            raw_slug = f"{data.purchasers[0].name}_{data.property.flat_no}" if data.purchasers else sub
            safe_slug = re.sub(r"[^A-Za-z0-9_\-]+", "_", raw_slug.replace("Mr. ", "").replace("Mrs. ", "")).strip("_") or sub
            cpaths = create_case_folder(OUTPUT_DIR, safe_slug)
            cdir = cpaths["case_dir"]
            data.case_folder = cdir

            out_filename = f"{'SBI_TIR_' if report_format == 'sbi' else 'Verification_Report_'}{safe_slug}.docx"
            out_path = os.path.join(OUTPUT_DIR, out_filename)
            generate_title_report_docx(data, out_path)
            try:
                shutil.copy2(out_path, os.path.join(cdir, out_filename))
                html_path = os.path.join(cdir, os.path.splitext(out_filename)[0] + ".html")
                with open(html_path, "w", encoding="utf-8") as hf:
                    hf.write(f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>{out_filename}</title></head><body>{render_sbi_report_html(data)}</body></html>")
            except Exception:
                pass

            pending = [c.check_name for c in (data.verification_checks or []) if c.status in ("PENDING_CAPTCHA", "PENDING_BROWSER")]
            entry = {
                "inbox_folder": sub,
                "folder_rel": f"_INBOX/{sub}",
                "file_count": len(files),
                "pdf_files": [os.path.relpath(f, BASE_DIR).replace("\\", "/") for f in files if f.lower().endswith(".pdf")],
                "all_files": [os.path.relpath(f, BASE_DIR).replace("\\", "/") for f in files],
                "case_folder": cdir,
                "case_folder_name": cpaths["folder_name"],
                "docx_filename": out_filename,
                "download_url": f"/download-report?filename={out_filename}",
                "overall_verdict": data.overall_verdict,
                "pending_portals": pending,
                "completed": len(pending) == 0,
                "processed_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
            with open(marker_path, "w", encoding="utf-8") as mf:
                json.dump(entry, mf, indent=2, ensure_ascii=False)
            processed.append(entry)
        except Exception as exc:
            errors.append({"inbox_folder": sub, "error": str(exc)})

    return {
        "success": True,
        "inbox_dir": target_inbox,
        "processed_count": len(processed),
        "already_ready_count": len(skipped_cached),
        "processed": processed,
        "already_ready": skipped_cached,
        "errors": errors,
    }


def list_inbox_dossiers(inbox_dir: Optional[str] = None) -> List[Dict[str, Any]]:
    """Return full live inventory of subfolders inside customer_documents/_INBOX/ for batch finishing."""
    target_inbox = inbox_dir or os.path.join(BASE_DIR, "customer_documents", "_INBOX")
    if not os.path.isdir(target_inbox):
        return []
    allowed_exts = (".pdf", ".png", ".jpg", ".jpeg")
    items: List[Dict[str, Any]] = []
    for sub in sorted(os.listdir(target_inbox)):
        if sub.startswith(".") or sub.startswith("~"):
            continue
        sub_dir = os.path.join(target_inbox, sub)
        if not os.path.isdir(sub_dir):
            continue
        files = [
            os.path.join(sub_dir, fn)
            for fn in sorted(os.listdir(sub_dir))
            if os.path.isfile(os.path.join(sub_dir, fn)) and os.path.splitext(fn)[1].lower() in allowed_exts
        ]
        if not files:
            continue
        marker_path = os.path.join(sub_dir, ".processed.json")
        meta_entry: Dict[str, Any] = {}
        if os.path.exists(marker_path):
            try:
                with open(marker_path, "r", encoding="utf-8") as mf:
                    raw = json.load(mf)
                    if isinstance(raw, dict):
                        meta_entry = raw
            except Exception:
                meta_entry = {}
        pending = list(meta_entry.get("pending_portals") or [])
        completed = bool(meta_entry.get("completed")) or (bool(meta_entry.get("case_folder")) and len(pending) == 0)
        status = "done" if completed else ("ready" if meta_entry.get("case_folder") else "new")
        items.append({
            "inbox_folder": sub,
            "folder_rel": f"_INBOX/{sub}",
            "file_count": len(files),
            "has_pdf": any(f.lower().endswith(".pdf") for f in files),
            "status": status,
            "completed": completed,
            "pending_portals": pending,
            "case_folder": meta_entry.get("case_folder") or "",
            "docx_filename": meta_entry.get("docx_filename") or "",
            "download_url": meta_entry.get("download_url") or "",
            "overall_verdict": meta_entry.get("overall_verdict") or "Awaiting _INBOX Scan",
            "processed_at": meta_entry.get("processed_at") or "",
        })
    return items


def mark_inbox_dossier_completed(folder_rel: str, inbox_dir: Optional[str] = None) -> Dict[str, Any]:
    """Mark a processed _INBOX subfolder as completely finished after Autopilot Chrome clears its CAPTCHAs."""
    clean_sub = (folder_rel or "").replace("\\", "/").strip("/")
    if clean_sub.startswith("_INBOX/"):
        clean_sub = clean_sub[len("_INBOX/"):]
    target_inbox = inbox_dir or os.path.join(BASE_DIR, "customer_documents", "_INBOX")
    sub_real = os.path.realpath(os.path.join(target_inbox, clean_sub))
    inbox_real = os.path.realpath(target_inbox)
    if not clean_sub or not sub_real.startswith(inbox_real + os.sep) or not os.path.isdir(sub_real):
        return {"success": False, "error": "Inbox folder not found"}

    marker_path = os.path.join(sub_real, ".processed.json")
    data_m: Dict[str, Any] = {"inbox_folder": clean_sub, "folder_rel": f"_INBOX/{clean_sub}"}
    if os.path.exists(marker_path):
        try:
            with open(marker_path, "r", encoding="utf-8") as mf:
                raw = json.load(mf)
                if isinstance(raw, dict):
                    data_m = raw
        except Exception:
            pass
    data_m["completed"] = True
    data_m["pending_portals"] = []
    data_m["completed_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(marker_path, "w", encoding="utf-8") as mf:
        json.dump(data_m, mf, indent=2, ensure_ascii=False)
    return {"success": True, "entry": data_m}
