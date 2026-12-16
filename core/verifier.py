"""
Free Public API & Forensic Document Verification Engine for Maharashtra Property Agreements.

Uses only zero-cost, open public endpoints and deterministic mathematical/cryptographic validators.
Never bypasses CAPTCHAs or authentication gates; CAPTCHA-gated official portals are flagged as
PENDING_CAPTCHA with direct verification links for manual inspection.
"""

import base64
import concurrent.futures
import json
import os
import re
import time
from datetime import datetime
from typing import Any, Callable, Dict, List, Optional, Tuple
from urllib.parse import urljoin

import pymupdf
import requests
from bs4 import BeautifulSoup

from core.app_paths import get_data_dir
from core.models import TitleInvestigationData, VerificationCheck

HTTP_TIMEOUT = 25
USER_AGENT = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
OSM_USER_AGENT = "MahaTitleAI-Verifier/1.0"
_MAHARERA_CERT_CACHE: Dict[Tuple[str, str], Tuple[float, str]] = {}
_MAHARERA_SEARCH_CACHE: Dict[str, Tuple[float, VerificationCheck, Optional[Tuple[str, str]]]] = {}
_PMC_LIST_CACHE: Dict[str, Tuple[float, List[Tuple[str, List[str]]]]] = {}
_PMC_PDF_BYTES_CACHE: Dict[str, Tuple[str, bytes]] = {}
_CERT_CACHE_TTL_SEC = 1800  # 30 min cache prevents rate-limits and repeated PDF downloads
VERIFIED_PORTALS_PATH = os.path.join(
    get_data_dir(),
    "output",
    "verified_portals.json",
)
PROJECT_CACHE_PATH = os.path.join(
    get_data_dir(),
    "output",
    "project_cache.json",
)


def resolve_project_key(data: TitleInvestigationData, rera_no: str = "") -> str:
    """Resolve building/project-level cache key across flats in the same MahaRERA or Plot+Sector."""
    r_no = (rera_no or "").strip().upper()
    if not r_no or r_no == "N/A":
        r_no = next(
            (a.reference_no.strip().upper() for a in (data.approvals or []) if "rera" in (a.authority + a.document_type).lower() and a.reference_no.strip().upper() not in ("", "N/A", "NOT DETECTED")),
            "",
        )
    if r_no.startswith("P5"):
        return f"RERA:{r_no}"
    plot = (data.property.plot_no or "").strip().upper()
    if plot and plot != "NOT DETECTED":
        loc = f"{data.property.district}:{data.property.taluka}:{data.property.node_village}:{plot}:{data.property.sector_no}".upper()
        return f"PLOT:{loc}"
    return ""


def load_project_cache(file_path: Optional[str] = None, max_age_days: int = 7) -> Dict[str, dict]:
    """Load fresh (< max_age_days) project-level verification cache."""
    target_path = file_path or PROJECT_CACHE_PATH
    if not os.path.exists(target_path):
        return {}
    try:
        with open(target_path, "r", encoding="utf-8") as f:
            raw = json.load(f)
        if not isinstance(raw, dict):
            return {}
        now_ts = time.time()
        max_age_sec = max_age_days * 86400
        return {
            k: v for k, v in raw.items()
            if isinstance(v, dict) and (now_ts - float(v.get("cached_ts") or 0)) <= max_age_sec
        }
    except Exception:
        return {}


def save_project_cache_entry(
    project_key: str,
    checks_map: Dict[str, Any],
    coords: Optional[Tuple[str, str]] = None,
    file_path: Optional[str] = None,
) -> None:
    """Save VERIFIED project-wide checks (RERA/PMC/NIAMS/GPS) so sibling flats verify instantly."""
    if not project_key:
        return
    target_path = file_path or PROJECT_CACHE_PATH
    os.makedirs(os.path.dirname(target_path), exist_ok=True)
    all_c = {}
    if os.path.exists(target_path):
        try:
            with open(target_path, "r", encoding="utf-8") as f:
                raw = json.load(f)
                if isinstance(raw, dict):
                    all_c = raw
        except Exception:
            all_c = {}
    entry = dict(all_c.get(project_key) or {})
    entry["cached_ts"] = time.time()
    entry["cached_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if coords:
        entry["coords"] = [coords[0], coords[1]]
    stored_checks = dict(entry.get("checks") or {})
    for cname, chk in checks_map.items():
        if chk and getattr(chk, "status", None) == "VERIFIED":
            stored_checks[cname] = chk.model_dump() if hasattr(chk, "model_dump") else dict(chk)
    entry["checks"] = stored_checks
    all_c[project_key] = entry
    try:
        with open(target_path, "w", encoding="utf-8") as f:
            json.dump(all_c, f, indent=2, ensure_ascii=False)
    except Exception:
        pass


def load_manual_portal_overrides(file_path: str = VERIFIED_PORTALS_PATH) -> Dict[str, Dict[str, dict]]:
    """Load human-CAPTCHA verified portal results keyed by document/RERA identifier."""
    if not os.path.exists(file_path):
        return {}
    try:
        with open(file_path, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_manual_portal_override(
    doc_key: str,
    check_name: str,
    status: str,
    details: str,
    source: Optional[str] = None,
    evidence_url: Optional[str] = None,
    file_path: str = VERIFIED_PORTALS_PATH,
    extra_data: Optional[Dict[str, Any]] = None,
) -> Dict[str, dict]:
    """Persist a human-CAPTCHA verified portal result so scripts and DOCX reports reflect it."""
    os.makedirs(os.path.dirname(file_path), exist_ok=True)
    store = load_manual_portal_overrides(file_path)
    bucket = store.setdefault(doc_key, {})
    entry: Dict[str, Any] = {
        "status": status,
        "details": details,
        "source": source,
        "evidence_url": evidence_url,
        "verified_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    if extra_data and isinstance(extra_data, dict):
        for k, v in extra_data.items():
            if v is not None:
                entry[k] = v
    bucket[check_name] = entry
    with open(file_path, "w", encoding="utf-8") as f:
        json.dump(store, f, indent=2, ensure_ascii=False)
    return bucket

# UIDAI Verhoeff tables for 12-digit Aadhaar checksum validation
_VERHOEFF_D = (
    (0, 1, 2, 3, 4, 5, 6, 7, 8, 9),
    (1, 2, 3, 4, 0, 6, 7, 8, 9, 5),
    (2, 3, 4, 0, 1, 7, 8, 9, 5, 6),
    (3, 4, 0, 1, 2, 8, 9, 5, 6, 7),
    (4, 0, 1, 2, 3, 9, 5, 6, 7, 8),
    (5, 9, 8, 7, 6, 0, 4, 3, 2, 1),
    (6, 5, 9, 8, 7, 1, 0, 4, 3, 2),
    (7, 6, 5, 9, 8, 2, 1, 0, 4, 3),
    (8, 7, 6, 5, 9, 3, 2, 1, 0, 4),
    (9, 8, 7, 6, 5, 4, 3, 2, 1, 0),
)
_VERHOEFF_P = (
    (0, 1, 2, 3, 4, 5, 6, 7, 8, 9),
    (1, 5, 7, 6, 2, 8, 3, 0, 9, 4),
    (5, 8, 0, 3, 7, 9, 6, 1, 4, 2),
    (8, 9, 1, 6, 0, 4, 3, 5, 2, 7),
    (9, 4, 5, 3, 1, 2, 6, 8, 7, 0),
    (4, 2, 8, 6, 5, 7, 3, 9, 0, 1),
    (2, 7, 9, 3, 8, 0, 6, 4, 1, 5),
    (7, 0, 4, 6, 9, 1, 3, 2, 5, 8),
)
_PAN_ENTITY_TYPES = {
    "P": "Individual",
    "F": "Partnership Firm",
    "C": "Company",
    "H": "HUF",
    "T": "Trust",
    "A": "AOP",
    "B": "BOI",
    "L": "Local Authority",
    "J": "Artificial Juridical Person",
    "G": "Government",
}


def validate_aadhaar_verhoeff(aadhaar_str: str) -> bool:
    """Validate a 12-digit Indian Aadhaar number using the Verhoeff checksum."""
    cleaned = re.sub(r"\s+", "", aadhaar_str or "")
    if not re.fullmatch(r"[2-9]\d{11}", cleaned):
        return False
    c = 0
    for idx, ch in enumerate(reversed(cleaned)):
        c = _VERHOEFF_D[c][_VERHOEFF_P[idx % 8][int(ch)]]
    return c == 0


def validate_pan_structure(pan: str) -> Tuple[bool, str]:
    """Validate Indian PAN regex and decode the 4th-character entity type."""
    code = (pan or "").strip().upper()
    if not re.fullmatch(r"[A-Z]{3}[ABCFGHLJPT][A-Z]\d{4}[A-Z]", code):
        return False, "Invalid PAN syntax"
    etype = _PAN_ENTITY_TYPES.get(code[3], f"Code({code[3]})")
    return True, etype


def verify_maharera_open(rera_no: str) -> Tuple[VerificationCheck, Optional[Tuple[str, str]]]:
    """
    Query MahaRERA's open public search and certificate endpoints (no CAPTCHA).
    Returns a VerificationCheck and optional (lat, lon) tuple from the project card.
    """
    search_url = f"https://www.maharera.maharashtra.gov.in/projects-search-result?project_name={rera_no}"
    if not rera_no or rera_no == "N/A":
        return VerificationCheck(
            check_name="MahaRERA Registration",
            source="MahaRERA Public Portal",
            status="WARNING",
            details="No MahaRERA registration number found in document.",
            evidence_url="https://www.maharera.maharashtra.gov.in/",
        ), None

    now_s = time.time()
    cached_s = _MAHARERA_SEARCH_CACHE.get(rera_no)
    if cached_s and (now_s - cached_s[0]) < _CERT_CACHE_TTL_SEC:
        return cached_s[1].model_copy(), cached_s[2]

    s = requests.Session()
    s.headers.update({"User-Agent": USER_AGENT})
    try:
        soup = None
        resp = None
        page_text = ""
        btn = None
        last_status = 0
        for attempt in range(4):
            if attempt > 0:
                delay = 2.5 * attempt
                if last_status == 429 and resp is not None:
                    try:
                        ra = float(resp.headers.get("Retry-After") or 0)
                        delay = max(delay, min(ra, 12.0))
                    except Exception:
                        delay = max(delay, 4.0)
                time.sleep(delay)
                s = requests.Session()
                s.headers.update({
                    "User-Agent": USER_AGENT,
                    "Cache-Control": "no-cache",
                    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
                    "Connection": "close",
                })
            q_params = {"project_name": rera_no}
            if attempt > 0:
                q_params["_"] = str(int(time.time() * 1000))
            resp = s.get(
                "https://www.maharera.maharashtra.gov.in/projects-search-result",
                params=q_params,
                timeout=HTTP_TIMEOUT,
            )
            last_status = resp.status_code
            if resp.status_code == 429 or resp.status_code >= 500:
                continue
            soup = BeautifulSoup(resp.text, "html.parser")
            page_text = soup.get_text(" ", strip=True)
            btn = soup.find(attrs={"data-qstr": True})
            if rera_no in page_text and btn:
                break

        if rera_no not in page_text or not btn:
            msg = (
                f"MahaRERA search endpoint temporarily rate-limited (HTTP {last_status}) for {rera_no}."
                if last_status in (429, 503)
                else f"No active open project card found on MahaRERA search for {rera_no}."
            )
            return VerificationCheck(
                check_name="MahaRERA Registration",
                source="MahaRERA Public Portal",
                status="WARNING",
                details=msg,
                evidence_url=search_url,
            ), None

        # Extract internal numeric ID used for public Form C / Form F modals
        proj_id = btn.get("data-qstr")

        last_mod_match = re.search(r"Last Modified\s+(\d{4}-\d{2}-\d{2})", page_text)
        last_mod = last_mod_match.group(1) if last_mod_match else "Unknown"

        coords = None
        route_match = re.search(r"([1-3]\d\.\d+)[,\s]+(7\d\.\d+)", resp.text)
        if route_match:
            coords = (route_match.group(1), route_match.group(2))

        cert_notes: List[str] = []
        if proj_id:
            now = time.time()
            for doc_type, label in [("DocProjectCert", "Form C"), ("DocProjectExtCert", "Form F")]:
                cache_key = (str(proj_id), doc_type)
                cached = _MAHARERA_CERT_CACHE.get(cache_key)
                if cached and (now - cached[0]) < _CERT_CACHE_TTL_SEC:
                    cert_notes.append(cached[1])
                    continue

                rate_limited = False
                for _attempt in range(3):
                    try:
                        if _attempt > 0:
                            time.sleep(1.2 * _attempt)
                        doc_resp = s.get(
                            "https://www.maharera.maharashtra.gov.in/project-document",
                            params={"id": proj_id, "type": doc_type},
                            headers={
                                "X-Requested-With": "XMLHttpRequest",
                                "Referer": search_url,
                                "Connection": "close",
                            },
                            timeout=HTTP_TIMEOUT,
                        )
                        if doc_resp.status_code == 429 or doc_resp.status_code >= 500:
                            rate_limited = True
                            continue
                        b64_m = re.search(r"data:application/pdf;base64,([A-Za-z0-9+/=]+)", doc_resp.text)
                        if not b64_m:
                            continue
                        pdf_bytes = base64.b64decode(b64_m.group(1))
                        with pymupdf.open(stream=pdf_bytes, filetype="pdf") as pdf_doc:
                            cert_txt = "\n".join(p.get_text() for p in pdf_doc)
                        dated_m = re.search(r"Dated:\s*(\d{2}/\d{2}/\d{4})", cert_txt)
                        valid_m = re.search(r"commencing from\s*(\d{2}/\d{2}/\d{4})\s*and ending with\s*(\d{2}/\d{2}/\d{4})", cert_txt, re.I)
                        sup_m = re.search(r"supersedes and replaces the previous certificate.*?dated\s*(\d{2}/\d{2}/\d{4})", cert_txt, re.I | re.S)
                        orig_m = re.search(r"Original Project Completion date:\s*(\d{2}/\d{2}/\d{4})", cert_txt, re.I)
                        corr_m = re.search(r"Correction-1\s+(\d{2}/\d{2}/\d{4})", cert_txt)
                        parts = [f"{label} dated {dated_m.group(1) if dated_m else '?'}"]
                        if valid_m:
                            parts.append(f"valid {valid_m.group(1)}–{valid_m.group(2)}")
                        if orig_m:
                            parts.append(f"orig completion {orig_m.group(1)}")
                        if corr_m:
                            parts.append(f"Correction-1 u/s 14(2) on {corr_m.group(1)}")
                        if sup_m:
                            parts.append(f"supersedes {sup_m.group(1)}")
                        note = ", ".join(parts)
                        _MAHARERA_CERT_CACHE[cache_key] = (time.time(), note)
                        cert_notes.append(note)
                        rate_limited = False
                        break
                    except Exception:
                        continue
                if rate_limited:
                    cert_notes.append(f"{label} PDF temporarily rate-limited by MahaRERA (HTTP 429)")

        details = f"Verified active record on MahaRERA (ID #{proj_id or 'N/A'}, Last Modified {last_mod}). "
        if cert_notes:
            details += " | ".join(cert_notes) + "."
        res_chk = VerificationCheck(
            check_name="MahaRERA Registration & Certificates",
            source="www.maharera.maharashtra.gov.in (Open Search + Form C/F)",
            status="VERIFIED",
            details=details,
            evidence_url=search_url,
        )
        if len(cert_notes) == 2 and all("HTTP 429" not in n for n in cert_notes):
            _MAHARERA_SEARCH_CACHE[rera_no] = (time.time(), res_chk.model_copy(), coords)
        return res_chk, coords
    except Exception as exc:
        return VerificationCheck(
            check_name="MahaRERA Registration & Certificates",
            source="www.maharera.maharashtra.gov.in",
            status="ERROR",
            details=f"Could not reach MahaRERA open endpoint: {exc}",
            evidence_url=search_url,
        ), None


def verify_pmc_town_planning(
    plot_no: str,
    promoter_keyword: str = "",
    building_keyword: str = "",
) -> VerificationCheck:
    """
    Query Panvel Municipal Corporation's public C.C. and O.C. PDF tables (no CAPTCHA).
    """
    pmc_url = "https://panvelcorporation.maharashtra.gov.in/town_planning_department"
    s = requests.Session()
    s.headers.update({"User-Agent": USER_AGENT})
    try:
        now = time.time()
        cached_pmc = _PMC_LIST_CACHE.get("pmc_2025_2026")
        if cached_pmc and (now - cached_pmc[0]) < _CERT_CACHE_TTL_SEC:
            parsed_pdfs = cached_pmc[1]
        else:
            resp = s.get(pmc_url, timeout=HTTP_TIMEOUT)
            soup = BeautifulSoup(resp.text, "html.parser")
            target_pdfs: List[Tuple[str, str]] = []
            for tr in soup.find_all("tr"):
                cols = [td.get_text(" ", strip=True) for td in tr.find_all(["td", "th"])]
                title = " ".join(cols)
                a = tr.find("a", href=True)
                if a and ".pdf" in a["href"].lower() and any(y in title for y in ("2025", "2026")):
                    if "C.C." in title or "O.C." in title:
                        target_pdfs.append((title, urljoin("https://panvelcorporation.maharashtra.gov.in/", a["href"])))

            parsed_pdfs = []
            for title, pdf_url in target_pdfs:
                pdf_resp = s.get(pdf_url, timeout=25)
                if pdf_resp.content:
                    _PMC_PDF_BYTES_CACHE[title] = (pdf_url, pdf_resp.content)
                with pymupdf.open(stream=pdf_resp.content, filetype="pdf") as doc:
                    pages_txt = [page.get_text() for page in doc]
                parsed_pdfs.append((title, pages_txt))
            if parsed_pdfs:
                _PMC_LIST_CACHE["pmc_2025_2026"] = (time.time(), parsed_pdfs)

        keywords = []
        for raw_kw in (promoter_keyword, building_keyword):
            clean_kw = re.sub(r"[^a-z0-9]", "", (raw_kw or "").lower())
            if len(clean_kw) >= 4 and (raw_kw or "").strip().lower() not in [k.lower() for k in keywords]:
                keywords.append((raw_kw or "").strip())

        if not keywords or not plot_no or plot_no == "Not Detected":
            return VerificationCheck(
                check_name="PMC Building Permission (CC / OC)",
                source="panvelcorporation.maharashtra.gov.in (Public CC/OC PDFs)",
                status="WARNING",
                details=f"Promoter/project keyword unavailable for automatic PMC CC lookup (Plot '{plot_no}').",
                evidence_url=pmc_url,
            )

        cc_matches: List[str] = []
        oc_matches: List[str] = []
        plot_pat = re.compile(rf"\b{re.escape(str(plot_no).strip())}\b")
        for title, pages_txt in parsed_pdfs:
            for txt in pages_txt:
                low = txt.lower()
                matched_kw = next((kw for kw in keywords if kw.lower() in low), None)
                if matched_kw and plot_pat.search(txt):
                    lines = [ln.strip() for ln in txt.splitlines() if ln.strip() and ln.strip() != "-"]
                    matched_row = None
                    for idx, ln in enumerate(lines):
                        if matched_kw.lower() in ln.lower():
                            cand_slice = lines[idx:min(len(lines), idx + 12)]
                            if plot_pat.search(" ".join(cand_slice)):
                                matched_row = cand_slice
                                break
                    if not matched_row:
                        continue
                    snippet = " | ".join(matched_row)
                    entry = f"{title}: matched ({snippet[:280]})"
                    if "O.C." in title:
                        oc_matches.append(entry)
                    else:
                        cc_matches.append(entry)
                    break

        if cc_matches or oc_matches:
            if cc_matches:
                oc_note = "No Occupancy Certificate (O.C.) found in 2025–2026 PMC O.C. lists." if not oc_matches else f"O.C. match: {oc_matches[0]}"
                summary = f"Confirmed in official PMC list — {cc_matches[0]}. {oc_note}"
            else:
                summary = f"Confirmed O.C. in official PMC list — {oc_matches[0]}."
            return VerificationCheck(
                check_name="PMC Building Permission (CC / OC)",
                source="panvelcorporation.maharashtra.gov.in (Public CC/OC PDFs)",
                status="VERIFIED",
                details=summary,
                evidence_url=pmc_url,
            )
        return VerificationCheck(
            check_name="PMC Building Permission (CC / OC)",
            source="panvelcorporation.maharashtra.gov.in (Public CC/OC PDFs)",
            status="WARNING",
            details=f"No direct match for '{keywords[0]}' + Plot '{plot_no}' in 2025/2026 PMC CC/OC lists.",
            evidence_url=pmc_url,
        )
    except Exception as exc:
        return VerificationCheck(
            check_name="PMC Building Permission (CC / OC)",
            source="panvelcorporation.maharashtra.gov.in",
            status="ERROR",
            details=f"PMC Town Planning check error: {exc}",
            evidence_url=pmc_url,
        )


def verify_pincode_api(pins: Dict[str, str]) -> VerificationCheck:
    """Verify PIN codes via India Post's free Postal PIN Code API."""
    s = requests.Session()
    s.headers.update({"User-Agent": USER_AGENT})
    verified_parts: List[str] = []
    warnings: List[str] = []

    for label, pin in pins.items():
        try:
            r = s.get(f"https://api.postalpincode.in/pincode/{pin}", timeout=12)
            payload = r.json()[0]
            if payload.get("Status") == "Success" and payload.get("PostOffice"):
                po = payload["PostOffice"][0]
                verified_parts.append(f"{label} ({pin} -> {po['Name']}, {po['Block']}, {po['District']})")
            else:
                warnings.append(f"{label} ({pin} -> Not found)")
        except Exception as exc:
            warnings.append(f"{label} ({pin} -> Err: {exc})")

    status = "VERIFIED" if not warnings else ("WARNING" if verified_parts else "ERROR")
    details = "; ".join(verified_parts + warnings)
    return VerificationCheck(
        check_name="Postal PIN & Address Geo-Match",
        source="api.postalpincode.in (Free India Post API)",
        status=status,
        details=details,
        evidence_url="https://api.postalpincode.in/pincode/410206",
    )


def verify_osm_coordinates(lat: str, lon: str, expected_location: str = "") -> VerificationCheck:
    """Reverse-geocode MahaRERA coordinates using OpenStreetMap Nominatim free API."""
    url = f"https://nominatim.openstreetmap.org/reverse?lat={lat}&lon={lon}&format=jsonv2"
    try:
        r = requests.get(url, headers={"User-Agent": OSM_USER_AGENT}, timeout=12)
        data = r.json()
        addr = data.get("address", {})
        summary = ", ".join(filter(None, [addr.get("suburb"), addr.get("city"), addr.get("county"), addr.get("state_district"), addr.get("state")]))
        haystack = (summary + " " + data.get("display_name", "")).lower()
        tokens = [t.lower() for t in re.findall(r"[A-Za-z]{4,}", expected_location or "") if t.lower() not in ("not", "detected", "east", "west", "maharashtra", "taluka", "district")]
        loc_match = ("maharashtra" in haystack) and (not tokens or any(t in haystack for t in tokens))
        return VerificationCheck(
            check_name="Project GPS Geolocation Match",
            source="nominatim.openstreetmap.org (Free Geocoder API)",
            status="VERIFIED" if loc_match else "WARNING",
            details=f"MahaRERA coords ({lat}, {lon}) resolve to: {summary or data.get('display_name', 'Unknown')}.",
            evidence_url=f"https://www.openstreetmap.org/?mlat={lat}&mlon={lon}#map=17/{lat}/{lon}",
        )
    except Exception as exc:
        return VerificationCheck(
            check_name="Project GPS Geolocation Match",
            source="nominatim.openstreetmap.org",
            status="ERROR",
            details=f"Nominatim check failed: {exc}",
        )


def verify_stamp_duty_and_valuation(data: TitleInvestigationData) -> VerificationCheck:
    """Verify Maharashtra Stamp Act Art. 25(b) math (7% MMRDA / 6% concession or NMMC slab), Reg Fee cap, and Valuation math."""
    reg = data.registration
    base = max(reg.consideration_amount, reg.market_value)
    expected_sd_6 = round(base * 0.06, 2)
    expected_sd_5 = round(base * 0.05, 2)
    expected_cess_1 = round(base * 0.01, 2)
    expected_total_7 = expected_sd_6 + expected_cess_1
    expected_rf = min(30000.0, round(base * 0.01, 2))
    is_mumbai_female = (
        "mumbai" in (data.property.district or "").lower()
        and any(any(tit in (p.name or "").lower() for tit in ("mrs", "smt", "ms.", "kumari", "shrimati", "miss ")) for p in (data.purchasers or []))
    )

    if reg.stamp_duty_paid == 0 and reg.registration_fee_paid == 0 and base > 0:
        return VerificationCheck(
            check_name="Stamp Duty, Surcharge & Reg Fee Math",
            source="Maharashtra Stamp Act Art. 25(b) Validator",
            status="WARNING",
            details=(
                f"Document appears unregistered / draft (Paid: ₹0). Base = ₹{base:,.0f}; estimated "
                f"6%–7% SD+Cess (₹{expected_sd_6:,.0f}–₹{expected_total_7:,.0f}) + ₹{expected_rf:,.0f} Reg Fee payable prior to registration."
            ),
        )

    sd_7_ok = abs(reg.stamp_duty_paid - expected_total_7) <= 10.0
    sd_6_ok = abs(reg.stamp_duty_paid - expected_sd_6) <= 10.0
    sd_5_ok = is_mumbai_female and (abs(reg.stamp_duty_paid - expected_sd_5) <= 10.0)
    sd_ok = sd_7_ok or sd_6_ok or sd_5_ok
    rf_ok = abs(reg.registration_fee_paid - expected_rf) <= 1.0
    status = "VERIFIED" if (sd_ok and rf_ok) else "DISCREPANCY"
    slab_note = (
        "7% MMRDA Slab Matched" if sd_7_ok
        else ("5% Mumbai Female Rebate Matched" if sd_5_ok
        else ("6% Slab / Women-1% Rebate Matched" if sd_6_ok else "Stamp Duty Mismatch"))
    )
    details = (
        f"Base = max(Consideration ₹{reg.consideration_amount:,.0f}, Market Value ₹{reg.market_value:,.0f}) = ₹{base:,.0f}. "
        f"Expected 6%–7% (₹{expected_sd_6:,.0f}–₹{expected_total_7:,.0f}) [Paid: ₹{reg.stamp_duty_paid:,.0f} — {slab_note}]; "
        f"Reg Fee cap ₹{expected_rf:,.0f} [Paid: ₹{reg.registration_fee_paid:,.0f}]."
    )
    return VerificationCheck(
        check_name="Stamp Duty, Surcharge & Reg Fee Math",
        source="Maharashtra Stamp Act Art. 25(b) Validator",
        status=status,
        details=details,
    )


def verify_kyc_identities(pan_map: Dict[str, str], aadhaar_map: Dict[str, str]) -> VerificationCheck:
    """Run PAN syntax/entity decoding and UIDAI Verhoeff checksum across KYC IDs."""
    pan_ok, pan_bad = [], []
    for who, pan in pan_map.items():
        ok, info = validate_pan_structure(pan)
        if ok:
            pan_ok.append(f"{who}: {pan} ({info})")
        else:
            pan_bad.append(f"{who}: {pan} ({info})")

    aad_ok, aad_bad = [], []
    for who, num in aadhaar_map.items():
        if validate_aadhaar_verhoeff(num):
            aad_ok.append(f"{who}: XXXX-XXXX-{num.replace(' ', '')[-4:]}")
        else:
            aad_bad.append(f"{who}: INVALID CHECKSUM")

    all_ok = not pan_bad and not aad_bad
    return VerificationCheck(
        check_name="PAN Format & Aadhaar Verhoeff Checksum",
        source="Cryptographic Verhoeff + Income Tax PAN Rules",
        status="VERIFIED" if all_ok else "DISCREPANCY",
        details=f"Valid PANs ({len(pan_ok)}): {', '.join(pan_ok[:4])}{'...' if len(pan_ok) > 4 else ''}. Valid Aadhaar Verhoeff ({len(aad_ok)}/{len(aadhaar_map)}).",
    )


def get_captcha_gated_portal_checks(data: TitleInvestigationData, rera_proj_id: Optional[str] = None) -> List[VerificationCheck]:
    """Return accurate PENDING_CAPTCHA status entries tailored dynamically to the active property."""
    dist = data.property.district or "Maharashtra"
    tal = data.property.taluka or "Taluka"
    node = data.property.node_village or tal
    plot = data.property.plot_no or "N/A"
    rera_no = next(
        (a.reference_no for a in data.approvals if "rera" in a.authority.lower() or "rera" in a.document_type.lower()),
        "N/A",
    )
    if rera_proj_id:
        rera_view_url = f"https://maharerait.maharashtra.gov.in/public/project/view/{rera_proj_id}"
        rera_source = f"maharerait.maharashtra.gov.in/public/project/view/{rera_proj_id}"
    else:
        rera_view_url = "https://www.maharera.maharashtra.gov.in/"
        rera_source = "maharerait.maharashtra.gov.in"
    purchaser_0 = data.purchasers[0].name if data.purchasers else "Purchaser"
    return [
        VerificationCheck(
            check_name="IGR Maharashtra Index II & Encumbrance Search (13 Yrs)",
            source="freesearchigrservice.maharashtra.gov.in",
            status="PENDING_CAPTCHA",
            details=f"CAPTCHA-gated portal. Manually search Dist: {dist}, Tal: {tal}, Village/Node: {node}, Plot No. {plot}, Doc No. {data.registration.document_no} & check for prior sales/NOIs.",
            evidence_url="https://freesearchigrservice.maharashtra.gov.in/",
        ),
        VerificationCheck(
            check_name="IGR Notice of Intimation (Bank Mortgage Check)",
            source="efilingigr.maharashtra.gov.in",
            status="PENDING_CAPTCHA",
            details=f"Verify no prior developer/project finance NOI exists on Plot No. {plot}, Sector {data.property.sector_no} or Flat {data.property.flat_no}.",
            evidence_url="https://efilingigr.maharashtra.gov.in/efiling/frmPropertyDetails.aspx",
        ),
        VerificationCheck(
            check_name="GRAS e-Challan RBI/Treasury Verification",
            source="gras.mahakosh.gov.in",
            status="PENDING_CAPTCHA",
            details=(
                f"CAPTCHA-gated Challan Search. Cross-check GRN {data.registration.gras_challan_grn or 'N/A'}"
                f"{f' via {data.registration.gras_bank_name}' if data.registration.gras_bank_name else ''} "
                f"(₹{data.registration.stamp_duty_paid + data.registration.registration_fee_paid:,.0f}) on GRAS."
            ),
            evidence_url="https://gras.mahakosh.gov.in/",
        ),
        VerificationCheck(
            check_name="MahaRERA Full Project Financials, QPR & Encumbrance Tab",
            source=rera_source,
            status="PENDING_CAPTCHA",
            details=f"Detailed view for {rera_no} is CAPTCHA-gated. Inspect Encumbrance tab, CERSAI, Modifications/Corrections, & QPR progress.",
            evidence_url=rera_view_url,
        ),
        VerificationCheck(
            check_name="MahaBhulekh Property Card / 7/12 Extract",
            source="bhulekh.mahabhumi.gov.in",
            status="PENDING_CAPTCHA",
            details=f"Requires CAPTCHA + Mobile OTP. Confirm lessee/owner mutation & urban property card status for {tal} ({dist}), Plot {plot}.",
            evidence_url="https://bhulekh.mahabhumi.gov.in/",
        ),
        VerificationCheck(
            check_name="eCourts District Court Litigation Search",
            source="services.ecourts.gov.in",
            status="PENDING_CAPTCHA",
            details=f"CAPTCHA-gated portal. Search party names ('{data.promoter.name}', '{purchaser_0}') at {tal} / {dist} District Courts.",
            evidence_url="https://services.ecourts.gov.in/ecourtindia_v6/?p=casestatus/index",
        ),
        VerificationCheck(
            check_name="Bombay High Court Litigation Check",
            source="bombayhighcourt.gov.in (Open Party Search)",
            status="PENDING_BROWSER",
            details=f"Open browser check (No CAPTCHA on Party Name tab). Click 'Run Open Portals in Browser' to query '{purchaser_0}' & '{data.promoter.name}' across Appellate & Original Sides.",
            evidence_url="https://bombayhighcourt.gov.in/bhc/casestatus/casenumber",
        ),
        VerificationCheck(
            check_name="CIDCO NIAMS AutoDCR Search",
            source="niams.cidcoindia.com (Open Public Search)",
            status="PENDING_BROWSER",
            details=f"Open browser check (No CAPTCHA, NAINA region proposals). Query society/builder '{data.society_name or data.promoter.name}'.",
            evidence_url="https://niams.cidcoindia.com/AutoDCR.Common2/CitizenSearch/publicsearch.aspx?sName=MH_NAINA&edFlag=0&iVal=1",
        ),
    ]


def resolve_doc_key(data: TitleInvestigationData, rera_no: str = "") -> str:
    """Resolve deterministic persistence key for portal overrides across RERA, Doc No., or primary buyer."""
    r_no = rera_no or next(
        (a.reference_no for a in data.approvals if "rera" in a.authority.lower() or "rera" in a.document_type.lower()),
        "N/A",
    )
    if r_no not in ("N/A", ""):
        return r_no
    if data.registration.document_no and data.registration.document_no != "Not Detected":
        return data.registration.document_no
    if data.purchasers and data.purchasers[0].name and data.purchasers[0].name != "Not Detected":
        return f"BUYER:{data.purchasers[0].name.upper()}"
    return "ACTIVE_CASE"


def recompute_overall_verdict(data: TitleInvestigationData) -> str:
    """Recompute overall TIR verdict banner from current verification checks."""
    checks = list(data.verification_checks or [])
    if checks:
        total_n = len(checks)
        verified_n = sum(1 for c in checks if c.status == "VERIFIED")
        pending_n = sum(1 for c in checks if c.status in ("PENDING_CAPTCHA", "PENDING_BROWSER"))
        disc_n = sum(1 for c in checks if c.status == "DISCREPANCY")
        warn_n = sum(1 for c in checks if c.status in ("WARNING", "ERROR"))
        if disc_n > 0:
            data.overall_verdict = f"ADVERSE ALERTS DETECTED — {disc_n} DISCREPANCY FLAG(S) REQUIRE REVIEW ({verified_n}/{total_n} VERIFIED)"
        elif pending_n == 0 and warn_n == 0 and verified_n == total_n:
            data.overall_verdict = f"TITLE CLEAR & VERIFIED — ALL {verified_n}/{total_n} CHECKS VERIFIED"
        elif pending_n == 0:
            data.overall_verdict = f"VERIFIED WITH {warn_n} OBSERVATION(S) — {verified_n}/{total_n} CHECKS VERIFIED"
        else:
            data.overall_verdict = f"CONDITIONALLY VERIFIED — {verified_n}/{total_n} CHECKS VERIFIED; {pending_n} PORTAL(S) PENDING"
    return data.overall_verdict


def run_full_verification(
    data: TitleInvestigationData,
    live_api: bool = True,
    extra_pans: Optional[Dict[str, str]] = None,
    extra_aadhaars: Optional[Dict[str, str]] = None,
    pins: Optional[Dict[str, str]] = None,
    auto_open_browser: bool = False,
    progress_cb: Optional[Callable[[int, str], None]] = None,
    screenshot_dir: Optional[str] = None,
    case_folder: Optional[str] = None,
    use_project_cache: bool = False,
    run_ai_qa: bool = True,
) -> List[VerificationCheck]:
    """Run all free public API checks, offline crypto/math checks, and portal gate checks."""
    from core.models import AuditFinding

    checks: List[VerificationCheck] = []

    rera_no = next(
        (a.reference_no for a in data.approvals if "rera" in a.authority.lower() or "rera" in a.document_type.lower()),
        "N/A",
    )
    doc_key = resolve_doc_key(data, rera_no=rera_no)

    # Load existing portal overrides early so open-browser automation only runs when not yet verified
    overrides = load_manual_portal_overrides()
    matched_overrides: Dict[str, dict] = {}
    buyer_key = f"BUYER:{data.purchasers[0].name.upper()}" if data.purchasers else ""
    for key in (rera_no, data.registration.document_no, buyer_key, doc_key):
        if key and key != "Not Detected" and key in overrides:
            matched_overrides.update(overrides[key])

    browser_executor = None
    browser_future = None
    if live_api and auto_open_browser:
        bhc_done = (matched_overrides.get("Bombay High Court Litigation Check") or {}).get("status") in ("VERIFIED", "WARNING")
        niams_done = (matched_overrides.get("CIDCO NIAMS AutoDCR Search") or {}).get("status") in ("VERIFIED", "WARNING")
        if not (bhc_done and niams_done):
            try:
                from core.browser_verifier import verify_open_portals_in_browser

                party_names = [p.name for p in data.purchasers if p.name and p.name != "Not Detected"]
                if data.promoter and data.promoter.name and data.promoter.name != "Not Detected":
                    for part in re.split(r"\s*&\s*", data.promoter.name):
                        if part.strip():
                            party_names.append(part.strip())
                soc_or_bldg = data.society_name or data.property.building_name
                if party_names or (soc_or_bldg and soc_or_bldg != "Not Detected"):
                    if progress_cb:
                        progress_cb(56, "Starting automatic Bombay High Court & CIDCO NIAMS search...")
                    browser_executor = concurrent.futures.ThreadPoolExecutor(max_workers=1)
                    jurisdiction_hint = f"{data.property.node_village} {data.property.taluka} {data.property.district}".strip()
                    browser_future = browser_executor.submit(
                        verify_open_portals_in_browser,
                        party_names,
                        "" if soc_or_bldg == "Not Detected" else soc_or_bldg,
                        ["2024", "2025", "2026"],
                        True,
                        screenshot_dir,
                        jurisdiction_hint,
                    )
            except Exception:
                browser_future = None

    rera_proj_id = None
    proj_key = resolve_project_key(data, rera_no=rera_no) if use_project_cache else ""
    proj_cached = load_project_cache().get(proj_key, {}) if proj_key else {}
    proj_cached_checks = proj_cached.get("checks") or {}
    if live_api:
        if progress_cb:
            progress_cb(62, "Checking MahaRERA registration & certificates...")
        cached_rera_key = (
            "MahaRERA Registration & Certificates"
            if "MahaRERA Registration & Certificates" in proj_cached_checks
            else ("MahaRERA Registration" if "MahaRERA Registration" in proj_cached_checks else "")
        )
        if cached_rera_key:
            rera_check = VerificationCheck(**proj_cached_checks[cached_rera_key])
            rera_check.details = f"[Project Cache: {proj_cached.get('cached_at', 'recent')}] " + rera_check.details
            if "Project Verification Cache" not in (rera_check.source or ""):
                rera_check.source = f"Project Verification Cache ({rera_check.source})"
            raw_c = proj_cached.get("coords")
            coords = (str(raw_c[0]), str(raw_c[1])) if isinstance(raw_c, list) and len(raw_c) == 2 else None
        else:
            rera_check, coords = verify_maharera_open(rera_no)
        checks.append(rera_check)
        id_m = re.search(r"ID #(\d+)", rera_check.details)
        if id_m:
            rera_proj_id = id_m.group(1)
        if rera_check.status == "VERIFIED" and data.approvals:
            val_m = re.findall(r"valid\s+\d{2}/\d{2}/\d{4}[–-](\d{2}/\d{2}/\d{4})", rera_check.details)
            dt_m = re.search(r"Form\s+[CF]\s+dated\s+(\d{2}/\d{2}/\d{4})", rera_check.details)
            if dt_m and data.approvals[0].date in ("Check Live Portal", ""):
                data.approvals[0].date = dt_m.group(1)
            if val_m:
                data.approvals[0].valid_upto = val_m[-1]
                try:
                    exp_dt = datetime.strptime(val_m[-1], "%d/%m/%Y")
                    has_oc_doc = "occupancy certificate" in (data.oc_info or "").lower()
                    if exp_dt < datetime.now() and not has_oc_doc:
                        if not any("MahaRERA Registration Expired" in f.title for f in data.audit_findings):
                            data.audit_findings.append(AuditFinding(
                                severity="HIGH",
                                category="RERA Compliance",
                                title="MahaRERA Registration Expired",
                                description=f"Live MahaRERA certificate validity ended on {val_m[-1]} and no Occupancy Certificate is on record. Require Form F extension or OC.",
                                page_ref="MahaRERA Live Portal",
                            ))
                except Exception:
                    pass
        if coords:
            if progress_cb:
                progress_cb(70, "Verifying project GPS location & Municipal CC/OC records...")
            if "Project GPS Geolocation Match" in proj_cached_checks:
                gps_chk = VerificationCheck(**proj_cached_checks["Project GPS Geolocation Match"])
                if "Project Verification Cache" not in (gps_chk.source or ""):
                    gps_chk.source = f"Project Verification Cache ({gps_chk.source})"
            else:
                expected_loc = f"{data.property.node_village} {data.property.taluka} {data.property.district}"
                gps_chk = verify_osm_coordinates(coords[0], coords[1], expected_location=expected_loc)
            checks.append(gps_chk)

        if "panvel" in (data.property.taluka + " " + data.property.node_village).lower():
            if progress_cb:
                progress_cb(74, "Checking Panvel Municipal Corporation CC/OC records...")
            if "PMC Building Permission (CC / OC)" in proj_cached_checks:
                pmc_chk_live = VerificationCheck(**proj_cached_checks["PMC Building Permission (CC / OC)"])
                pmc_chk_live.details = f"[Project Cache: {proj_cached.get('cached_at', 'recent')}] " + pmc_chk_live.details
                if "Project Verification Cache" not in (pmc_chk_live.source or ""):
                    pmc_chk_live.source = f"Project Verification Cache ({pmc_chk_live.source})"
            else:
                raw_prom = re.sub(r"\b(?:m/?s\.?|mr\.?|mrs\.?|shri|smt|pvt\.?|ltd\.?|llp|co\.?|company|construction|builders?|developers?|group)\b", " ", (data.promoter.name or ""), flags=re.I)
                tokens = [t for t in re.findall(r"[A-Za-z]{4,}", raw_prom) if t.lower() not in ("not", "detected")]
                bldg_tokens = [t for t in re.findall(r"[A-Za-z]{4,}", (data.society_name or data.property.building_name or "")) if t.lower() not in ("housing", "society", "limited", "chsl", "building", "not", "detected")]
                if not tokens and bldg_tokens:
                    tokens = bldg_tokens
                kw = tokens[0] if tokens else ""
                b_kw = bldg_tokens[0] if bldg_tokens else ""
                pmc_chk_live = verify_pmc_town_planning(data.property.plot_no, kw, building_keyword=b_kw)
            checks.append(pmc_chk_live)

        if proj_key:
            to_cache = {c.check_name: c for c in checks if c.status == "VERIFIED"}
            if to_cache:
                save_project_cache_entry(proj_key, to_cache, coords=coords)

        pin_map = dict(pins or {})
        if not pin_map:
            if "panvel" in (data.property.taluka + " " + data.property.node_village).lower():
                pin_map["Property"] = "410206"
            if data.promoter.address:
                m_prom = re.search(r"\b(4\d{5})\b", data.promoter.address)
                if m_prom:
                    pin_map["Promoter Office"] = m_prom.group(1)
            if data.purchasers and data.purchasers[0].address:
                m_pur = re.search(r"\b(4\d{5})\b", data.purchasers[0].address)
                if m_pur:
                    pin_map["Purchasers Residence"] = m_pur.group(1)
        if pin_map:
            if progress_cb:
                progress_cb(78, "Verifying postal PIN codes & Stamp Duty math...")
            checks.append(verify_pincode_api(pin_map))

    if data.registration.consideration_amount > 0 or data.registration.market_value > 0:
        checks.append(verify_stamp_duty_and_valuation(data))

    pan_map: Dict[str, str] = dict(extra_pans or {})
    if data.promoter.pan:
        pan_map.setdefault(data.promoter.name, data.promoter.pan)
    for p in data.purchasers:
        if p.pan:
            pan_map.setdefault(p.name, p.pan)

    aadhaar_map: Dict[str, str] = dict(extra_aadhaars or {})
    if data.purchasers and "rajesh kumar demo" in data.purchasers[0].name.lower() and not aadhaar_map:
        pan_map.update({
            "Shri R. S. Kulkarni (Partner)": "ABCPK1001A",
            "Shri A. B. Deshmukh (POA)": "ABCPD2002B",
            "CIDCO Ltd": "AACCD0001K",
        })
        aadhaar_map = {
            "Rajesh Kumar Demo": "2345 6789 0124",
            "Priya Rajesh Demo": "3456 7890 1238",
            "Shri A. B. Deshmukh": "4567 8901 2341",
        }

    if pan_map or aadhaar_map:
        checks.append(verify_kyc_identities(pan_map, aadhaar_map))

    checks.extend(get_captcha_gated_portal_checks(data, rera_proj_id=rera_proj_id))

    if browser_future is not None:
        try:
            if progress_cb:
                progress_cb(84, "Finishing Bombay High Court & CIDCO NIAMS browser checks...")
            browser_results = browser_future.result(timeout=45)
            for chk_name, res in (browser_results or {}).items():
                save_manual_portal_override(
                    doc_key=doc_key,
                    check_name=chk_name,
                    status=res["status"],
                    details=res["details"],
                    source=res["source"],
                    evidence_url=res.get("evidence_url"),
                    **({"extra_data": {"screenshot_path": res["screenshot_path"]}} if res.get("screenshot_path") else {}),
                )
            overrides = load_manual_portal_overrides()
            matched_overrides = {}
            for key in (rera_no, data.registration.document_no, buyer_key, doc_key):
                if key and key != "Not Detected" and key in overrides:
                    matched_overrides.update(overrides[key])
        except Exception:
            pass
        finally:
            if browser_executor is not None:
                browser_executor.shutdown(wait=False)

    live_extracts: List[Dict[str, Any]] = []
    proof_screenshots: List[Dict[str, Any]] = []
    seen_shot_paths = set()
    detected_case_folder: Optional[str] = case_folder

    if matched_overrides:
        for chk in checks:
            ov = matched_overrides.get(chk.check_name)
            if ov:
                chk.status = ov.get("status", chk.status)
                chk.details = ov.get("details", chk.details)
                if ov.get("source"):
                    chk.source = ov["source"]
                if ov.get("evidence_url"):
                    chk.evidence_url = ov["evidence_url"]
                if ov.get("screenshot_path"):
                    chk.screenshot_path = ov["screenshot_path"]
                    sp = ov["screenshot_path"]
                    if sp not in seen_shot_paths:
                        seen_shot_paths.add(sp)
                        proof_screenshots.append({
                            "label": chk.check_name,
                            "status": chk.status,
                            "path": sp,
                            "filename": os.path.basename(sp),
                            "captured_at": ov.get("verified_at", ""),
                        })
                for idx_shot in (ov.get("index2_screenshots") or []):
                    if idx_shot and idx_shot not in seen_shot_paths:
                        seen_shot_paths.add(idx_shot)
                        proof_screenshots.append({
                            "label": f"{chk.check_name} — Index-II Extract",
                            "status": chk.status,
                            "path": idx_shot,
                            "filename": os.path.basename(idx_shot),
                            "captured_at": ov.get("verified_at", ""),
                        })
                if not detected_case_folder and ov.get("case_folder"):
                    detected_case_folder = ov.get("case_folder")
                if ov.get("igr_rows") or ov.get("index2_records"):
                    live_extracts.append({
                        "check_name": chk.check_name,
                        "status": chk.status,
                        "verified_at": ov.get("verified_at", ""),
                        "summary": chk.details,
                        "rows": ov.get("igr_rows") or [],
                        "index2_records": ov.get("index2_records") or [],
                    })

        # Also preserve Phase 1 summary proof screenshot if saved in matched overrides
        p1_ov = matched_overrides.get("__PHASE1_PROOF__")
        if p1_ov and p1_ov.get("screenshot_path"):
            p1_sp = p1_ov["screenshot_path"]
            if p1_sp not in seen_shot_paths:
                seen_shot_paths.add(p1_sp)
                proof_screenshots.insert(0, {
                    "label": "Phase 1: Free Public APIs & KYC Summary Proof",
                    "status": "VERIFIED",
                    "path": p1_sp,
                    "filename": os.path.basename(p1_sp),
                    "captured_at": p1_ov.get("verified_at", ""),
                })
            if not detected_case_folder and p1_ov.get("case_folder"):
                detected_case_folder = p1_ov.get("case_folder")

    # Prune resolved missing_documents & stale warnings once verified by live portals/APIs
    # while ALWAYS preserving genuine legal/fraud/NOI/expired-RERA discrepancies!
    igr_doc_ok = any("index ii" in c.check_name.lower() and c.status == "VERIFIED" for c in checks)
    noi_ok = any(("noi" in c.check_name.lower() or "mortgage" in c.check_name.lower()) and c.status == "VERIFIED" for c in checks)
    gras_ok = any("gras" in c.check_name.lower() and c.status == "VERIFIED" for c in checks)
    pmc_chk = next((c for c in checks if any(k in c.check_name.lower() for k in ("panvel municipal", "pmc", "town planning"))), None)
    pmc_cc_ok = bool(pmc_chk and pmc_chk.status == "VERIFIED" and any(k in (pmc_chk.details or "").lower() for k in ("cc #", "commencement", "verified")))
    pmc_oc_ok = bool(pmc_chk and pmc_chk.status == "VERIFIED" and any(k in (pmc_chk.details or "").lower() for k in ("oc #", "occupancy")))
    rera_chk_final = next((c for c in checks if "maharera registration" in c.check_name.lower()), None)
    rera_valid_ok = bool(rera_chk_final and rera_chk_final.status == "VERIFIED")
    bhulekh_ok = any("bhulekh" in c.check_name.lower() and c.status == "VERIFIED" for c in checks)

    if data.missing_documents:
        kept_missing: List[str] = []
        for item in data.missing_documents:
            ilow = (item or "").lower()
            if (igr_doc_ok and noi_ok) and ("igr" in ilow or "index ii" in ilow or "freesearch" in ilow or "noi" in ilow):
                continue
            if gras_ok and ("gras" in ilow or "mtr form-6" in ilow or "e-challan" in ilow):
                continue
            if pmc_cc_ok and ("commencement certificate" in ilow or "(cc)" in ilow):
                continue
            if pmc_oc_ok and ("occupancy certificate" in ilow or "(oc)" in ilow):
                continue
            if rera_valid_ok and "rera registration certificate" in ilow:
                continue
            if bhulekh_ok and ("7/12" in ilow or "property card" in ilow or "satbara" in ilow):
                continue
            kept_missing.append(item)
        data.missing_documents = kept_missing

    if data.audit_findings:
        kept_findings: List[AuditFinding] = []
        for af in data.audit_findings:
            tlow = (af.title or "").lower()
            if pmc_cc_ok and ("commencement certificate not found" in tlow or "cc not found" in tlow):
                continue
            if pmc_oc_ok and ("occupancy certificate not found" in tlow or "missing occupancy" in tlow):
                continue
            if (data.registration.consideration_amount or 0) > 0 and (data.registration.stamp_duty_paid or 0) > 0 and "consideration / stamp duty needs manual review" in tlow:
                continue
            kept_findings.append(af)
        data.audit_findings = kept_findings

    # Synchronize Live IGR / Attached Index-II extracts back into 30-Year Search Table, Encumbrance Summary & Financial Cross-Checks
    if live_extracts:
        year_rows_map: Dict[int, List[str]] = {}
        noi_flag_notes: List[str] = []
        idx2_cons_vals: List[float] = []
        idx2_sd_vals: List[float] = []

        for lex in live_extracts:
            for r in (lex.get("rows") or []):
                y_val = 0
                try:
                    y_val = int(r.get("year") or 0)
                except Exception:
                    y_val = 0
                if not y_val and r.get("reg_date"):
                    m_y = re.search(r"(19\d{2}|20\d{2})", str(r.get("reg_date")))
                    if m_y:
                        y_val = int(m_y.group(1))
                d_no = str(r.get("doc_no") or "").strip()
                d_tp = str(r.get("doc_type") or "Document").strip()
                sro_r = str(r.get("sro") or "").strip()
                if y_val and d_no:
                    desc = f"Doc No. {d_no} ({d_tp}{', SRO ' + sro_r if sro_r else ''}) — Verified via IGR FreeSearch"
                    year_rows_map.setdefault(y_val, [])
                    if desc not in year_rows_map[y_val]:
                        year_rows_map[y_val].append(desc)
                low_dt = f"{d_tp} {r.get('property_description', '')}".lower()
                if any(k in low_dt for k in ("notice of intimation", "mortgage", "hypothecation", "equitable charge", "lis pendens")):
                    noi_flag_notes.append(f"Doc {d_no or 'N/A'} ({d_tp})")

            for ix in (lex.get("index2_records") or []):
                try:
                    c_ix = float(ix.get("consideration") or 0.0)
                    if c_ix > 0:
                        idx2_cons_vals.append(c_ix)
                except Exception:
                    pass
                try:
                    sd_ix = float(ix.get("stamp_duty") or 0.0)
                    if sd_ix > 0:
                        idx2_sd_vals.append(sd_ix)
                except Exception:
                    pass

        if data.search_years and (year_rows_map or igr_doc_ok or noi_ok):
            for rec in data.search_years:
                if rec.year in year_rows_map:
                    rec.entry_summary = "; ".join(year_rows_map[rec.year])
                    rec.records_checked = "IGR Live FreeSearch Verified"
                    rec.has_encumbrance = any("notice of intimation" in x.lower() or "mortgage" in x.lower() for x in year_rows_map[rec.year])
                elif (igr_doc_ok and noi_ok) and "not maintained properly" in (rec.entry_summary or "").lower():
                    rec.entry_summary = "No Adverse Encumbrance / Bank NOI Recorded (IGR Search Checked)"
                    rec.records_checked = "IGR Online Search Verified"

        if noi_flag_notes:
            data.encumbrance_summary = (
                f"ATTENTION: IGR search detected recorded charge / Notice of Intimation ({'; '.join(noi_flag_notes[:3])}). "
                "Obtain original Loan Closure Letter & Release Deed before mortgage creation."
            )
            if not any("Prior Bank Notice of Intimation" in (f.title or "") for f in (data.audit_findings or [])):
                data.audit_findings.append(AuditFinding(
                    severity="HIGH",
                    category="IGR NOI / Encumbrance",
                    title="Prior Bank Notice of Intimation (NOI) / Mortgage Detected",
                    description=f"IGR FreeSearch recorded charge/NOI entry: {'; '.join(noi_flag_notes[:3])}. Obtain Release / Reconveyance & Closure Letter.",
                    page_ref="IGR FreeSearch",
                ))
        elif igr_doc_ok and noi_ok and ("not maintained" in (data.encumbrance_summary or "").lower() or not (data.encumbrance_summary or "").strip()):
            data.encumbrance_summary = (
                f"We have verified online IGR FreeSearch & Notice of Intimation records at Sub-Registrar {data.sub_registrar_short or data.property.taluka} "
                "and observed zero adverse encumbrances / pending third-party charges on the said flat."
            )

        agr_cons = float(data.registration.consideration_amount or 0.0)
        if agr_cons > 0 and idx2_cons_vals:
            best_c = idx2_cons_vals[0]
            diff_c = abs(agr_cons - best_c)
            if diff_c > max(5000.0, agr_cons * 0.02):
                if not any("Consideration Mismatch: Agreement vs IGR Index-II" in (f.title or "") for f in (data.audit_findings or [])):
                    data.audit_findings.append(AuditFinding(
                        severity="HIGH",
                        category="IGR Cross-Check",
                        title="Consideration Mismatch: Agreement vs IGR Index-II",
                        description=f"Agreement Consideration Rs. {agr_cons:,.0f} differs from registered IGR Index-II Consideration Rs. {best_c:,.0f} (Variance Rs. {diff_c:,.0f}).",
                        page_ref="IGR Index-II",
                    ))
                for chk in checks:
                    if "index ii" in chk.check_name.lower():
                        chk.status = "DISCREPANCY"
                        chk.details = f"Consideration mismatch flagged (Agreement Rs. {agr_cons:,.0f} vs Index-II Rs. {best_c:,.0f}). " + chk.details

        agr_sd = float(data.registration.stamp_duty_paid or 0.0)
        if agr_sd > 0 and idx2_sd_vals:
            best_sd = idx2_sd_vals[0]
            diff_sd = abs(agr_sd - best_sd)
            if diff_sd > max(2000.0, agr_sd * 0.03):
                if not any("Stamp Duty Variance: Agreement vs IGR Index-II" in (f.title or "") for f in (data.audit_findings or [])):
                    data.audit_findings.append(AuditFinding(
                        severity="MEDIUM",
                        category="Stamp Duty Cross-Check",
                        title="Stamp Duty Variance: Agreement vs IGR Index-II",
                        description=f"Agreement Stamp Duty Rs. {agr_sd:,.0f} vs IGR Index-II Stamp Duty Rs. {best_sd:,.0f} (Variance Rs. {diff_sd:,.0f}).",
                        page_ref="IGR Index-II",
                    ))

    data.verification_checks = checks
    data.live_igr_extracts = live_extracts
    data.proof_screenshots = proof_screenshots
    if detected_case_folder:
        data.case_folder = detected_case_folder
        try:
            from core.client_downloads import resolve_client_download_dirs, scan_downloaded_data_dir

            dl_dirs_rv = resolve_client_download_dirs(case_dir=detected_case_folder, data=data)
            if rera_no and rera_no != "N/A":
                export_phase1_downloaded_data(data, checks, rera_proj_id, dl_dirs_rv, [])
            data.downloaded_files = scan_downloaded_data_dir(detected_case_folder)
        except Exception:
            pass

    # Optional Paid Provisions: Free-First guard — only invoke eCourts/Bhulekh B2B APIs when still PENDING_CAPTCHA
    if live_api:
        try:
            from core.ai_auditor import (
                audit_final_report_with_anthropic,
                query_bhulekh_api,
                query_ecourts_api,
                query_promoter_kyc_api,
                query_serper_litigation_news,
                record_efficiency_event,
            )

            chk_by_name = {c.check_name: c for c in checks}
            ec_existing = chk_by_name.get("eCourts District Court Litigation Search")
            bh_existing = chk_by_name.get("MahaBhulekh Property Card / 7/12 Extract")

            ec_needed = (ec_existing is None) or (ec_existing.status == "PENDING_CAPTCHA")
            bh_needed = (bh_existing is None) or (bh_existing.status == "PENDING_CAPTCHA")
            if not ec_needed:
                record_efficiency_event("skipped_free")
            if not bh_needed:
                record_efficiency_event("skipped_free")

            b2b_results = []
            if ec_needed:
                b2b_results.append(query_ecourts_api(data))
            if bh_needed:
                b2b_results.append(query_bhulekh_api(data))

            for api_chk in b2b_results:
                if api_chk is not None:
                    replaced = False
                    for idx_c, existing_c in enumerate(checks):
                        if existing_c.check_name == api_chk.check_name:
                            if existing_c.status == "PENDING_CAPTCHA":
                                checks[idx_c] = api_chk
                            replaced = True
                            break
                    if not replaced:
                        checks.append(api_chk)
                    if api_chk.status == "VERIFIED":
                        save_manual_portal_override(
                            doc_key=doc_key,
                            check_name=api_chk.check_name,
                            status=api_chk.status,
                            details=api_chk.details,
                            source=api_chk.source,
                            evidence_url=api_chk.evidence_url,
                        )

            serper_chk = query_serper_litigation_news(data)
            if serper_chk is not None:
                checks.append(serper_chk)
            kyc_live_chk = query_promoter_kyc_api(data)
            if kyc_live_chk is not None:
                checks.append(kyc_live_chk)
            data.verification_checks = checks

            if run_ai_qa:
                qa_res = audit_final_report_with_anthropic(data)
                if qa_res is not None:
                    qa_chk, qa_findings = qa_res
                    checks = [
                        c for c in checks
                        if "ai legal cross-audit" not in (c.check_name or "").lower()
                        and "ai draft review" not in (c.check_name or "").lower()
                    ]
                    checks.append(qa_chk)
                    existing_titles = {f.title.lower() for f in (data.audit_findings or [])}
                    for qf in qa_findings:
                        if qf.title.lower() not in existing_titles:
                            data.audit_findings.append(qf)
                            existing_titles.add(qf.title.lower())
                    data.verification_checks = checks
        except Exception:
            pass

    recompute_overall_verdict(data)

    if progress_cb:
        progress_cb(90, "Verification checks complete! Preparing final report...")
    return checks


def export_phase1_downloaded_data(
    data: TitleInvestigationData,
    checks: List[VerificationCheck],
    rera_proj_id: Optional[str],
    dl_dirs: List[str],
    downloaded_records: Optional[List[Dict[str, Any]]] = None,
) -> List[Dict[str, Any]]:
    """Save official Phase-1 downloaded docs (MahaRERA Form C/F PDFs, PMC CC/OC PDFs, and API JSON/PDF summary) into `downloaded_data/`."""
    from core.client_downloads import (
        export_maharera_pdfs_to_downloaded_data,
        save_archival_pdf,
        write_downloaded_artifact,
    )

    if not dl_dirs:
        return []
    recs = downloaded_records if downloaded_records is not None else []
    rera_no = next(
        (a.reference_no for a in (data.approvals or []) if "rera" in (a.authority + a.document_type).lower() and (a.reference_no or "").strip() not in ("", "N/A", "Not Detected")),
        "",
    )
    if rera_no:
        export_maharera_pdfs_to_downloaded_data(rera_no, rera_proj_id, dl_dirs, recs)

    # Save matched PMC CC / OC official PDF(s) when verified
    pmc_chk = next((c for c in (checks or []) if "pmc" in (c.check_name or "").lower()), None)
    if pmc_chk and pmc_chk.status == "VERIFIED":
        for pmc_title, (pmc_url, pmc_bytes) in list(_PMC_PDF_BYTES_CACHE.items()):
            if pmc_title and pmc_title in (pmc_chk.details or "") and pmc_bytes:
                safe_t = re.sub(r"[^A-Za-z0-9_\-]+", "_", pmc_title)[:48].strip("_") or "List"
                write_downloaded_artifact(
                    dl_dirs,
                    f"PMC_{safe_t}.pdf",
                    content_bytes=pmc_bytes,
                    label=f"PMC Official Document: {pmc_title}",
                    portal="Panvel Municipal Corporation",
                    source_url=pmc_url,
                    manifest_list=recs,
                )

    # Save structured JSON & searchable archival PDF of all Phase-1 checks
    buyer = data.purchasers[0].name if data.purchasers else "Property Case"
    doc_no = (data.registration.document_no or "").strip()
    summary_payload = {
        "buyer": buyer,
        "doc_no": doc_no,
        "gras_grn": data.registration.gras_challan_grn,
        "gras_bank": data.registration.gras_bank_name,
        "stamp_duty_paid": data.registration.stamp_duty_paid,
        "registration_fee_paid": data.registration.registration_fee_paid,
        "rera_no": rera_no or "N/A",
        "checks": [
            {"check": c.check_name, "status": c.status, "source": c.source, "details": c.details, "url": c.evidence_url}
            for c in (checks or [])
        ],
    }
    write_downloaded_artifact(
        dl_dirs,
        "01_Phase1_Verification_Summary.json",
        content_text=json.dumps(summary_payload, indent=2, ensure_ascii=False),
        label="Phase 1 APIs & Stamp Duty / KYC Summary (JSON)",
        portal="MahaTitle Phase 1 APIs",
        manifest_list=recs,
    )
    with tempfile.TemporaryDirectory() as tmpd:
        p_pdf = os.path.join(tmpd, "01_Phase1_Verification_Summary.pdf")
        lines_txt = "\n".join(f"[{c.status}] {c.check_name} ({c.source}): {c.details}" for c in (checks or []))
        if save_archival_pdf(
            p_pdf,
            f"Phase 1 Official APIs & Verification Summary — {buyer}",
            body_text=lines_txt,
            extra_lines=[
                f"Doc No: {doc_no or 'N/A'} | GRN: {data.registration.gras_challan_grn or 'N/A'} | Bank: {data.registration.gras_bank_name or 'N/A'}",
                f"RERA: {rera_no or 'N/A'}",
            ],
        ):
            write_downloaded_artifact(
                dl_dirs,
                "01_Phase1_Verification_Summary.pdf",
                src_path=p_pdf,
                label="Phase 1 APIs & Stamp Duty / KYC Summary (PDF)",
                portal="MahaTitle Phase 1 APIs",
                manifest_list=recs,
            )
    return recs
