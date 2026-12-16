"""
IGR_INDEX2_FETCHER.py
=====================
100% headless, zero-touch Maharashtra IGR Index-II fetcher + cross-checker.

Usage:
  python3 IGR_INDEX2_FETCHER.py --case demo_1
  python3 IGR_INDEX2_FETCHER.py --case demo_2 --browser-fallback
"""

from __future__ import annotations

import argparse
import csv
import datetime as _dt
import json
import os
import re
import sys
import time
import traceback
from io import BytesIO
from typing import Any

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
from bs4 import BeautifulSoup
from PIL import Image, ImageFilter, ImageOps

try:
    from core.app_paths import get_bundle_dir
except Exception:
    get_bundle_dir = None

BASE_DIR = get_bundle_dir() if get_bundle_dir else os.getcwd()
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

try:
    from app import OUTPUT_DIR, _build_case_payload, _case_json_payload
    from core.verifier import save_manual_portal_override
    from core.browser_verifier import (
        get_portal_session_status,
        launch_prefilled_portal_window,
    )
    _APP_OK = True
except Exception:
    _APP_OK = False
    OUTPUT_DIR = os.path.join(BASE_DIR, "output")

try:
    import easyocr  # type: ignore
    _EASYOCR_OK = True
except Exception:
    _EASYOCR_OK = False


_FAST_PRESET_PARAMS: dict[str, dict[str, Any]] = {
    "demo_1": {
        "doc_key": "TNN6-00002-2024", "district": "Thane", "taluka": "Thane",
        "node": "CBD Belapur", "plot_no": "98", "sector_no": "99", "flat_no": "C-101",
        "consideration_amount": 12100000.0, "doc_no": "TNN6-00002-2024",
        "reg_date": "12/02/2024", "gras_grn": "MH010000002202425P",
        "party_name": "Mrs. Sunita Verma Demo",
        "vendors": "Mr. R. K. Sharma (Demo)",
        "society_name": "Demo Heights Co-Operative Housing Society Limited",
        "rera_no": "N/A", "rera_proj_id": "",
    },
    "demo_2": {
        "doc_key": "P52000000001", "district": "Raigad", "taluka": "Panvel",
        "node": "New Panvel (East)", "plot_no": "99", "sector_no": "99", "flat_no": "101",
        "consideration_amount": 8000000.0, "doc_no": "PNL3-00001-2026",
        "reg_date": "13/10/2026", "gras_grn": "MH010000001202627E",
        "party_name": "Mr. Rajesh Kumar Demo", "vendors": "M/s. DEMO BUILDERS LLP",
        "society_name": "DEMO RESIDENCY", "rera_no": "P52000000001", "rera_proj_id": "00001",
    },
    "demo_3": {
        "doc_key": "P51700000002", "district": "Thane", "taluka": "Kalyan",
        "node": "Samplegaon, Kalyan", "plot_no": "101", "sector_no": "Sample Node", "flat_no": "202",
        "consideration_amount": 4500000.0, "doc_no": "KLN-4/00002/2026",
        "reg_date": "24/07/2026", "gras_grn": "",
        "party_name": "Mr. Amitabh V. Kulkarni",
        "vendors": "M/s. Demo Urban Projects Pvt. Ltd.",
        "society_name": "DEMO GREENS", "rera_no": "P51700000002",
        "rera_proj_id": "",
    },
}

IGR_BASE = "https://freesearchigrservice.maharashtra.gov.in/"
MAX_CAPTCHA_ATTEMPTS = 6
HTTP_TIMEOUT = 30
HTTP_RETRIES = 3

STATUS_REPORT_URL = {
    "4": "isaritaHTMLReportSuchiKramank2_RegLive.aspx",
    "5": "rptIndex2_regLive.aspx",
    "6": "rptIndex2_regLive.aspx",
}

_DISTRICT_HINTS = {
    "Thane": "ठाणे", "Raigad": "रायगड", "Ratnagiri": "रत्नागिरी",
    "Sindhudurg": "सिंधुदुर्ग", "Palghar": "पालघर", "Pune": "पुणे",
    "Satara": "सातारा", "Sangli": "सांगली", "Kolhapur": "कोल्हापूर",
    "Solapur": "सोलापूर", "Nashik": "नाशिक", "Jalgaon": "जळगाव",
    "Dhule": "धुळे", "Ahilyanagar": "अहिल्यानगर",
    "Chhatrapati Sambhajinagar": "छत्रपती संभाजीनगर", "Jalna": "जालना",
    "Beed": "बीड", "Latur": "लातूर", "Nanded": "नांदेड", "Parbhani": "परभणी",
    "Dharashiv": "धाराशिव", "Amravati": "अमरावती", "Yavatmal": "यवतमाळ",
    "Akola": "अकोला", "Buldhana": "बुलडाणा", "Nagpur": "नागपूर",
    "Wardha": "वर्धा", "Chandrapur": "चंद्रपूर", "Bhandara": "भंडारा",
    "Gadchiroli": "गडचिरोली", "Gondia": "गोंदिया", "Washim": "वाशिम",
    "Hingoli": "हिंगोली", "Nandurbar": "नंदुरबार",
    "Panvel": "पनवेल", "Kharghar": "खारघर", "Kamothe": "कामोठे",
}


class IGRScraper:
    def __init__(self, run_dir: str, enable_ocr: bool = True, max_captcha_attempts: int = MAX_CAPTCHA_ATTEMPTS):
        self.session = requests.Session()
        self.base_url = IGR_BASE
        self.run_dir = run_dir
        os.makedirs(self.run_dir, exist_ok=True)
        self.headers = {
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
            ),
            "Accept": "*/*",
            "Accept-Language": "en-US,en;q=0.9",
            "Origin": self.base_url.rstrip("/"),
            "Referer": self.base_url,
        }
        self.ajax_headers = {
            **self.headers,
            "X-Requested-With": "XMLHttpRequest",
            "X-MicrosoftAjax": "Delta=true",
            "Content-Type": "application/x-www-form-urlencoded; charset=utf-8",
            "Cache-Control": "no-cache",
        }
        retry = Retry(
            total=HTTP_RETRIES, backoff_factor=0.8,
            status_forcelist=(429, 500, 502, 503, 504),
            allowed_methods=frozenset(["GET", "POST"]),
        )
        adapter = HTTPAdapter(max_retries=retry)
        self.session.mount("https://", adapter)
        self.session.mount("http://", adapter)
        self.current_html = ""
        self.captcha_url: str | None = None
        self.all_records: list[list[str]] = []
        self.headers_list: list[str] = []
        self.total_pages = 1
        self.max_captcha_attempts = max_captcha_attempts
        self.reader = None
        if enable_ocr and _EASYOCR_OK:
            print("[init] Loading EasyOCR (English) — first call may download models...")
            self.reader = easyocr.Reader(["en"], gpu=False)
        elif enable_ocr and not _EASYOCR_OK:
            print("[init] EasyOCR not installed — OCR disabled.")

    def extract_dynamic_form_data(self) -> dict[str, str]:
        soup = BeautifulSoup(self.current_html, "html.parser")
        data: dict[str, str] = {}
        for tag in soup.find_all(["input", "select", "textarea"]):
            name = tag.get("name")
            if not name:
                continue
            if tag.name == "select":
                sel = tag.find("option", selected=True) or tag.find("option")
                data[name] = sel.get("value", "") if sel else ""
            elif tag.name == "textarea":
                data[name] = tag.text or ""
            else:
                t = tag.get("type", "").lower()
                if t in ("submit", "button", "image"):
                    continue
                data[name] = tag.get("value", "")
        return data

    def _parse_delta(self, text: str) -> None:
        soup = BeautifulSoup(self.current_html, "html.parser")
        self.captcha_url = None
        i = 0
        parts = text.split("|")
        n = len(parts)
        while i < n:
            kind = parts[i]
            if kind == "hiddenField" and i + 3 < n:
                field_id, value = parts[i + 1], parts[i + 2]
                elem = soup.find("input", id=field_id)
                if elem:
                    elem["value"] = value
                elif soup.body:
                    soup.body.append(
                        soup.new_tag("input", type="hidden", id=field_id, name=field_id, value=value)
                    )
                i += 4
            elif kind == "updatePanel" and i + 3 < n:
                panel_id = parts[i + 1]
                try:
                    int(parts[i + 3])
                except (ValueError, IndexError):
                    panel_html = parts[i + 2]
                else:
                    raw = text.split("|", i + 3)
                    panel_html = raw[i + 2] if len(raw) >= i + 4 else parts[i + 2]
                i += 4
                panel = soup.find(id=panel_id)
                if panel is not None:
                    panel.clear()
                    panel.append(BeautifulSoup(panel_html, "html.parser"))
                cap = BeautifulSoup(panel_html, "html.parser").find("img", id="imgCaptcha_new")
                if cap and cap.get("src"):
                    self.captcha_url = cap["src"]
            else:
                i += 1
        self.current_html = str(soup)

    def do_post(self, trigger_control: str, override_fields: dict[str, str] | None = None):
        payload = self.extract_dynamic_form_data()
        payload["ScriptManager1"] = f"UpMain|{trigger_control}"
        payload["__EVENTTARGET"] = trigger_control
        payload["__EVENTARGUMENT"] = ""
        payload["__ASYNCPOST"] = "true"
        if override_fields:
            payload.update(override_fields)
        r = self.session.post(
            self.base_url, data=payload, headers=self.ajax_headers, timeout=HTTP_TIMEOUT
        )
        self._parse_delta(r.text)
        return r

    def do_grid_post(self, event_target: str, event_argument: str):
        payload = self.extract_dynamic_form_data()
        payload["ScriptManager1"] = f"upRegistrationGrid|{event_target}"
        payload["__EVENTTARGET"] = event_target
        payload["__EVENTARGUMENT"] = event_argument
        payload["__ASYNCPOST"] = "true"
        r = self.session.post(
            self.base_url, data=payload, headers=self.ajax_headers, timeout=HTTP_TIMEOUT
        )
        self._parse_delta(r.text)
        return r

    def _select_option_by_text(self, select_id: str, wanted_text: str) -> str | None:
        soup = BeautifulSoup(self.current_html, "html.parser")
        sel = soup.find("select", id=select_id)
        if not sel:
            print(f"[diag] select #{select_id} not found in page.")
            return None
        wanted = wanted_text.strip().lower()
        opts = sel.find_all("option")
        for opt in opts:
            if opt.text.strip().lower() == wanted:
                return opt.get("value", "")
        for opt in opts:
            if wanted and wanted in opt.text.strip().lower():
                return opt.get("value", "")
        print(f"[diag] #{select_id}: no option matches {wanted_text!r}. Options are:")
        for opt in opts:
            print(f"       value={opt.get('value', '')!r}  text={opt.text.strip()!r}")
        return None

    @staticmethod
    def _preprocess_captcha(img_bytes: bytes) -> bytes:
        img = Image.open(BytesIO(img_bytes)).convert("L")
        img = ImageOps.autocontrast(img)
        img = img.filter(ImageFilter.MedianFilter(size=3))
        img = img.point(lambda p: 255 if p > 140 else 0)
        buf = BytesIO()
        img.save(buf, format="PNG")
        return buf.getvalue()

    def fetch_and_solve_captcha(self) -> str:
        if not self.captcha_url:
            self.do_post("btnRefreshCaptcha")
        if not self.captcha_url:
            raise RuntimeError("CAPTCHA URL not found in page state.")
        full_url = self.base_url.rstrip("/") + "/" + self.captcha_url.lstrip("/")
        resp = self.session.get(full_url, headers=self.headers, timeout=HTTP_TIMEOUT)
        img_bytes = resp.content
        stamp = _dt.datetime.now().strftime("%H%M%S")
        raw_path = os.path.join(self.run_dir, f"captcha_{stamp}.png")
        with open(raw_path, "wb") as f:
            f.write(img_bytes)
        prep_bytes = self._preprocess_captcha(img_bytes)
        prep_path = os.path.join(self.run_dir, f"captcha_{stamp}_prep.png")
        with open(prep_path, "wb") as f:
            f.write(prep_bytes)
        if not self.reader:
            raise RuntimeError(f"EasyOCR unavailable. CAPTCHA saved at {raw_path}")
        results = self.reader.readtext(prep_bytes, detail=0)
        text = re.sub(r"[^A-Za-z0-9]", "", "".join(results))
        print(f"      🤖 OCR guess: '{text}' (len={len(text)})")
        return text

    def _resolve_dropdown_value(self, select_id: str, label: str) -> str | None:
        val = self._select_option_by_text(select_id, label)
        if val:
            return val
        dev = _DISTRICT_HINTS.get(label, "")
        if dev:
            return self._select_option_by_text(select_id, dev)
        return None

    def select_region_district_tahsil_village(self, district_name: str, tahsil_name: str, village_text: str) -> None:
        print("[step] Selecting 'Rest of Maharashtra' region...")
        self.do_post("btnOtherdistrictSearch", {"btnOtherdistrictSearch": "Rest of Maharashtra / उर्वरित महाराष्ट्र"})
        dist_val = self._resolve_dropdown_value("ddlDistrict1", district_name)
        if not dist_val:
            raise RuntimeError(f"District '{district_name}' not found in dropdown.")
        print(f"[step] District = '{district_name}' -> value {dist_val!r}")
        self.do_post("ddlDistrict1", {"__EVENTTARGET": "ddlDistrict1", "ddlDistrict1": dist_val})
        tah_val = self._resolve_dropdown_value("ddltahsil", tahsil_name)
        if not tah_val:
            raise RuntimeError(f"Tahsil '{tahsil_name}' not found in dropdown.")
        print(f"[step] Tahsil = '{tahsil_name}' -> value {tah_val!r}")
        self.do_post("ddltahsil", {"__EVENTTARGET": "ddltahsil", "ddltahsil": tah_val})
        if village_text:
            vil_val = self._resolve_dropdown_value("ddlvillage", village_text)
            if not vil_val:
                print(f"[warn] Village '{village_text}' not in dropdown; leaving default.")
            else:
                print(f"[step] Village = '{village_text}' -> value {vil_val!r}")
                self.do_post("ddlvillage", {"__EVENTTARGET": "ddlvillage", "ddlvillage": vil_val})

    def submit_search(self, year: str, property_no: str, captcha_text: str) -> None:
        self.do_post(
            trigger_control="btnSearch_RestMaha",
            override_fields={
                "ScriptManager1": "UpMain|btnSearch_RestMaha",
                "btnSearch_RestMaha": "शोध / Search",
                "txtImg1": captcha_text,
                "ddlFromYear1": year,
                "txtAttributeValue1": property_no,
                "FS_PropertyNumber": "",
                "FS_IGR_FLAG": "",
            },
        )

    def _search_has_results(self) -> bool:
        soup = BeautifulSoup(self.current_html, "html.parser")
        grid = soup.find("table", id="RegistrationGrid")
        if not grid:
            return False
        return len(grid.find_all("tr")) > 1

    def run_search_with_captcha_retry(self, district_name: str, tahsil_name: str, village_text: str, year: str, property_no: str) -> bool:
        self.select_region_district_tahsil_village(district_name, tahsil_name, village_text)
        for attempt in range(1, self.max_captcha_attempts + 1):
            print(f"[captcha] Attempt {attempt}/{self.max_captcha_attempts}...")
            code = self.fetch_and_solve_captcha()
            if len(code) < 4:
                print("      ⚠️ OCR too short; refreshing captcha.")
                self.do_post("btnRefreshCaptcha")
                continue
            self.submit_search(year, property_no, code)
            if self._search_has_results():
                print("      ✅ Search returned results.")
                return True
            print("      ❌ No results / CAPTCHA rejected; retrying.")
            self.do_post("btnRefreshCaptcha")
            time.sleep(1.5)
        return False

    def _extract_row_index_arg(self, row) -> str | None:
        for a in row.find_all("a"):
            for attr in ("onclick", "href"):
                v = a.get(attr) or ""
                m = re.search(r"indexII\$(\d+)", v)
                if m:
                    return f"indexII${m.group(1)}"
        return None

    def download_index2(self, arg: str, doc_no: str, status: str, current_page_arg: str) -> str:
        report_path = STATUS_REPORT_URL.get(str(status).strip(), STATUS_REPORT_URL["4"])
        report_url = self.base_url.rstrip("/") + "/" + report_path
        self.do_grid_post("RegistrationGrid", arg)
        r = self.session.get(report_url, headers=self.headers, timeout=HTTP_TIMEOUT)
        safe = re.sub(r"[\\/*?:\"<>|]", "_", str(doc_no)) or "unknown"
        out = os.path.join(self.run_dir, f"Doc_{safe}.html")
        with open(out, "w", encoding="utf-8") as f:
            f.write(r.text)
        if current_page_arg:
            self.do_grid_post("RegistrationGrid", current_page_arg)
        return out

    def _calculate_total_pages(self, pager_row) -> int:
        if not pager_row:
            return 1
        max_pg = 1
        for tag in pager_row.find_all(["a", "span"]):
            t = tag.text.strip()
            if t.isdigit():
                max_pg = max(max_pg, int(t))
        for a in pager_row.find_all("a"):
            txt = a.text.strip()
            if txt in (">>", "Last", "End"):
                m = re.search(r"(\d+)", a.get("href", "") or a.get("onclick", ""))
                if m:
                    max_pg = max(max_pg, int(m.group(1)))
        return max_pg

    def process_current_page(self, current_page_arg: str = "", page_num: int = 1):
        soup = BeautifulSoup(self.current_html, "html.parser")
        grid_panel = soup.find(id="upRegistrationGrid") or soup
        table = grid_panel.find("table", id="RegistrationGrid")
        if not table:
            return False, "", []
        rows = table.find_all("tr")
        if len(rows) <= 1:
            return False, "", []
        if not self.headers_list:
            hdr_cells = rows[0].find_all("th")
            headers = [th.text.strip() for th in hdr_cells if th.text.strip()]
            if not headers or "index" not in headers[-1].lower():
                headers.append("Index II")
            self.headers_list = headers
        data_rows = []
        pager_row = None
        for r in rows[1:]:
            if r.find("a", href=re.compile(r"Page\$")) or r.find("a", onclick=re.compile(r"Page\$")):
                pager_row = r
            else:
                tds = r.find_all("td")
                if tds and tds[0].text.strip().isdigit():
                    data_rows.append(r)
        if page_num == 1 and pager_row:
            self.total_pages = self._calculate_total_pages(pager_row)
            print(f"📊 Total pages detected: {self.total_pages}")
        page_records: list[list[str]] = []
        for row in data_rows:
            cols = row.find_all("td")
            if len(cols) < 2:
                continue
            doc_no = cols[0].text.strip()
            status = cols[-2].text.strip() if len(cols) >= 2 else "4"
            row_data = [c.text.strip() for c in cols]
            arg = self._extract_row_index_arg(row)
            if not arg:
                print(f"      [warn] Doc {doc_no}: no indexII$N argument found; skipping.")
                row_data.append("no-link")
                page_records.append(row_data)
                self.all_records.append(row_data)
                continue
            try:
                path = self.download_index2(arg, doc_no, status, current_page_arg)
                row_data.append(f'<a href="{path}" target="_blank">📄 Index II</a>')
            except Exception as e:
                print(f"      [!] Doc {doc_no} download failed: {e}")
                row_data.append(f"Error: {e}")
            page_records.append(row_data)
            self.all_records.append(row_data)
        next_exists = page_num < self.total_pages
        next_arg = f"Page${page_num + 1}" if next_exists else ""
        return next_exists, next_arg, page_records

    def iterate_all_pages(self) -> list[dict[str, Any]]:
        page_num = 1
        current_arg = ""
        has_next, next_arg, page_records = self.process_current_page(current_arg, page_num)
        all_flat = list(page_records)
        while has_next:
            page_num += 1
            current_arg = next_arg
            print(f"📄 Page {page_num}...")
            self.do_grid_post("RegistrationGrid", next_arg)
            has_next, next_arg, page_records = self.process_current_page(current_arg, page_num)
            all_flat.extend(page_records)
        return [{"page_row_index": i, "cells": cells} for i, cells in enumerate(all_flat)]

    def boot(self) -> None:
        print("[boot] GET landing page...")
        r = self.session.get(self.base_url, headers=self.headers, timeout=HTTP_TIMEOUT)
        self.current_html = r.text


def cross_check(preset: dict[str, Any], records: list[dict[str, Any]]) -> dict[str, Any]:
    checks = []
    total = len(records)
    want_doc = (preset.get("doc_no") or "").strip().lower()
    doc_hit = any(
        want_doc and want_doc in " ".join(str(c) for c in r["cells"]).lower()
        for r in records
    )
    checks.append({
        "item": "Document number", "ok": doc_hit,
        "note": f"'{preset.get('doc_no')}' {'found' if doc_hit else 'not found'} in grid",
    })
    for key in ("plot_no", "flat_no", "sector_no"):
        val = str(preset.get(key) or "").strip().lower()
        if not val or val == "n/a":
            continue
        hit = any(val in " ".join(str(c) for c in r["cells"]).lower() for r in records)
        checks.append({
            "item": key, "ok": hit,
            "note": f"'{preset.get(key)}' {'found' if hit else 'not found'}",
        })
    ok_all = all(c["ok"] for c in checks) if checks else False
    verdict = "VERIFIED" if ok_all and total > 0 else ("FLAGGED" if total else "NO_RESULTS")
    return {
        "verdict": verdict,
        "summary": f"{total} rows; " + "; ".join(
            f"{c['item']}:{'OK' if c['ok'] else 'FLAG'}" for c in checks
        ),
        "checks": checks,
        "total_rows": total,
        "actionable_count": total,
    }


def write_run_logs(run_dir: str, preset: dict[str, Any], records: list[dict[str, Any]], comparison: dict[str, Any]) -> dict[str, str]:
    os.makedirs(run_dir, exist_ok=True)
    json_path = os.path.join(run_dir, "igr_audit.json")
    csv_path = os.path.join(run_dir, "igr_rows.csv")
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump({
            "preset": preset, "records": records, "comparison": comparison,
            "generated_at": _dt.datetime.now().isoformat(),
        }, f, ensure_ascii=False, indent=2)
    with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["row", "doc_no", "status", "full_text", "index2_link"])
        for r in records:
            cells = r["cells"]
            w.writerow([
                r["page_row_index"],
                cells[0] if cells else "",
                cells[-2] if len(cells) >= 2 else "",
                " | ".join(cells[:-1]) if cells else "",
                cells[-1] if cells else "",
            ])
    return {"json_path": json_path, "csv_path": csv_path}


def _pick_case_interactively(args: argparse.Namespace):
    presets = {
        "1": ("demo_1", "Demo Case 1 — Sunita Verma Demo (Flat C-101, TNN6-00002-2024)"),
        "2": ("demo_2", "Demo Case 2 — Rajesh Kumar Demo (Flat 101, PNL3-00001-2026)"),
        "3": ("demo_3", "Demo Case 3 — Amitabh V. Kulkarni (Flat 202, P51700000002)"),
    }
    case_key, pdf_path, mode, browser = args.case, args.pdf, args.mode, args.browser
    if not pdf_path and not case_key:
        print("=" * 68)
        print("   MahaTitle AI — Automated IGR Search & Index-II Fetcher")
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
    mode = "igr" if not mode or mode in ("doc", "igr") else "igr_property"
    return case_key or "demo_1", pdf_path, mode, browser


def _poll_browser_fallback(token: str) -> dict[str, Any] | None:
    print("\n[browser-fallback] Waiting for you to solve CAPTCHA + click Search in Chrome...")
    last_stage = ""
    while True:
        time.sleep(2.0)
        st = get_portal_session_status(token)
        stage = st.get("stage", "")
        if stage != last_stage:
            print(f"      -> stage: {stage}")
            last_stage = stage
        if stage == "extracted":
            return st
        if stage == "closed":
            print("      Chrome closed before extraction completed.")
            return None
        if stage == "error":
            print("      Browser helper reported error:", st.get("error"))
            return None


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="IGR Index-II fetcher & cross-checker.")
    parser.add_argument("--case", help="Preset case key")
    parser.add_argument("--pdf", help="Path to property PDF")
    parser.add_argument("--mode", choices=["doc", "property", "igr", "igr_property"], default="")
    parser.add_argument("--browser", choices=["chromium", "chrome", "msedge"], default="")
    parser.add_argument("--format", choices=["sbi", "lic"], default="sbi")
    parser.add_argument("--browser-fallback", action="store_true")
    parser.add_argument("--year", default="2024")
    args = parser.parse_args(argv)
    case_key, pdf_path, portal_kind, browser_ch = _pick_case_interactively(args)
    if not _APP_OK:
        print("[warn] app.py / core.* not importable — running standalone scraper only.")
        sp = dict(_FAST_PRESET_PARAMS.get(case_key, _FAST_PRESET_PARAMS["demo_1"]))
        doc_key = sp["doc_key"]
    elif not pdf_path and case_key in _FAST_PRESET_PARAMS:
        sp = dict(_FAST_PRESET_PARAMS[case_key])
        doc_key = sp["doc_key"]
        print(f"[1/4] Loaded preset '{case_key}' ({sp['doc_no']}).")
    else:
        print(f"[1/4] Parsing agreement PDF ({pdf_path or case_key})...")
        data, meta, out_filename, doc_key, rera_no, rera_id = _build_case_payload(
            case_key=case_key, pdf_path=pdf_path, report_format=args.format, live_api=False
        )
        payload = _case_json_payload(data, meta, out_filename, doc_key, rera_no, rera_id)
        sp = dict(payload["search_params"])
    stamp = _dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    run_dir = os.path.join(OUTPUT_DIR, "igr_logs", stamp)
    os.makedirs(run_dir, exist_ok=True)
    scraper = IGRScraper(run_dir=run_dir, enable_ocr=True)
    print("[2/4] Contacting IGR portal...")
    try:
        scraper.boot()
    except Exception as e:
        print(f"[error] Could not reach portal: {e}")
        return 1
    print(f"[3/4] Running search: district={sp.get('district')} tahsil={sp.get('taluka')} "
          f"year={args.year} property={sp.get('doc_no') or sp.get('plot_no')}")
    try:
        ok = scraper.run_search_with_captcha_retry(
            district_name=sp.get("district", ""),
            tahsil_name=sp.get("taluka", ""),
            village_text=sp.get("node", ""),
            year=args.year,
            property_no=sp.get("doc_no") or sp.get("plot_no") or "",
        )
    except Exception as e:
        print(f"[error] Search failed: {e}")
        traceback.print_exc()
        return 1
    if not ok and args.browser_fallback and _APP_OK:
        print("[4/4] Headless OCR failed — launching browser fallback...")
        out = launch_prefilled_portal_window(portal_kind, sp)
        if not out.get("launched"):
            print("[error] Browser fallback could not launch:", out.get("message") or out.get("error"))
            return 1
        st = _poll_browser_fallback(out.get("token", ""))
        if st is None:
            return 1
        records = st.get("extracted", {}).get("rows") or []
        records = [{"page_row_index": i, "cells": list(r) if isinstance(r, list) else [str(r)]}
                   for i, r in enumerate(records)]
        comparison = cross_check(sp, records)
        logs = write_run_logs(run_dir, sp, records, comparison)
        if _APP_OK:
            save_manual_portal_override(
                doc_key=doc_key,
                check_name="IGR Maharashtra Index II & Encumbrance Search (13 Yrs)",
                status=comparison["verdict"],
                details=comparison["summary"],
                source="freesearchigrservice.maharashtra.gov.in (Browser Fallback)",
                evidence_url=st.get("url") or IGR_BASE,
                extra_data={"igr_rows": records[:25], "log_files": logs},
            )
        _print_result(comparison, logs, args, case_key, pdf_path)
        return 0
    if not ok:
        print("[4/4] Search failed after all CAPTCHA attempts.")
        print("      Tip: re-run with --browser-fallback to solve CAPTCHA manually.")
        return 1
    print("[4/4] Extracting pages + Index-II documents...")
    records = scraper.iterate_all_pages()
    comparison = cross_check(sp, records)
    logs = write_run_logs(run_dir, sp, records, comparison)
    if _APP_OK:
        try:
            save_manual_portal_override(
                doc_key=doc_key,
                check_name="IGR Maharashtra Index II & Encumbrance Search (13 Yrs)",
                status=comparison["verdict"],
                details=comparison["summary"],
                source="freesearchigrservice.maharashtra.gov.in (Headless)",
                evidence_url=IGR_BASE,
                extra_data={"igr_rows": records[:25], "log_files": logs},
            )
        except Exception as e:
            print(f"[warn] Could not persist verdict: {e}")
    _print_result(comparison, logs, args, case_key, pdf_path)
    return 0


def _print_result(comparison: dict[str, Any], logs: dict[str, str], args: argparse.Namespace,
                  case_key: str, pdf_path: str | None) -> None:
    print("\n" + "=" * 68)
    print("  IGR Extraction & Cross-Check Complete")
    print("=" * 68)
    print(f"  VERDICT   : {comparison['verdict']}")
    print(f"  ROWS      : {comparison['total_rows']} found "
          f"({comparison['actionable_count']} actionable)")
    print(f"  SUMMARY   : {comparison['summary']}")
    print("\n  Checks:")
    for chk in comparison.get("checks") or []:
        mark = "PASS" if chk.get("ok") else "FLAG"
        print(f"    [{mark}] {chk.get('item')}: {chk.get('note')}")
    print("\n  Log files:")
    print(f"    JSON : {logs.get('json_path')}")
    print(f"    CSV  : {logs.get('csv_path')}")
    print("=" * 68 + "\n")


if __name__ == "__main__":
    raise SystemExit(main())