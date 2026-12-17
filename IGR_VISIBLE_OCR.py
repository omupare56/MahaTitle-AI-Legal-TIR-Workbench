"""
IGR_VISIBLE_OCR.py
==================
Visible-browser IGR Document-Number fetcher with screenshot-based CAPTCHA OCR.

Public API (called by core/igr_visible_bridge.py):
    run_visible_from_params(params, run_dir, status_cb=None,
                            enable_manual_captcha_fallback=True,
                            manual_captcha_timeout_s=300) -> dict

CLI dev use (manual):
    python3 IGR_VISIBLE_OCR.py --year 2026 --doc-no 18957
    python3 IGR_VISIBLE_OCR.py --district Raigad --sro-name "Joint S.R.Panvel 4" --year 2026 --doc-no 18957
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
from collections import Counter
from io import BytesIO
from typing import Any

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

try:
    from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
except ImportError:
    print("Playwright not installed: pip install playwright && playwright install chromium")
    raise SystemExit(1)

try:
    import ddddocr  # type: ignore
    _DDDDOCR_OK = True
except ImportError:
    _DDDDOCR_OK = False

try:
    import easyocr  # type: ignore
    _EASYOCR_OK = True
except Exception:
    _EASYOCR_OK = False

from PIL import Image, ImageFilter, ImageOps

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(BASE_DIR, "output")
IGR_URL = "https://freesearchigrservice.maharashtra.gov.in/"
MAX_CAPTCHA_ATTEMPTS = 6

# Default preset (used as fallback for CLI, and if bridge passes partial params)
_PRESET = {
    "doc_key": "18957",
    "district": "Raigad",
    "sro_name": "Joint S.R.Panvel 4",
    "sro_candidates": [
        "Joint S.R.Panvel 4", "Joint S.R. Panvel 4", "Joint SR Panvel 4",
        "Joint S.R.Panvel4", "Panvel 4",
        "सह दु.नि. पनवेल ४", "सह दु.नि.पनवेल ४", "पनवेल ४",
    ],
    "year": "2026",
    "doc_no": "18957",
    "plot_no": "14",
    "flat_no": "507",
    "sector_no": "20",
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

STATUS_REPORT_URL = {
    "4": "isaritaHTMLReportSuchiKramank2_RegLive.aspx",
    "5": "rptIndex2_regLive.aspx",
    "6": "rptIndex2_regLive.aspx",
}

_DDDDOCR_INSTANCE = None


def _get_ddddocr():
    global _DDDDOCR_INSTANCE
    if _DDDDOCR_INSTANCE is None and _DDDDOCR_OK:
        try:
            _DDDDOCR_INSTANCE = ddddocr.DdddOcr(show_ad=False)
            print("[init] ddddocr ready.")
        except Exception as e:
            print(f"[warn] ddddocr init failed: {e}")
            _DDDDOCR_INSTANCE = None
    return _DDDDOCR_INSTANCE


# ---------------------------------------------------------------------------
# Bridge helpers (new)
# ---------------------------------------------------------------------------
def _emit(status_cb, stage: str, detail: str = "", attempt: int = 0):
    """Emit a progress event to the bridge callback if present."""
    if status_cb is not None:
        try:
            status_cb({"stage": stage, "detail": detail,
                       "attempt": attempt, "ts": time.time()})
        except Exception:
            pass
        print(f"   [{stage}] {detail}")


def _screenshot(page, run_dir: str, name: str):
    """Take a full-page screenshot into run_dir; return path or None."""
    try:
        p = os.path.join(run_dir, f"screenshot_{name}.png")
        page.screenshot(path=p)
        return p
    except Exception:
        return None


def _extract_numeric_doc(raw) -> str:
    """Extract numeric part from a doc string ('TNN6-2385-2024' → '2385')."""
    if not raw:
        return ""
    s = str(raw).strip()
    if s.isdigit():
        return s
    m = re.search(r"(\d{2,6})", s)
    return m.group(1) if m else s


# ---------------------------------------------------------------------------
# Frame + modal + tab
# ---------------------------------------------------------------------------
def _find_form_frame(page, timeout_s: float = 30.0):
    deadline = time.time() + timeout_s
    while time.time() < deadline:
        for f in page.frames:
            try:
                if f.query_selector("select") and f.query_selector("input[type='radio']"):
                    return f
                if f.query_selector("img[id*='aptcha'], img[id*='Captcha']"):
                    return f
            except Exception:
                pass
        time.sleep(0.5)
    return None


def _dismiss_search_flow_modal(page) -> bool:
    for f in page.frames:
        try:
            hits = f.eval_on_selector_all(
                "input[type='button'], button, a, span[role='button']",
                """els => els.map(e => ({
                    tag: e.tagName, id: e.id || '',
                    text: (e.innerText || e.value || '').trim(),
                    visible: e.offsetParent !== null
                })).filter(o => o.visible && /close/i.test(o.text))"""
            )
            for h in hits:
                sel = f"#{h['id']}" if h["id"] else f"{h['tag'].lower()}:has-text('{h['text']}')"
                el = f.query_selector(sel)
                if el:
                    el.click(timeout=3000)
                    print("[modal] Closed Search Flow popup.")
                    return True
        except Exception:
            pass
    return False


def _click_document_number_tab(page) -> bool:
    patterns = ["Document Number", "दस्त निहाय", "दस्त हिताय"]
    for f in page.frames:
        try:
            hits = f.eval_on_selector_all(
                "a, input[type='button'], button, li, div[role='tab'], div[onclick]",
                """els => els.map(e => ({
                    tag: e.tagName, id: e.id || '',
                    text: (e.innerText || e.value || '').trim(),
                    visible: e.offsetParent !== null
                })).filter(o => o.visible && o.text && o.text.length < 80)"""
            )
            for h in hits:
                if any(p.lower() in h["text"].lower() for p in patterns):
                    sel = f"#{h['id']}" if h["id"] else f"{h['tag'].lower()}:has-text('{h['text']}')"
                    el = f.query_selector(sel)
                    if el:
                        el.click(timeout=3000)
                        print(f"[tab] Clicked '{h['text']}'")
                        return True
        except Exception:
            pass
    return False


def _select_regular_radio(frame) -> bool:
    clicked = frame.evaluate(
        """() => {
            const radios = Array.from(document.querySelectorAll('input[type="radio"]'));
            for (const r of radios) {
                const label = (r.parentElement?.innerText || '').toLowerCase();
                if (label.includes('regular')) { r.click(); return true; }
            }
            return false;
        }"""
    )
    if clicked:
        print("[radio] Selected 'Regular'.")
        return True
    print("[warn] Regular radio not found.")
    return False


def _find_select_by_label(frame, label_patterns):
    sel_id = frame.evaluate(
        """(patterns) => {
            const selects = Array.from(document.querySelectorAll('select'));
            const lower = patterns.map(p => p.toLowerCase());
            for (const s of selects) {
                let context = '';
                if (s.id) {
                    const lbl = document.querySelector('label[for="' + s.id + '"]');
                    if (lbl) context += (lbl.innerText || '') + ' ';
                }
                if (s.parentElement) context += (s.parentElement.innerText || '') + ' ';
                let prev = s.previousElementSibling;
                if (prev) context += (prev.innerText || '') + ' ';
                if (s.parentElement?.previousElementSibling) {
                    context += (s.parentElement.previousElementSibling.innerText || '') + ' ';
                }
                const ctx = context.toLowerCase();
                if (lower.some(p => ctx.includes(p))) {
                    if (!s.id) s.id = '__igr_lbl_' + Math.random().toString(36).slice(2, 8);
                    return s.id;
                }
            }
            return null;
        }""",
        label_patterns,
    )
    return sel_id


def _find_input_by_label(frame, label_patterns):
    sel_id = frame.evaluate(
        """(patterns) => {
            const inputs = Array.from(document.querySelectorAll('input'));
            const lower = patterns.map(p => p.toLowerCase());
            for (const inp of inputs) {
                const tp = (inp.type || '').toLowerCase();
                if (tp !== 'text' && tp !== 'number' && tp !== '') continue;
                let context = '';
                if (inp.id) {
                    const lbl = document.querySelector('label[for="' + inp.id + '"]');
                    if (lbl) context += (lbl.innerText || '') + ' ';
                }
                if (inp.parentElement) context += (inp.parentElement.innerText || '') + ' ';
                let prev = inp.previousElementSibling;
                if (prev) context += (prev.innerText || '') + ' ';
                if (inp.parentElement?.previousElementSibling) {
                    context += (inp.parentElement.previousElementSibling.innerText || '') + ' ';
                }
                const ctx = context.toLowerCase();
                if (lower.some(p => ctx.includes(p))) {
                    if (!inp.id) inp.id = '__igr_inp_' + Math.random().toString(36).slice(2, 8);
                    return inp.id;
                }
            }
            return null;
        }""",
        label_patterns,
    )
    return sel_id


def _wait_for_options(frame, select_id, min_options=2, timeout_s=15.0):
    deadline = time.time() + timeout_s
    last = 0
    while time.time() < deadline:
        try:
            el = frame.query_selector(f"#{select_id}")
            if el:
                n = len(el.query_selector_all("option"))
                last = n
                if n > min_options:
                    return True
        except Exception:
            pass
        time.sleep(0.5)
    print(f"[warn] #{select_id} still only has {last} option(s) after {timeout_s}s.")
    return False


def _pick_option_and_select(frame, select_id, label, field_name, extra_candidates=None):
    if not select_id:
        print(f"[warn] {field_name}: select element not found.")
        return False
    candidates = [label]
    dev = _DISTRICT_HINTS.get(label)
    if dev:
        candidates.append(dev)
    if extra_candidates:
        candidates.extend(extra_candidates)
    el = frame.query_selector(f"#{select_id}")
    if not el:
        return False
    opts = el.query_selector_all("option")
    for cand in candidates:
        if not cand:
            continue
        for opt in opts:
            text = (opt.inner_text() or "").strip()
            if text.lower() == cand.strip().lower():
                val = opt.get_attribute("value") or ""
                if val:
                    frame.select_option(f"#{select_id}", value=val, timeout=5000)
                    print(f"[select] {field_name} = {text!r} (value={val!r})")
                    return True
        for opt in opts:
            text = (opt.inner_text() or "").strip()
            if cand.strip().lower() in text.lower():
                val = opt.get_attribute("value") or ""
                if val:
                    frame.select_option(f"#{select_id}", value=val, timeout=5000)
                    print(f"[select] {field_name} = {text!r} (value={val!r}, partial)")
                    return True
    print(f"[diag] {field_name}: no option matches {label!r}. First 10 options:")
    for opt in opts[:10]:
        print(f"       value={opt.get_attribute('value')!r}  text={opt.inner_text()!r}")
    return False


# ---------------------------------------------------------------------------
# CAPTCHA — element screenshot based (matches what browser displays)
# ---------------------------------------------------------------------------
_CAPTCHA_SELECTOR = '#imgCaptcha_new, img[id*="aptcha"], img[src*="Captcha"], img[src*="captcha"]'


def _get_captcha_bytes(page, frame) -> bytes:
    """Take a screenshot of the captcha <img> element — exactly what user sees."""
    el = frame.query_selector(_CAPTCHA_SELECTOR)
    if not el:
        raise RuntimeError("CAPTCHA image element not found.")
    deadline = time.time() + 10
    while time.time() < deadline:
        try:
            if el.evaluate("img => img.complete && img.naturalWidth > 0"):
                break
        except Exception:
            pass
        time.sleep(0.2)
    return el.screenshot()


def _wait_for_new_captcha(page, frame, old_bytes: bytes, timeout_s: float = 10.0) -> bytes:
    deadline = time.time() + timeout_s
    while time.time() < deadline:
        try:
            new_bytes = _get_captcha_bytes(page, frame)
            if new_bytes and new_bytes != old_bytes:
                return new_bytes
        except Exception:
            pass
        time.sleep(0.5)
    try:
        return _get_captcha_bytes(page, frame)
    except Exception:
        return b""


def _make_variants(img_bytes: bytes):
    img = Image.open(BytesIO(img_bytes)).convert("L")
    w, h = img.size
    variants = []
    buf = BytesIO(); img.save(buf, format="PNG")
    variants.append(("raw", buf.getvalue()))
    img2 = img.resize((w * 2, h * 2), Image.LANCZOS)
    buf = BytesIO(); img2.save(buf, format="PNG")
    variants.append(("up2x", buf.getvalue()))
    img3 = img.resize((w * 3, h * 3), Image.LANCZOS)
    img3 = ImageOps.autocontrast(img3)
    img3 = img3.filter(ImageFilter.MedianFilter(size=3))
    buf = BytesIO(); img3.save(buf, format="PNG")
    variants.append(("up3x", buf.getvalue()))
    img4 = img3.point(lambda p: 255 if p > 140 else 0)
    buf = BytesIO(); img4.save(buf, format="PNG")
    variants.append(("up3x_th140", buf.getvalue()))
    img5 = img3.point(lambda p: 255 if p > 180 else 0)
    buf = BytesIO(); img5.save(buf, format="PNG")
    variants.append(("up3x_th180", buf.getvalue()))
    img6 = img3.point(lambda p: 255 if p > 100 else 0)
    buf = BytesIO(); img6.save(buf, format="PNG")
    variants.append(("up3x_th100", buf.getvalue()))
    return variants


def _ocr_captcha_bytes(img_bytes: bytes, reader, run_dir: str, attempt: int) -> str:
    stamp = _dt.datetime.now().strftime("%H%M%S")
    raw_path = os.path.join(run_dir, f"captcha_attempt{attempt}_{stamp}.png")
    with open(raw_path, "wb") as f:
        f.write(img_bytes)

    results: list[tuple[str, str]] = []
    variants = _make_variants(img_bytes)

    if _DDDDOCR_OK:
        docr = _get_ddddocr()
        if docr:
            for name, vb in variants:
                try:
                    raw = docr.classification(vb)
                    code = re.sub(r"[^A-Za-z0-9]", "", raw).upper()
                    print(f"      🎯 ddddocr/{name}: '{code}' (len={len(code)})")
                    if code:
                        results.append(("ddddocr", code))
                except Exception as e:
                    print(f"      [!] ddddocr/{name} error: {e}")

    if _EASYOCR_OK and reader is not None:
        for name, vb in variants:
            if not name.startswith("up3x"):
                continue
            try:
                res = reader.readtext(
                    vb, detail=1,
                    allowlist="ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789",
                )
                if res:
                    parts = [t for _, t, _ in res]
                    confs = [c for _, _, c in res]
                    joined = re.sub(r"[^A-Za-z0-9]", "", "".join(parts)).upper()
                    avg_conf = sum(confs) / len(confs) if confs else 0.0
                    print(f"      🤖 easyocr/{name}: '{joined}' conf={avg_conf:.2f} len={len(joined)}")
                    if joined:
                        results.append(("easyocr", joined))
            except Exception as e:
                print(f"      [!] easyocr/{name} error: {e}")

    if not results:
        print("      ❌ All OCR engines returned empty.")
        return ""

    six = [code for _, code in results if len(code) == 6]
    if six:
        best = Counter(six).most_common(1)[0][0]
        print(f"      ✅ Selected length-6: '{best}' ({six.count(best)}/{len(six)} votes)")
        return best
    five = [code for _, code in results if len(code) >= 5]
    if five:
        best = Counter(five).most_common(1)[0][0]
        print(f"      ⚠️ Selected length>=5: '{best}'")
        return best
    best = Counter([code for _, code in results]).most_common(1)[0][0]
    print(f"      ⚠️ Selected fallback: '{best}'")
    return best


def _fill_captcha_and_search(frame, captcha_text):
    cap_sel = frame.evaluate(
        """() => {
            const inputs = Array.from(document.querySelectorAll('input'));
            for (const inp of inputs) {
                const tp = (inp.type || '').toLowerCase();
                if (tp !== 'text' && tp !== '') continue;
                const iid = (inp.id || '').toLowerCase();
                const iname = (inp.name || '').toLowerCase();
                const ip = (inp.placeholder || '').toLowerCase();
                if (iid.includes('txtimg') || iid.includes('captcha') || iname.includes('captcha')
                    || ip.includes('captcha')) {
                    if (!inp.id) inp.id = '__igr_cap_' + Math.random().toString(36).slice(2, 8);
                    return inp.id;
                }
            }
            return null;
        }"""
    )
    if not cap_sel:
        raise RuntimeError("CAPTCHA input not found.")
    frame.fill(f"#{cap_sel}", captcha_text, timeout=5000)

    clicked = frame.evaluate(
        """() => {
            const els = Array.from(document.querySelectorAll('input[type="submit"], input[type="button"], button'));
            for (const e of els) {
                const v = ((e.value || '') + ' ' + (e.innerText || '')).toLowerCase();
                if (v.includes('search') || v.includes('शोध')) { e.click(); return true; }
            }
            return false;
        }"""
    )
    if not clicked:
        raise RuntimeError("Search button not found.")


def _refresh_captcha_image(page, frame):
    refreshed = frame.evaluate(
        """() => {
            const els = Array.from(document.querySelectorAll('img, a, input[type="button"], button'));
            for (const e of els) {
                const id = (e.id || '').toLowerCase();
                const text = ((e.innerText || '') + ' ' + (e.value || '')).toLowerCase();
                if (id.includes('refresh') || id.includes('reload') || text.includes('refresh')) {
                    e.click(); return true;
                }
            }
            return false;
        }"""
    )
    return refreshed


# ---------------------------------------------------------------------------
# Grid + Index-II
# ---------------------------------------------------------------------------
def _grid_has_results(frame):
    try:
        n = frame.eval_on_selector_all("table#RegistrationGrid tr", "els => els.length")
        return n > 1
    except Exception:
        return False


def _extract_grid(frame):
    rows = frame.eval_on_selector_all(
        "table#RegistrationGrid tr",
        """els => els.map(tr => {
            const tds = Array.from(tr.querySelectorAll('td')).map(td => td.innerText.trim());
            let arg = '';
            const a = tr.querySelector('a');
            if (a) {
                const oc = a.getAttribute('onclick') || '';
                const href = a.getAttribute('href') || '';
                const m = (oc + ' ' + href).match(/indexII\\$(\\d+)/);
                if (m) arg = 'indexII$' + m[1];
            }
            return {cells: tds, index2_arg: arg};
        })"""
    )
    return [r for r in rows if r.get("cells") and r["cells"][0].isdigit()]


def _download_index2(page, frame, arg, doc_no, status, run_dir):
    frame.evaluate(f"__doPostBack('RegistrationGrid', {json.dumps(arg)})")
    try:
        page.wait_for_load_state("networkidle", timeout=20000)
    except Exception:
        pass
    report_path = STATUS_REPORT_URL.get(str(status).strip(), STATUS_REPORT_URL["4"])
    report_url = IGR_URL.rstrip("/") + "/" + report_path
    resp = page.context.request.get(report_url)
    html = resp.text()
    safe = re.sub(r"[\\/*?:\"<>|]", "_", str(doc_no)) or "unknown"
    out = os.path.join(run_dir, f"Doc_{safe}.html")
    with open(out, "w", encoding="utf-8") as f:
        f.write(html)
    return out


def _cross_check(preset, records):
    checks = []
    total = len(records)
    want_doc = (preset.get("doc_no") or "").strip().lower()
    doc_hit = any(want_doc and want_doc in " ".join(str(c) for c in r["cells"]).lower() for r in records)
    checks.append({"item": "Document number", "ok": doc_hit,
                   "note": f"'{preset.get('doc_no')}' {'found' if doc_hit else 'not found'}"})
    for key in ("plot_no", "flat_no", "sector_no"):
        val = str(preset.get(key) or "").strip().lower()
        if not val or val == "n/a":
            continue
        hit = any(val in " ".join(str(c) for c in r["cells"]).lower() for r in records)
        checks.append({"item": key, "ok": hit,
                       "note": f"'{preset.get(key)}' {'found' if hit else 'not found'}"})
    ok_all = all(c["ok"] for c in checks) if checks else False
    verdict = "VERIFIED" if ok_all and total > 0 else ("FLAGGED" if total else "NO_RESULTS")
    return {
        "verdict": verdict,
        "summary": f"{total} rows; " + "; ".join(f"{c['item']}:{'OK' if c['ok'] else 'FLAG'}" for c in checks),
        "checks": checks, "total_rows": total, "actionable_count": total,
    }


def _write_logs(run_dir, preset, records, comparison):
    os.makedirs(run_dir, exist_ok=True)
    json_path = os.path.join(run_dir, "igr_audit.json")
    csv_path = os.path.join(run_dir, "igr_rows.csv")
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump({"preset": preset, "records": records, "comparison": comparison,
                   "generated_at": _dt.datetime.now().isoformat()}, f, ensure_ascii=False, indent=2)
    with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["row", "doc_no", "status", "full_text", "index2_file"])
        for i, r in enumerate(records):
            cells = r["cells"]
            w.writerow([i, cells[0] if cells else "",
                        cells[-2] if len(cells) >= 2 else "",
                        " | ".join(cells[:-1]) if cells else "",
                        r.get("index2_file", "")])
    return {"json_path": json_path, "csv_path": csv_path}


def _print_result(comparison, logs, records, sp):
    print("\n" + "=" * 68)
    print("  IGR Extraction & Cross-Check Complete")
    print("=" * 68)
    print(f"  VERDICT   : {comparison['verdict']}")
    print(f"  ROWS      : {comparison['total_rows']} found ({comparison['actionable_count']} actionable)")
    print(f"  SUMMARY   : {comparison['summary']}")
    print("\n  Complete Details of Matched Rows:")
    print("  " + "-" * 64)
    for i, r in enumerate(records[:15]):
        c = r["cells"]
        print(f"  [{i}] Doc.No : {c[0] if len(c) > 0 else ''}")
        print(f"      Type   : {c[1] if len(c) > 1 else ''}")
        print(f"      Date   : {c[2] if len(c) > 2 else ''}")
        print(f"      SRO    : {c[3] if len(c) > 3 else ''}")
        print(f"      Status : {c[-2] if len(c) >= 2 else ''}")
        print(f"      Seller : {(c[4] if len(c) > 4 else '')[:100]}")
        print(f"      Buyer  : {(c[5] if len(c) > 5 else '')[:100]}")
        print(f"      Prop   : {(c[6] if len(c) > 6 else '')[:100]}")
        print(f"      IndexII: {r.get('index2_file', '')}")
        print("      " + "-" * 60)
    if len(records) > 15:
        print(f"  ... and {len(records) - 15} more rows (see CSV)")
    print("\n  Log files:")
    print(f"    JSON : {logs.get('json_path')}")
    print(f"    CSV  : {logs.get('csv_path')}")
    print("=" * 68 + "\n")


# ---------------------------------------------------------------------------
# Form-state verification (without page reload)
# ---------------------------------------------------------------------------
def _ensure_form_filled(page, frame, district_name, sro_candidates, year, property_no):
    dist_id = _find_select_by_label(frame, ["district", "जिल्हा"])
    cur_dist = frame.evaluate(
        """(id) => { const el = document.getElementById(id);
                     return el ? el.options[el.selectedIndex]?.text || '' : ''; }""",
        dist_id,
    ) if dist_id else ""
    if not cur_dist or cur_dist.lower().startswith("---") or "select" in cur_dist.lower():
        print("      [refill] district reset; re-selecting...")
        _pick_option_and_select(frame, dist_id, district_name, "district")
        try:
            page.wait_for_load_state("networkidle", timeout=15000)
        except Exception:
            pass
        time.sleep(0.8)
        frame = _find_form_frame(page, timeout_s=15) or frame

    sro_id = _find_select_by_label(frame, ["sro", "दुय्यम निबंधक"])
    cur_sro = frame.evaluate(
        """(id) => { const el = document.getElementById(id);
                     return el ? el.options[el.selectedIndex]?.text || '' : ''; }""",
        sro_id,
    ) if sro_id else ""
    if not cur_sro or cur_sro.lower().startswith("---") or "select" in cur_sro.lower():
        print("      [refill] sro reset; re-selecting...")
        _wait_for_options(frame, sro_id, min_options=2, timeout_s=10.0)
        _pick_option_and_select(frame, sro_id, sro_candidates[0], "sro",
                                extra_candidates=sro_candidates)
        try:
            page.wait_for_load_state("networkidle", timeout=15000)
        except Exception:
            pass
        time.sleep(0.8)
        frame = _find_form_frame(page, timeout_s=15) or frame

    year_id = _find_select_by_label(frame, ["year", "वर्ष"])
    cur_year = frame.evaluate(
        """(id) => { const el = document.getElementById(id);
                     return el ? el.options[el.selectedIndex]?.text || '' : ''; }""",
        year_id,
    ) if year_id else ""
    if not cur_year or cur_year.lower().startswith("---") or "select" in cur_year.lower():
        print("      [refill] year reset; re-selecting...")
        _wait_for_options(frame, year_id, min_options=2, timeout_s=10.0)
        _pick_option_and_select(frame, year_id, year, "year")
        time.sleep(0.4)
        frame = _find_form_frame(page, timeout_s=15) or frame

    doc_id = _find_input_by_label(frame, ["doc.no", "दस्त क्रमांक", "doc no", "document"])
    cur_doc = frame.evaluate(
        """(id) => { const el = document.getElementById(id); return el ? el.value || '' : ''; }""",
        doc_id,
    ) if doc_id else ""
    if not cur_doc:
        print("      [refill] doc no empty; filling...")
        if doc_id:
            frame.fill(f"#{doc_id}", property_no, timeout=5000)

    return frame


# ---------------------------------------------------------------------------
# Main flow — modified to accept params via args + return structured result
# ---------------------------------------------------------------------------
def run_visible(args) -> dict:
    result: dict[str, Any] = {
        "success": False,
        "manual_captcha_used": False,
        "records": [],
        "comparison": {},
        "logs": {},
        "screenshots": [],
        "error": None,
        "captcha_attempts": 0,
    }

    if not _EASYOCR_OK and not _DDDDOCR_OK:
        msg = "Neither ddddocr nor easyocr installed."
        print(msg)
        result["error"] = msg
        return result

    # Extract from args with fallback to preset
    district_name = getattr(args, "district", None) or _PRESET["district"]
    sro_name = getattr(args, "sro_name", None) or _PRESET["sro_name"]
    sro_candidates = getattr(args, "sro_candidates", None) or list(_PRESET["sro_candidates"])
    year = getattr(args, "year", None) or _PRESET["year"]
    property_no = _extract_numeric_doc(getattr(args, "doc_no", None) or _PRESET["doc_no"])
    plot_no = getattr(args, "plot_no", None) or _PRESET.get("plot_no", "")
    flat_no = getattr(args, "flat_no", None) or _PRESET.get("flat_no", "")
    sector_no = getattr(args, "sector_no", None) or _PRESET.get("sector_no", "")
    doc_key = getattr(args, "doc_key", None) or _PRESET.get("doc_key", "")

    if not sro_candidates:
        if sro_name:
            sro_candidates = [sro_name]
            dev = _DISTRICT_HINTS.get(sro_name)
            if dev:
                sro_candidates.append(dev)
        else:
            sro_candidates = list(_PRESET["sro_candidates"])

    preset = {
        "doc_key": doc_key,
        "district": district_name,
        "sro_name": sro_name,
        "sro_candidates": sro_candidates,
        "year": year,
        "doc_no": property_no,
        "plot_no": plot_no,
        "flat_no": flat_no,
        "sector_no": sector_no,
    }

    status_cb = getattr(args, "status_cb", None)
    custom_run_dir = getattr(args, "run_dir", None)
    is_bridge_mode = status_cb is not None or custom_run_dir is not None
    browser_type = getattr(args, "browser", "chromium")
    keep_open = getattr(args, "keep_open", False)
    manual_timeout = getattr(args, "manual_captcha_timeout_s", 300)

    stamp = _dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    if custom_run_dir:
        run_dir = custom_run_dir
    else:
        run_dir = os.path.join(OUTPUT_DIR, "igr_logs", stamp)
    os.makedirs(run_dir, exist_ok=True)

    print(f"[run] District={district_name} SRO={sro_name} Year={year} DocNo={property_no}")
    print(f"[init] ddddocr={'ON' if _DDDDOCR_OK else 'off'}, easyocr={'ON' if _EASYOCR_OK else 'off'}")
    _emit(status_cb, "opening",
          f"district={district_name} sro={sro_name} year={year} doc={property_no}")

    reader = None
    if _EASYOCR_OK:
        print("[init] Loading EasyOCR (fallback)...")
        reader = easyocr.Reader(["en"], gpu=False)
    if _DDDDOCR_OK:
        _get_ddddocr()

    with sync_playwright() as p:
        launch_kwargs: dict[str, Any] = {"headless": False}
        if browser_type == "chrome":
            launch_kwargs["channel"] = "chrome"
        elif browser_type == "msedge":
            launch_kwargs["channel"] = "msedge"
        browser = p.chromium.launch(**launch_kwargs)
        context = browser.new_context(viewport={"width": 1400, "height": 900})
        page = context.new_page()
        errored = False

        try:
            print("[setup] Opening IGR portal...")
            page.goto(IGR_URL, wait_until="domcontentloaded", timeout=60000)
            page.wait_for_load_state("networkidle", timeout=30000)
            time.sleep(1.0)
            _dismiss_search_flow_modal(page)
            time.sleep(0.5)
            _emit(status_cb, "modal_dismissed", "")
            _click_document_number_tab(page)
            _emit(status_cb, "tab_clicked", "")
            try:
                page.wait_for_load_state("networkidle", timeout=15000)
            except Exception:
                pass
            time.sleep(0.8)

            frame = _find_form_frame(page, timeout_s=30)
            if not frame:
                raise RuntimeError("Could not find form frame.")

            print("\n[form] Filling form once (will persist across CAPTCHA attempts)...")
            _select_regular_radio(frame)
            time.sleep(0.5)
            frame = _find_form_frame(page, timeout_s=15) or frame

            dist_id = _find_select_by_label(frame, ["district", "जिल्हा"])
            print(f"      district select id = {dist_id!r}")
            if not _pick_option_and_select(frame, dist_id, district_name, "district"):
                raise RuntimeError(f"District '{district_name}' not found.")
            try:
                page.wait_for_load_state("networkidle", timeout=15000)
            except Exception:
                pass
            time.sleep(0.8)
            frame = _find_form_frame(page, timeout_s=15) or frame

            sro_id = _find_select_by_label(frame, ["sro", "दुय्यम निबंधक"])
            print(f"      sro select id = {sro_id!r}; waiting for options...")
            _wait_for_options(frame, sro_id, min_options=2, timeout_s=15.0)
            frame = _find_form_frame(page, timeout_s=15) or frame
            sro_id = _find_select_by_label(frame, ["sro", "दुय्यम निबंधक"])
            if not _pick_option_and_select(frame, sro_id, sro_candidates[0], "sro",
                                           extra_candidates=sro_candidates):
                raise RuntimeError(f"SRO '{sro_candidates[0]}' not found.")
            try:
                page.wait_for_load_state("networkidle", timeout=15000)
            except Exception:
                pass
            time.sleep(0.8)
            frame = _find_form_frame(page, timeout_s=15) or frame

            year_id = _find_select_by_label(frame, ["year", "वर्ष"])
            print(f"      year select id = {year_id!r}; waiting for options...")
            _wait_for_options(frame, year_id, min_options=2, timeout_s=10.0)
            frame = _find_form_frame(page, timeout_s=15) or frame
            year_id = _find_select_by_label(frame, ["year", "वर्ष"])
            if not _pick_option_and_select(frame, year_id, year, "year"):
                raise RuntimeError(f"Year '{year}' not found.")
            time.sleep(0.4)
            frame = _find_form_frame(page, timeout_s=15) or frame

            doc_id = _find_input_by_label(frame, ["doc.no", "दस्त क्रमांक", "doc no", "document"])
            print(f"      doc input id = {doc_id!r}")
            if doc_id:
                frame.fill(f"#{doc_id}", property_no, timeout=5000)

            shot = _screenshot(page, run_dir, "form")
            if shot:
                result["screenshots"].append(shot)
            _emit(status_cb, "form_filled",
                  f"district={district_name} sro={sro_name} year={year} doc={property_no}")

            print("\n[captcha] Form filled. Starting CAPTCHA loop (no reload)...")
            success = False
            img_bytes: bytes = b""
            last_attempt = 0

            for attempt in range(1, MAX_CAPTCHA_ATTEMPTS + 1):
                last_attempt = attempt
                result["captcha_attempts"] = attempt
                print(f"\n[captcha] Attempt {attempt}/{MAX_CAPTCHA_ATTEMPTS}...")
                _emit(status_cb, "captcha_attempt",
                      f"attempt {attempt}/{MAX_CAPTCHA_ATTEMPTS}", attempt)

                frame = _find_form_frame(page, timeout_s=15) or frame
                frame = _ensure_form_filled(page, frame, district_name,
                                            sro_candidates, year, property_no)

                if attempt == 1:
                    print("      🎯 Sacrificial submit (portal rejects first attempt by design)")
                    try:
                        _fill_captcha_and_search(frame, "AAAAAA")
                    except Exception as e:
                        print(f"      [!] Sacrificial submit error: {e}")
                    time.sleep(2.5)
                    try:
                        page.wait_for_load_state("networkidle", timeout=15000)
                    except Exception:
                        pass
                    frame = _find_form_frame(page, timeout_s=15) or frame
                    img_bytes = _wait_for_new_captcha(page, frame, b"", timeout_s=10)
                    _emit(status_cb, "captcha_attempt", "sacrificial submit done", attempt)
                    continue

                if not img_bytes:
                    try:
                        img_bytes = _get_captcha_bytes(page, frame)
                    except Exception as e:
                        print(f"      [!] Could not screenshot captcha: {e}")
                        time.sleep(1.5)
                        continue

                code = _ocr_captcha_bytes(img_bytes, reader, run_dir, attempt)
                _emit(status_cb, "captcha_ocr", f"guess={code}", attempt)

                if not code or len(code) < 5:
                    print(f"      ⚠️ OCR result too short ({code!r}); refreshing.")
                    _refresh_captcha_image(page, frame)
                    time.sleep(1.5)
                    img_bytes = b""
                    continue

                print(f"      📝 Typing captcha: {code!r}")
                try:
                    _fill_captcha_and_search(frame, code)
                except Exception as e:
                    print(f"      [!] Submit error: {e}")
                    time.sleep(1.5)
                    continue
                _emit(status_cb, "captcha_submitted", f"typed={code}", attempt)

                time.sleep(2.5)
                try:
                    page.wait_for_load_state("networkidle", timeout=15000)
                except Exception:
                    pass
                frame = _find_form_frame(page, timeout_s=15) or frame

                if _grid_has_results(frame):
                    print("      ✅ Search returned results.")
                    success = True
                    break

                print("      ❌ CAPTCHA rejected. Waiting for new captcha image...")
                img_bytes = _wait_for_new_captcha(page, frame, img_bytes, timeout_s=10)

            if not success and manual_timeout > 0:
                print(f"\n[manual-fallback] All OCR attempts failed. "
                      f"Waiting {manual_timeout}s for manual solve...")
                _emit(status_cb, "manual_captcha_wait",
                      f"waiting {manual_timeout}s for manual solve", last_attempt)
                deadline = time.time() + manual_timeout
                while time.time() < deadline:
                    frame = _find_form_frame(page, timeout_s=5) or frame
                    if frame and _grid_has_results(frame):
                        print("[auto] Grid detected after manual solve.")
                        success = True
                        result["manual_captcha_used"] = True
                        _emit(status_cb, "manual_captcha_resolved", "user solved it", 0)
                        break
                    time.sleep(2.0)

            if not success:
                raise RuntimeError("CAPTCHA not solved (OCR + manual fallback failed)")

            shot = _screenshot(page, run_dir, "grid")
            if shot:
                result["screenshots"].append(shot)

            print("\n[auto] Reading result grid...")
            frame = _find_form_frame(page, timeout_s=15) or frame
            records = _extract_grid(frame)
            print(f"[auto] {len(records)} rows extracted.")
            _emit(status_cb, "grid_ready", f"{len(records)} rows")

            index2_count = 0
            for i, rec in enumerate(records):
                arg = rec.get("index2_arg")
                if not arg:
                    rec["index2_file"] = "no-link"
                    continue
                doc_no_rec = rec["cells"][0] if rec["cells"] else f"row{i}"
                status = rec["cells"][-2] if len(rec["cells"]) >= 2 else "4"
                try:
                    path = _download_index2(page, frame, arg, doc_no_rec, status, run_dir)
                    rec["index2_file"] = path
                    index2_count += 1
                    print(f"      [doc] {doc_no_rec} -> {os.path.basename(path)}")
                    frame = _find_form_frame(page, timeout_s=15) or frame
                except Exception as e:
                    rec["index2_file"] = f"error: {e}"
                    print(f"      [!] {doc_no_rec}: {e}")

            print(f"[auto] Downloaded {index2_count} Index-II HTML reports.")
            _emit(status_cb, "index2_downloaded", f"{index2_count} files")

            comparison = _cross_check(preset, records)
            logs = _write_logs(run_dir, preset, records, comparison)
            _print_result(comparison, logs, records, preset)

            result["success"] = True
            result["records"] = records
            result["comparison"] = comparison
            result["logs"] = logs
            _emit(status_cb, "done", comparison.get("verdict", ""))

        except Exception as e:
            errored = True
            result["error"] = str(e)
            print(f"[error] {e}")
            _emit(status_cb, "error", str(e))
            shot = _screenshot(page, run_dir, "error")
            if shot:
                result["screenshots"].append(shot)
            if not is_bridge_mode:
                print("Browser left open for inspection.")
        finally:
            if not is_bridge_mode and (errored or keep_open):
                try:
                    input("Press Enter to close the browser...")
                except Exception:
                    pass
            try:
                browser.close()
            except Exception:
                pass

    return result


# ---------------------------------------------------------------------------
# Public API for the FastAPI bridge
# ---------------------------------------------------------------------------
def run_visible_from_params(
    params: dict,
    run_dir: str,
    status_cb=None,
    enable_manual_captcha_fallback: bool = True,
    manual_captcha_timeout_s: int = 300,
) -> dict:
    """Bridge entry point. Returns structured result dict.

    params (required keys): district, sro_name, year, doc_no
    params (optional keys): sro_candidates, plot_no, flat_no, sector_no,
                            doc_key, browser
    """
    for key in ("district", "sro_name", "year", "doc_no"):
        if not params.get(key):
            msg = f"missing required param '{key}'"
            print(f"[run_visible_from_params] {msg}")
            _emit(status_cb, "error", msg)
            return {
                "success": False,
                "manual_captcha_used": False,
                "records": [],
                "comparison": {},
                "logs": {},
                "screenshots": [],
                "error": msg,
                "captcha_attempts": 0,
            }

    if not enable_manual_captcha_fallback:
        manual_captcha_timeout_s = 0

    ns = argparse.Namespace(
        year=str(params.get("year") or ""),
        doc_no=str(params.get("doc_no") or ""),
        browser=str(params.get("browser") or "chromium"),
        keep_open=False,
        district=params.get("district"),
        sro_name=params.get("sro_name"),
        sro_candidates=params.get("sro_candidates"),
        plot_no=params.get("plot_no") or "",
        flat_no=params.get("flat_no") or "",
        sector_no=params.get("sector_no") or "",
        doc_key=params.get("doc_key") or "",
        run_dir=run_dir,
        status_cb=status_cb,
        manual_captcha_timeout_s=manual_captcha_timeout_s,
    )
    return run_visible(ns)


# ---------------------------------------------------------------------------
# CLI (dev use)
# ---------------------------------------------------------------------------
def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        description="Visible IGR Document-Number fetcher (CLI dev use)."
    )
    parser.add_argument("--year", default="2026")
    parser.add_argument("--doc-no", default="18957")
    parser.add_argument("--district", default="")
    parser.add_argument("--sro-name", default="")
    parser.add_argument("--browser", choices=["chromium", "chrome", "msedge"],
                        default="chromium")
    parser.add_argument("--keep-open", action="store_true")
    args = parser.parse_args(argv)
    result = run_visible(args)
    return 0 if result.get("success") else 1


if __name__ == "__main__":
    raise SystemExit(main())