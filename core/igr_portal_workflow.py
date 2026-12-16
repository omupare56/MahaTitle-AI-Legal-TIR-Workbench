"""
IGR Search Table & Index-II Auto-Extractor, Cross-Checker, and Audit Logger.

Inspired by the RBSK human-in-the-loop browser pattern:
- Never solves or bypasses CAPTCHAs.
- Waits until the user solves the CAPTCHA on freesearchigrservice.maharashtra.gov.in
  and the ASP.NET results grid (`upRegistrationGrid` / `tblGV`) renders.
- Automatically scrapes all Search Result rows + opens matching `HtmlReport.aspx`
  Index-II sheets inside the same authenticated session, cross-checks details
  against the parsed Property PDF (Doc No., Parties, Plot/Flat, Consideration,
  Stamp Duty, and Bank NOIs), and writes CSV/JSON logs under `output/igr_logs/`.
"""

import csv
import json
import os
import re
from datetime import datetime
from typing import Any, Dict, List, Optional

from core.igr_filter import IGRSmartFilter


def _norm_spaces(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").replace("\xa0", " ")).strip()


def _parse_inr_amount(text: str) -> float:
    cleaned = (text or "").replace(",", "").strip()
    m = re.search(r"(\d+(?:\.\d{1,2})?)", cleaned)
    return float(m.group(1)) if m else 0.0


def parse_index2_text(raw_text: str) -> Dict[str, Any]:
    """
    Parse structured Index-II (`HtmlReport.aspx` / सूची क्र. २) fields from Marathi or English text.
    """
    txt = (raw_text or "").replace("\r", "")
    flat = _norm_spaces(txt)

    def _grab(patterns: List[str]) -> str:
        for pat in patterns:
            m = re.search(pat, txt, re.I | re.M)
            if m:
                val = _norm_spaces(m.group(1))
                if val:
                    return val
        return ""

    doc_type = _grab([
        r"(?:दस्ताचा प्रकार|Nature of Document|Document Type|Doc\.?\s*Type)\s*[:\-–]?\s*([^\n]+)",
    ])
    doc_no = _grab([
        r"(?:दस्त क्रमांक|दस्त क्र\.?|Document No\.?|Reg\.?\s*No\.?)\s*[:\-–]?\s*([A-Z]{2,5}\d{0,2}[-/]\d{1,6}[-/]\d{4}|\d{1,6}[-/]\d{4})",
    ])
    if not doc_no:
        m_doc = re.search(r"\b([A-Z]{2,5}\d{0,2}-\d{1,6}-20\d{2})\b", flat)
        doc_no = m_doc.group(1) if m_doc else ""

    reg_date = _grab([
        r"(?:नोंदणी(?:चा)? दिनांक|Date of Registration|Reg\.?\s*Date)\s*[:\-–]?\s*(\d{2}[/\-.]\d{2}[/\-.]\d{4})",
    ])
    exec_date = _grab([
        r"(?:निष्पादनाचा दिनांक|Date of Execution)\s*[:\-–]?\s*(\d{2}[/\-.]\d{2}[/\-.]\d{4})",
    ])
    cons_str = _grab([
        r"(?:मोबदला|Consideration(?:\s*Amount)?)\s*[:\-–]?\s*(?:Rs\.?|₹)?\s*([\d,]+(?:\.\d{1,2})?)",
    ])
    mkt_str = _grab([
        r"(?:बाजारभाव(?:\s*\([^)]*\))?|Market Value)\s*[:\-–]?\s*(?:Rs\.?|₹)?\s*([\d,]+(?:\.\d{1,2})?)",
    ])
    sd_str = _grab([
        r"(?:मुद्रांक शुल्क|बाजारभावाप्रमाणे मुद्रांक शुल्क|Stamp Duty(?:\s*Paid)?)\s*[:\-–]?\s*(?:Rs\.?|₹)?\s*([\d,]+(?:\.\d{1,2})?)",
    ])
    reg_fee_str = _grab([
        r"(?:नोंदणी शुल्क|Registration Fee)\s*[:\-–]?\s*(?:Rs\.?|₹)?\s*([\d,]+(?:\.\d{1,2})?)",
    ])
    seller = _grab([
        r"(?:दस्त करणाऱ्या पक्षाचे नाव|लिहून देणार|Executant\s*/?\s*Seller|Seller(?:\(s\))?|Party\s*1)\s*[:\-–]?\s*([^\n]+)",
    ])
    buyer = _grab([
        r"(?:दस्त करून घेणाऱ्या पक्षाचे नाव|लिहून घेणार|Claimant\s*/?\s*Purchaser|Buyer(?:\(s\))?|Purchaser(?:\(s\))?|Party\s*2)\s*[:\-–]?\s*([^\n]+)",
    ])
    prop_desc = _grab([
        r"(?:भूमापन,?\s*पो\.?हि\.?\s*व\s*घर\s*क्र\.?|मिळकतीचे वर्णन|Property Description|Schedule of Property)\s*[:\-–]?\s*([^\n]+(?:\n[^\n]{1,120})?)",
    ])
    sro = _grab([
        r"(?:दुय्यम निबंधक कार्यालय|दु\.?\s*नि\.?\s*कार्यालय|Sub[- ]?Registrar(?:\s*Office)?|SRO Name)\s*[:\-–]?\s*([^\n]+)",
    ])

    return {
        "doc_type": doc_type,
        "doc_no": doc_no,
        "reg_date": reg_date or exec_date,
        "consideration": _parse_inr_amount(cons_str),
        "market_value": _parse_inr_amount(mkt_str),
        "stamp_duty": _parse_inr_amount(sd_str),
        "registration_fee": _parse_inr_amount(reg_fee_str),
        "seller": seller,
        "buyer": buyer,
        "property_desc": prop_desc,
        "sro": sro,
        "raw_excerpt": flat[:1200],
    }


def detect_igr_results_state(page) -> Dict[str, Any]:
    """Check without blocking whether `freesearchigrservice` currently displays results or no-record status."""
    return page.evaluate(
        r"""() => {
            const overlay = '#mahatitle-autopilot-hud, #mahatitle-igr-banner';
            const isVisible = el => el.getClientRects().length > 0
                && getComputedStyle(el).visibility === 'visible' && !el.closest(overlay);
            const text = [];
            const validationText = [];
            if (document.body) {
                const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
                for (let node = walker.nextNode(); node; node = walker.nextNode()) {
                    const parent = node.parentElement;
                    if (!node.textContent.trim() || !parent || !isVisible(parent)) continue;
                    text.push(node.textContent);
                    if (parent.closest('[role="alert"], [aria-invalid="true"], .field-validation-error, .validation-summary-errors')) {
                        validationText.push(node.textContent);
                    }
                }
            }
            const bodyTxt = text.join(' ');
            const rejected = /\b(?:(?:invalid|incorrect|wrong)\s+captcha|captcha\s+(?:(?:is\s+)?(?:invalid|incorrect|required)|does\s+not\s+match|mismatch))\b/i.test(bodyTxt);
            const required = /\b(?:enter\s+(?:(?:a|the)\s+)?(?:valid\s+)?captcha|please\s+enter\s+(?:the\s+)?image)\b/i.test(validationText.join(' '));
            if (rejected || required) {
                return { ready: false, status: 'captcha_retry', message: 'IGR rejected the CAPTCHA. Enter the code currently shown and click Search again.' };
            }

            const noRec = /no\s+records?\s+found|no\s+data\s+found|रेकॉर्ड\s+उपलब्ध\s+नाही|माहिती\s+उपलब्ध\s+नाही/i.test(bodyTxt);
            const containers = Array.from(document.querySelectorAll('#upRegistrationGrid, #tblGV, #RegistrationGrid, table[id*="Registration" i], table[id*="Grid" i]')).filter(isVisible);
            const tables = Array.from(document.querySelectorAll('table')).filter(
                tbl => isVisible(tbl) && (!containers.length || containers.some(el => el.contains(tbl)))
            );

            let bestRows = [];
            let headers = [];
            let hasIndexBtn = false;

            for (const tbl of tables) {
                const trs = Array.from(tbl.rows).filter(isVisible);
                if (trs.length < 2) continue;
                const hdrCells = Array.from(trs[0].querySelectorAll('th, td')).map(c => (c.innerText || '').trim());
                const hdrJoined = hdrCells.join(' ').toLowerCase();
                if (!/(doc|reg|sro|party|purchaser|seller|property|दस्त|नोंदणी|मिळकत|index|पक्ष|खरेदी|विक्री|अ\.?\s*क्र|अनु)/i.test(hdrJoined)) continue;

                const parsedRows = [];
                for (let rIdx = 1; rIdx < trs.length; rIdx++) {
                    const tds = Array.from(trs[rIdx].querySelectorAll('td'));
                    if (tds.length < 2) continue;
                    const vals = tds.map(td => (td.innerText || '').trim());
                    if (vals.every(v => !v)) continue;
                    let idxCall = '';
                    const candEls = Array.from(trs[rIdx].querySelectorAll('a, input[type="submit"], input[type="button"], button'));
                    const linkEl = candEls.find(el => {
                        const sig = [
                            el.getAttribute('onclick') || '',
                            el.getAttribute('href') || '',
                            el.getAttribute('value') || '',
                            el.innerText || ''
                        ].join(' ');
                        return /index|NewWindowCall|HtmlReport|__doPostBack/i.test(sig);
                    }) || trs[rIdx].querySelector('a');
                    if (linkEl) {
                        const nm = linkEl.getAttribute('name') || '';
                        idxCall = [linkEl.getAttribute('onclick') || '', linkEl.getAttribute('href') || '', nm ? ('ctrlname:' + nm) : ''].filter(Boolean).join(' | ');
                        if (/index|NewWindowCall|HtmlReport|__doPostBack|ctrlname:/i.test(idxCall + ' ' + (linkEl.innerText || '') + ' ' + (linkEl.value || ''))) {
                            hasIndexBtn = true;
                        }
                    }
                    parsedRows.push({
                        row_index: rIdx,
                        cells: vals,
                        index_action: idxCall
                    });
                }
                if (parsedRows.length > bestRows.length) {
                    bestRows = parsedRows;
                    headers = hdrCells;
                }
            }

            if (bestRows.length > 0) {
                return { ready: true, status: 'rows_found', headers, rows: bestRows, has_index_btn: hasIndexBtn };
            }
            if (noRec) {
                return { ready: true, status: 'no_records', headers: [], rows: [], has_index_btn: false };
            }
            return { ready: false, status: 'waiting', message: 'Waiting for search submission' };
        }"""
    )


def _row_to_structured(headers: List[str], cells: List[str], index_action: str = "") -> Dict[str, Any]:
    """Normalize a scraped ASP.NET GridView IGR table row into standard filter/comparison fields."""
    mapped: Dict[str, str] = {}
    for idx, val in enumerate(cells):
        h = headers[idx] if idx < len(headers) else f"Col{idx}"
        mapped[h] = val

    joined = " | ".join(c for c in cells if c)
    doc_no = ""
    doc_type = ""
    reg_date = ""
    sro = ""
    parties: List[str] = []
    prop_desc = ""
    year = 0

    for h, val in mapped.items():
        hl = h.lower()
        if any(k in hl for k in ("docno", "doc no", "document no", "दस्त क्र")) and not doc_no:
            doc_no = val
        elif any(k in hl for k in ("dname", "doc name", "doc type", "प्रकार")) and not doc_type:
            doc_type = val
        elif any(k in hl for k in ("rdate", "reg", "date", "दिनांक")) and not reg_date:
            reg_date = val
        elif any(k in hl for k in ("sro", "निबंधक")) and not sro:
            sro = val
        elif any(k in hl for k in ("seller", "purchaser", "party", "पक्ष")):
            if val:
                parties.append(val)
        elif any(k in hl for k in ("property", "desc", "मिळकत", "area")) and not prop_desc:
            prop_desc = val

    if not doc_no:
        m_doc = re.search(r"\b([A-Z]{2,5}\d?-\d{1,6}-20\d{2}|\d{1,6}/20\d{2})\b", joined)
        doc_no = m_doc.group(1) if m_doc else ""
    if not reg_date:
        m_dt = re.search(r"\b(\d{2}[/\-.]\d{2}[/\-.]\d{4})\b", joined)
        reg_date = m_dt.group(1) if m_dt else ""
    m_yr = re.search(r"\b(20\d{2})\b", doc_no or reg_date or joined)
    if m_yr:
        year = int(m_yr.group(1))
    if not prop_desc:
        prop_desc = max(cells, key=len) if cells else ""

    return {
        "year": year,
        "doc_no": doc_no or "Unknown",
        "doc_type": doc_type or "Registered Document",
        "reg_date": reg_date,
        "sro": sro,
        "parties": parties,
        "property_description": prop_desc,
        "consideration": "",
        "raw_cells": cells,
        "mapped": mapped,
        "index_action": index_action,
    }


def _wait_and_frame_index2(page_obj) -> None:
    """Wait for the full Index-II sheet (सूची क्र. २) to render and scroll to top before snapping proof PNG."""
    if page_obj is None:
        return
    try:
        page_obj.wait_for_load_state("networkidle", timeout=2500)
    except Exception:
        try:
            page_obj.wait_for_timeout(250)
        except Exception:
            pass
    try:
        page_obj.evaluate("() => { window.scrollTo(0, 0); }")
        page_obj.wait_for_timeout(120)
    except Exception:
        pass


def _save_igr_screenshot(page_obj, screenshot_dir: Optional[str], stem: str) -> Optional[str]:
    """Capture a crisp PNG proof screenshot after the target content has settled and framed."""
    if not screenshot_dir or page_obj is None:
        return None
    try:
        if hasattr(page_obj, "is_closed") and page_obj.is_closed():
            return None
        if not hasattr(page_obj, "screenshot"):
            return None
        _wait_and_frame_index2(page_obj)
        os.makedirs(screenshot_dir, exist_ok=True)
        safe_stem = re.sub(r"[^A-Za-z0-9_\-]+", "_", stem or "IGR_Proof").strip("_") or "IGR_Proof"
        out_png = os.path.join(screenshot_dir, f"{safe_stem}.png")
        page_obj.screenshot(path=out_png, full_page=False)
        return out_png
    except Exception:
        return None


def scrape_igr_results_from_page(
    page,
    context,
    params: Dict[str, Any],
    max_index2: int = 4,
    screenshot_dir: Optional[str] = None,
    download_dirs: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """
    Scrape visible IGR Search Result Grid rows and fetch Index-II (`HtmlReport.aspx`)
    for matching documents inside the live authenticated Playwright browser session.
    """
    state = detect_igr_results_state(page)
    if not state.get("ready"):
        return {"status": "waiting", "rows": [], "index2_records": []}

    if state.get("status") == "no_records":
        return {"status": "no_records", "rows": [], "index2_records": []}

    headers = state.get("headers") or []
    raw_rows = state.get("rows") or []
    structured_rows = [
        _row_to_structured(headers, r.get("cells") or [], r.get("index_action") or "")
        for r in raw_rows
    ]

    # Prioritize rows matching target doc_no, plot, flat, or party before opening Index-II popups
    target_doc = (params.get("doc_no") or "").strip().lower()
    target_doc_serial_m = re.search(r"(?:^|[-/\s])(\d{1,6})\s*[-/]\s*(20\d{2})\b", target_doc)
    target_doc_serial = target_doc_serial_m.group(1) if target_doc_serial_m else ""
    target_plot = re.sub(r"[^a-z0-9]", "", (params.get("plot_no") or "").lower())
    target_flat = re.sub(r"[^a-z0-9]", "", (params.get("flat_no") or "").lower())
    target_party = re.sub(r"^(?:mr|mrs|ms|shri|smt)\.?\s*", "", (params.get("party_name") or "").lower()).strip()

    def _row_priority(row: Dict[str, Any]) -> int:
        blob = " ".join([
            row.get("doc_no", ""),
            row.get("doc_type", ""),
            row.get("property_description", ""),
            " ".join(row.get("parties") or []),
        ]).lower()
        blob_alnum = re.sub(r"[^a-z0-9]", "", blob)
        score = 0
        if target_doc and target_doc != "not detected" and (target_doc in blob or (target_doc_serial and target_doc_serial == (row.get("doc_no") or "").strip())):
            score += 100
        if target_flat and target_flat != "notdetected" and target_flat in blob_alnum:
            score += 75
        if target_plot and target_plot != "notdetected" and (target_plot in blob_alnum or (params.get("plot_no") or "").lower() in blob):
            score += 40
        if target_party:
            toks = [t for t in target_party.split() if len(t) >= 4]
            if any(tok in blob for tok in toks) or re.sub(r"[^a-z0-9]", "", target_party) in blob_alnum:
                score += 60
        if any(k in blob for k in ("notice of intimation", "mortgage", "loan", "charge", "noi")):
            score += 35
        return score

    ranked_indices = sorted(
        range(len(structured_rows)),
        key=lambda i: _row_priority(structured_rows[i]),
        reverse=True,
    )

    index2_records: List[Dict[str, Any]] = []
    index2_screenshots: List[str] = []
    downloaded_docs: List[Dict[str, Any]] = []
    dl_targets = list(download_dirs or [])
    if dl_targets:
        from core.client_downloads import archive_portal_page_artifacts
    else:
        archive_portal_page_artifacts = None

    for pos in ranked_indices[:max_index2]:
        if len(structured_rows) > 1 and _row_priority(structured_rows[pos]) == 0 and pos != ranked_indices[0]:
            continue
        r_meta = raw_rows[pos]
        action = r_meta.get("index_action") or ""
        m_click = re.search(r"NewWindowCall\(['\"]?([^'\")]+)['\"]?\)", action, re.I)
        target_href = ""
        if m_click:
            val = m_click.group(1)
            base_root = page.url.rsplit("/", 1)[0]
            target_href = f"{base_root}/HtmlReport.aspx?IndexClick={val}"
        elif "htmlreport.aspx" in action.lower():
            base_root = page.url.rsplit("/", 1)[0]
            target_href = action if action.startswith("http") else f"{base_root}/{action.lstrip('/')}"

        if target_href:
            idx_page = None
            try:
                idx_page = context.new_page()
                idx_page.goto(target_href, wait_until="domcontentloaded", timeout=15000)
                body_text = idx_page.inner_text("body")
                if body_text and len(body_text.strip()) > 30:
                    parsed_idx = parse_index2_text(body_text)
                    if not parsed_idx.get("doc_no") and structured_rows[pos].get("doc_no"):
                        parsed_idx["doc_no"] = structured_rows[pos]["doc_no"]
                    parsed_idx["source_url"] = idx_page.url
                    idx_stem = f"IGR_Index2_{parsed_idx.get('doc_no') or pos + 1}"
                    shot_p = _save_igr_screenshot(idx_page, screenshot_dir, idx_stem)
                    if shot_p:
                        index2_screenshots.append(shot_p)
                        parsed_idx["screenshot_path"] = shot_p
                    if archive_portal_page_artifacts is not None:
                        archive_portal_page_artifacts(
                            idx_page, dl_targets, downloaded_docs,
                            stem=idx_stem,
                            label=f"IGR Index-II ({parsed_idx.get('doc_no') or pos + 1})",
                            portal="IGR FreeSearch Index-II",
                            source_url=idx_page.url,
                            screenshot_path=shot_p,
                            body_text=body_text,
                        )
                    index2_records.append(parsed_idx)
            except Exception:
                pass
            finally:
                if idx_page is not None:
                    try:
                        idx_page.close()
                    except Exception:
                        pass
            continue

        # Support live ASP.NET GridView postback: javascript:__doPostBack('RegistrationGrid','indexII$0') or named submit button
        m_post = re.search(r"indexII\$\d+", action, re.I)
        m_ctrl = re.search(r"ctrlname:([^\s|]+)", action)
        if m_post or m_ctrl:
            if m_post:
                tok = m_post.group(0)
                idx_btn = page.locator(
                    f"a[href*='{tok}'], a[onclick*='{tok}'], input[onclick*='{tok}'], button[onclick*='{tok}']"
                ).first
            else:
                cname = m_ctrl.group(1)
                idx_btn = page.locator(f"input[name='{cname}'], button[name='{cname}'], a[name='{cname}']").first
            if idx_btn.count() > 0:
                pop_page = None
                orig_url = page.url
                before_count = len(context.pages)
                try:
                    try:
                        with context.expect_page(timeout=4500) as pop_info:
                            idx_btn.click(timeout=5000)
                        pop_page = pop_info.value
                    except Exception:
                        if len(context.pages) > before_count:
                            pop_page = context.pages[-1]

                    if pop_page is not None and pop_page != page:
                        try:
                            pop_page.wait_for_load_state("domcontentloaded", timeout=10000)
                        except Exception:
                            pass
                        body_text = pop_page.inner_text("body")
                        if not body_text or len(body_text.strip()) <= 30:
                            pop_page.wait_for_timeout(400)
                            body_text = pop_page.inner_text("body")
                        if body_text and len(body_text.strip()) > 30:
                            parsed_idx = parse_index2_text(body_text)
                            if not parsed_idx.get("doc_no") and structured_rows[pos].get("doc_no"):
                                parsed_idx["doc_no"] = structured_rows[pos]["doc_no"]
                            parsed_idx["source_url"] = pop_page.url
                            idx_stem = f"IGR_Index2_{parsed_idx.get('doc_no') or pos + 1}"
                            shot_p = _save_igr_screenshot(pop_page, screenshot_dir, idx_stem)
                            if shot_p:
                                index2_screenshots.append(shot_p)
                                parsed_idx["screenshot_path"] = shot_p
                            if archive_portal_page_artifacts is not None:
                                archive_portal_page_artifacts(
                                    pop_page, dl_targets, downloaded_docs,
                                    stem=idx_stem,
                                    label=f"IGR Index-II ({parsed_idx.get('doc_no') or pos + 1})",
                                    portal="IGR FreeSearch Index-II",
                                    source_url=pop_page.url,
                                    screenshot_path=shot_p,
                                    body_text=body_text,
                                )
                            index2_records.append(parsed_idx)
                    else:
                        # Same-page navigation / postback preview
                        page.wait_for_timeout(1200)
                        body_text = page.inner_text("body")
                        is_idx_view = (
                            "htmlreport" in page.url.lower()
                            or "सूची क्र" in body_text
                            or "दस्ताचा प्रकार" in body_text
                            or "nature of document" in body_text.lower()
                        )
                        if is_idx_view and len(body_text.strip()) > 30:
                            parsed_idx = parse_index2_text(body_text)
                            if not parsed_idx.get("doc_no") and structured_rows[pos].get("doc_no"):
                                parsed_idx["doc_no"] = structured_rows[pos]["doc_no"]
                            parsed_idx["source_url"] = page.url
                            idx_stem = f"IGR_Index2_{parsed_idx.get('doc_no') or pos + 1}"
                            shot_p = _save_igr_screenshot(page, screenshot_dir, idx_stem)
                            if shot_p:
                                index2_screenshots.append(shot_p)
                                parsed_idx["screenshot_path"] = shot_p
                            if archive_portal_page_artifacts is not None:
                                archive_portal_page_artifacts(
                                    page, dl_targets, downloaded_docs,
                                    stem=idx_stem,
                                    label=f"IGR Index-II ({parsed_idx.get('doc_no') or pos + 1})",
                                    portal="IGR FreeSearch Index-II",
                                    source_url=page.url,
                                    screenshot_path=shot_p,
                                    body_text=body_text,
                                )
                            index2_records.append(parsed_idx)
                            if page.url != orig_url:
                                page.go_back(wait_until="domcontentloaded", timeout=10000)
                except Exception:
                    pass
                finally:
                    if pop_page is not None and pop_page != page:
                        try:
                            pop_page.close()
                        except Exception:
                            pass

    return {
        "status": "rows_found",
        "headers": headers,
        "rows": structured_rows,
        "index2_records": index2_records,
        "index2_screenshots": index2_screenshots,
        "downloaded_files": downloaded_docs,
    }


def cross_check_igr_results(params: Dict[str, Any], extracted: Dict[str, Any]) -> Dict[str, Any]:
    """
    Cross-verify scraped IGR rows & Index-II records against the parsed Property PDF details
    and detect discrepancies, NOI/Mortgage charges, or clean title matches.
    """
    status_kind = extracted.get("status")
    rows = extracted.get("rows") or []
    index2_list = extracted.get("index2_records") or []

    exp_doc = (params.get("doc_no") or "").strip()
    exp_plot = (params.get("plot_no") or "").strip()
    exp_flat = (params.get("flat_no") or "").strip()
    exp_party = (params.get("party_name") or "").strip()
    exp_vendors = (params.get("vendors") or "").strip()

    if status_kind == "no_records" or not rows:
        return {
            "verdict": "WARNING",
            "doc_matched": False,
            "party_matched": False,
            "property_matched": False,
            "noi_alerts": [],
            "actionable_count": 0,
            "total_rows": 0,
            "checks": [
                {"item": "IGR Records Found", "ok": False, "note": f"Portal returned No Records for Doc '{exp_doc}' / Plot '{exp_plot}'."}
            ],
            "summary": f"Live IGR FreeSearch returned 0 records for current search query (Doc: {exp_doc or 'N/A'}, Plot: {exp_plot or 'N/A'}). Verify SRO/Year or search Plot in Urban/Rest-of-Maharashtra tab.",
        }

    # Run Smart Noise Filter over extracted rows
    target_parties = [x.strip() for x in re.split(r"\s*[&,/]\s*", f"{exp_party} & {exp_vendors}") if len(x.strip()) >= 3]
    igr_filter = IGRSmartFilter(
        target_flat=exp_flat or "",
        target_floor="",
        target_building=params.get("society_name") or "",
        target_plot=exp_plot or "",
        target_sector=params.get("sector_no") or "",
        target_parties=target_parties,
    )
    filtered = igr_filter.filter_and_rank(rows)

    all_blobs = []
    for r in rows:
        all_blobs.append(" ".join([
            r.get("doc_no", ""), r.get("doc_type", ""), r.get("reg_date", ""),
            r.get("sro", ""), r.get("property_description", ""), " ".join(r.get("parties") or [])
        ]))
    for idx in index2_list:
        all_blobs.append(" ".join([
            idx.get("doc_no", ""), idx.get("doc_type", ""), idx.get("seller", ""),
            idx.get("buyer", ""), idx.get("property_desc", ""), idx.get("raw_excerpt", "")
        ]))
    combined_low = " | ".join(all_blobs).lower()
    combined_alnum = re.sub(r"[^a-z0-9]", "", combined_low)
    search_mode = (params.get("search_mode") or params.get("portal_kind") or "").strip().lower()
    is_property_search = search_mode in ("igr_property", "property")

    doc_matched = bool(exp_doc and exp_doc != "Not Detected" and (
        exp_doc.lower() in combined_low
        or (re.search(r"-(\d{2,6})-(20\d{2})", exp_doc) and re.search(r"-(\d{2,6})-(20\d{2})", exp_doc).group(1) in combined_low)
    ))

    clean_party = re.sub(r"^(?:mr|mrs|ms|shri|smt)\.?\s*", "", exp_party, flags=re.I).strip()
    party_tokens = [t.lower() for t in re.findall(r"[A-Za-z]{4,}", clean_party)]
    party_compact = re.sub(r"[^a-z0-9]", "", clean_party.lower())
    party_matched = bool(
        (party_tokens and any(tok in combined_low or tok in combined_alnum for tok in party_tokens))
        or (party_compact and len(party_compact) >= 6 and party_compact in combined_alnum)
    )

    plot_tokens = [t.lower() for t in re.findall(r"[A-Za-z0-9\-]+", exp_plot) if t and t.lower() not in {"not", "detected"}]
    flat_tokens = [t.lower() for t in re.findall(r"[A-Za-z0-9\-]+", exp_flat) if t and t.lower() not in {"not", "detected"}]
    flat_alnum = re.sub(r"[^a-z0-9]", "", exp_flat.lower())
    plot_alnum = re.sub(r"[^a-z0-9]", "", exp_plot.lower())
    property_matched = bool(
        (plot_tokens and any(pt in combined_low for pt in plot_tokens))
        or (flat_tokens and any(ft in combined_low for ft in flat_tokens))
        or (flat_alnum and flat_alnum not in {"notdetected", "na"} and flat_alnum in combined_alnum)
        or (plot_alnum and plot_alnum not in {"notdetected", "na"} and plot_alnum in combined_alnum)
    )

    noi_alerts: List[str] = []
    for r in rows:
        txt_r = f"{r.get('doc_type', '')} {r.get('property_description', '')}".lower()
        if any(k in txt_r for k in ("notice of intimation", "mortgage", "hypothecation", "equitable charge", "lis pendens")):
            noi_alerts.append(f"{r.get('doc_no')} ({r.get('doc_type')} on {r.get('reg_date') or 'N/A'})")

    checks = [
        {
            "item": "Document No. Match" if not is_property_search else "Plot / NOI Search Coverage",
            "ok": True if (is_property_search and (property_matched or party_matched)) else doc_matched,
            "note": (
                f"Doc {exp_doc} confirmed on IGR." if doc_matched
                else (f"Property/Plot search scanned {len(rows)} registered record(s)." if is_property_search
                      else f"Doc {exp_doc or 'N/A'} not matched verbatim across {len(rows)} row(s).")
            ),
        },
        {
            "item": "Party Name Match",
            "ok": party_matched,
            "note": f"Purchaser '{exp_party}' matched in IGR parties." if party_matched else f"Purchaser '{exp_party or 'N/A'}' not seen in scraped text.",
        },
        {
            "item": "Property / Plot Match",
            "ok": property_matched,
            "note": f"Plot/Unit matched ({exp_plot or exp_flat})." if property_matched else "Plot/Flat reference needs visual confirmation.",
        },
        {
            "item": "Mortgage / NOI / Charge Check",
            "ok": len(noi_alerts) == 0,
            "note": "No adverse Bank NOI / Mortgage row flagged." if not noi_alerts else f"Flagged {len(noi_alerts)} charge/NOI record(s): {'; '.join(noi_alerts[:3])}",
        },
    ]

    # Consideration check when both PDF and Index-II report values exist
    exp_cons = float(params.get("consideration_amount") or 0.0)
    idx_cons = next((i.get("consideration", 0.0) for i in index2_list if i.get("consideration", 0.0) > 0), 0.0)
    cons_mismatch = False
    if exp_cons > 0 and idx_cons > 0:
        diff = abs(exp_cons - idx_cons)
        cons_ok = diff <= max(5000.0, exp_cons * 0.02)
        if not cons_ok:
            cons_mismatch = True
        checks.append({
            "item": "Index-II Consideration Match",
            "ok": cons_ok,
            "note": f"Index-II Rs. {idx_cons:,.0f} vs PDF Rs. {exp_cons:,.0f}" + (" (Matched)" if cons_ok else f" (Mismatch Rs. {diff:,.0f})"),
        })

    if noi_alerts or filtered.get("high_alert_count", 0) > 0:
        verdict = "DISCREPANCY"
    elif (not is_property_search and exp_doc and exp_doc != "Not Detected" and not doc_matched and len(rows) > 0 and not property_matched and not party_matched):
        verdict = "DISCREPANCY"
    elif (
        (doc_matched and (party_matched or property_matched or (index2_list and not cons_mismatch)))
        or (is_property_search and (party_matched or property_matched or filtered.get("relevant_count", 0) > 0 or len(rows) == 0))
    ):
        verdict = "VERIFIED"
    elif doc_matched or property_matched:
        verdict = "WARNING"
    else:
        verdict = "WARNING"

    idx_summary = ""
    if index2_list:
        i0 = index2_list[0]
        parts = []
        if i0.get("doc_type"):
            parts.append(i0["doc_type"])
        if i0.get("consideration"):
            parts.append(f"Consideration Rs. {i0['consideration']:,.0f}")
        if i0.get("stamp_duty"):
            parts.append(f"Stamp Duty Rs. {i0['stamp_duty']:,.0f}")
        if i0.get("buyer"):
            parts.append(f"Buyer: {i0['buyer'][:60]}")
        if parts:
            idx_summary = " | Index-II: " + ", ".join(parts)

    summary = (
        f"Live IGR FreeSearch extracted {len(rows)} row(s) ({filtered.get('relevant_count', len(rows))} actionable) "
        f"and {len(index2_list)} Index-II report(s). "
        f"Doc Match: {'YES' if doc_matched else 'NO'} | Party Match: {'YES' if party_matched else 'NO'} | "
        f"NOI/Mortgage Alerts: {len(noi_alerts)}"
        + (f" ({'; '.join(noi_alerts[:2])})" if noi_alerts else " (Nil)")
        + idx_summary
    )

    return {
        "verdict": verdict,
        "doc_matched": doc_matched,
        "party_matched": party_matched,
        "property_matched": property_matched,
        "noi_alerts": noi_alerts,
        "actionable_count": filtered.get("relevant_count", len(rows)),
        "total_rows": len(rows),
        "relevant_rows": filtered.get("relevant_records", [])[:10],
        "checks": checks,
        "summary": summary,
    }


def write_igr_audit_log(
    doc_key: str,
    extracted: Dict[str, Any],
    comparison: Dict[str, Any],
    log_dir: str,
) -> Dict[str, str]:
    """Persist RBSK-style CSV & JSON audit logs under `output/igr_logs/`."""
    os.makedirs(log_dir, exist_ok=True)
    slug = re.sub(r"[^A-Za-z0-9_\-]+", "_", doc_key or "ACTIVE_CASE").strip("_") or "ACTIVE_CASE"
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    csv_path = os.path.join(log_dir, f"igr_{slug}_{ts}.csv")
    json_path = os.path.join(log_dir, f"igr_{slug}_{ts}.json")

    rows = extracted.get("rows") or []
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["Year", "Doc No", "Doc Type", "Reg Date", "SRO", "Parties", "Property Description"])
        for r in rows:
            writer.writerow([
                r.get("year") or "",
                r.get("doc_no") or "",
                r.get("doc_type") or "",
                r.get("reg_date") or "",
                r.get("sro") or "",
                " | ".join(r.get("parties") or []),
                r.get("property_description") or "",
            ])

    with open(json_path, "w", encoding="utf-8") as jf:
        json.dump(
            {
                "doc_key": doc_key,
                "captured_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "comparison": comparison,
                "index2_records": extracted.get("index2_records") or [],
                "rows": rows,
            },
            jf,
            indent=2,
            ensure_ascii=False,
        )

    return {"csv_path": csv_path, "json_path": json_path}
