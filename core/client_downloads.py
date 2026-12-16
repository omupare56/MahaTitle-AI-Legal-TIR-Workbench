"""
Per-client `downloaded_data` manager for MahaTitle AI:
- Stores every portal download, Index-II HTML/PDF, GRAS Challan printout, MahaRERA Form C/F PDF,
  PMC CC/OC PDF, eCourts / Bhulekh / Bombay HC / CIDCO NIAMS archive, and proof PNG inside the
  active case folder (`output/cases/<Case>/downloaded_data/`) AND inside any matching sorted
  customer folder (`customer_documents/<ClientFolder>/downloaded_data/`).
"""

import html as html_lib
import json
import os
import re
import shutil
import tempfile
import time
from typing import Any, Callable, Dict, List, Optional

import pymupdf

from core.app_paths import get_data_dir

_BASE_DIR = get_data_dir()
_ALLOWED_DL_EXTS = (".pdf", ".html", ".htm", ".png", ".jpg", ".jpeg", ".csv", ".json", ".txt", ".docx", ".xlsx")


def _safe_filename(raw_name: str, default: str = "downloaded_doc.bin") -> str:
    clean = os.path.basename((raw_name or "").strip())
    clean = re.sub(r"[^A-Za-z0-9._\-]+", "_", clean).strip("._")
    return clean or default


def _is_temp_path(path_str: Optional[str]) -> bool:
    if not path_str:
        return False
    try:
        real_p = os.path.realpath(path_str).lower()
        tmp_p = os.path.realpath(tempfile.gettempdir()).lower()
        return real_p.startswith(tmp_p + os.sep) or real_p == tmp_p
    except Exception:
        return False


def find_matching_customer_dir(
    customer_docs_dir: str,
    data: Any = None,
    source_paths: Optional[List[str]] = None,
) -> Optional[str]:
    """Resolve the matching folder under `customer_documents/` for a customer dossier or case."""
    if not customer_docs_dir or not os.path.isdir(customer_docs_dir):
        return None
    docs_real = os.path.realpath(customer_docs_dir)

    # 1. Explicit source path already inside customer_documents/ (or customer_documents/_INBOX/<Case>/)
    for sp in (source_paths or []):
        if not sp:
            continue
        sp_real = os.path.realpath(sp)
        if not sp_real.startswith(docs_real + os.sep):
            continue
        rel = os.path.relpath(sp_real, docs_real)
        parts = [p for p in rel.split(os.sep) if p]
        if not parts:
            continue
        if parts[0].lower() == "_inbox" and len(parts) >= 2:
            cand = os.path.join(docs_real, "_inbox", parts[1]) if os.path.isdir(os.path.join(docs_real, "_inbox", parts[1])) else os.path.join(docs_real, parts[0], parts[1])
            if os.path.isdir(cand):
                return cand
        elif os.path.isdir(os.path.join(docs_real, parts[0])):
            return os.path.join(docs_real, parts[0])

    # 2. Match against sorted customer_documents/<ClientFolder> by purchaser name tokens or doc_no
    if data is None:
        return None
    name_tokens: List[str] = []
    for p in (getattr(data, "purchasers", None) or []):
        nm = re.sub(r"\b(?:mr|mrs|ms|shri|smt|dr|and|or)\b\.?", " ", getattr(p, "name", "") or "", flags=re.I)
        for tok in re.findall(r"[A-Za-z]{3,}", nm):
            tl = tok.lower()
            if tl not in name_tokens:
                name_tokens.append(tl)

    doc_no = (getattr(getattr(data, "registration", None), "document_no", "") or "").strip()
    ser_m = re.search(r"[-/](\d{3,6})[-/](\d{4})", doc_no)
    doc_serial = ser_m.group(1) if ser_m else ""
    doc_year = ser_m.group(2) if ser_m else ""

    best_dir = None
    best_score = 0
    for entry in sorted(os.listdir(docs_real)):
        if entry.startswith(".") or entry.lower() == "_inbox":
            continue
        cpath = os.path.join(docs_real, entry)
        if not os.path.isdir(cpath):
            continue
        low_e = entry.lower()
        name_hits = sum(1 for tok in name_tokens if tok in low_e)
        score = name_hits * 10
        if doc_serial and doc_year:
            for subf in os.listdir(cpath):
                if doc_serial in subf and doc_year in subf:
                    score += 25
                    break
        if score > best_score and (name_hits >= 2 or score >= 25):
            best_score = score
            best_dir = cpath
    return best_dir


def resolve_client_download_dirs(
    base_dir: Optional[str] = None,
    case_dir: Optional[str] = None,
    client_dir: Optional[str] = None,
    data: Any = None,
    source_paths: Optional[List[str]] = None,
) -> List[str]:
    """Build and ensure `downloaded_data/` subdirectories for the active search folder and client folder."""
    bdir = base_dir or _BASE_DIR
    roots: List[str] = []
    if case_dir:
        roots.append(os.path.realpath(case_dir))

    # Avoid writing into the repo's real customer_documents/ during isolated temp-dir tests unless explicitly provided
    cust_root = os.path.join(bdir, "customer_documents")
    matched_client = client_dir
    if not matched_client and not _is_temp_path(case_dir):
        matched_client = find_matching_customer_dir(cust_root, data=data, source_paths=source_paths)
    if matched_client and os.path.isdir(matched_client):
        c_real = os.path.realpath(matched_client)
        if c_real not in roots:
            roots.append(c_real)

    dl_dirs: List[str] = []
    for root in roots:
        dl_dir = os.path.join(root, "downloaded_data")
        try:
            os.makedirs(dl_dir, exist_ok=True)
            if dl_dir not in dl_dirs:
                dl_dirs.append(dl_dir)
        except Exception:
            pass
    return dl_dirs


def _update_manifest_in_dir(dl_dir: str, entry: Dict[str, Any]) -> None:
    manifest_p = os.path.join(dl_dir, "manifest.json")
    items: List[Dict[str, Any]] = []
    if os.path.isfile(manifest_p):
        try:
            with open(manifest_p, "r", encoding="utf-8") as mf:
                loaded = json.load(mf)
            if isinstance(loaded, list):
                items = [x for x in loaded if isinstance(x, dict) and x.get("name") != entry.get("name")]
        except Exception:
            items = []
    items.append({
        "name": entry.get("name") or "",
        "label": entry.get("label") or entry.get("name") or "",
        "portal": entry.get("portal") or "",
        "ext": entry.get("ext") or "",
        "size_kb": entry.get("size_kb") or 0.0,
        "source_url": entry.get("source_url") or "",
        "downloaded_at": entry.get("downloaded_at") or "",
        "path": os.path.join(dl_dir, entry.get("name") or ""),
    })
    try:
        with open(manifest_p, "w", encoding="utf-8") as mf:
            json.dump(items, mf, indent=2, ensure_ascii=False)
    except Exception:
        pass


def write_downloaded_artifact(
    dl_dirs: List[str],
    filename: str,
    *,
    content_bytes: Optional[bytes] = None,
    content_text: Optional[str] = None,
    src_path: Optional[str] = None,
    label: str = "",
    portal: str = "",
    source_url: str = "",
    manifest_list: Optional[List[Dict[str, Any]]] = None,
) -> Optional[Dict[str, Any]]:
    """Persist one downloaded file/snapshot into every `downloaded_data/` target and update manifests."""
    if not dl_dirs:
        return None
    safe_name = _safe_filename(filename)
    if content_bytes is None and content_text is not None:
        content_bytes = content_text.encode("utf-8")
    if content_bytes is None and (not src_path or not os.path.isfile(src_path)):
        return None

    saved_paths: List[str] = []
    size_bytes = 0
    for dl_dir in dl_dirs:
        try:
            os.makedirs(dl_dir, exist_ok=True)
            dst = os.path.join(dl_dir, safe_name)
            if src_path and os.path.isfile(src_path):
                if os.path.realpath(src_path) != os.path.realpath(dst):
                    shutil.copy2(src_path, dst)
                size_bytes = os.path.getsize(dst)
            elif content_bytes is not None:
                with open(dst, "wb") as f:
                    f.write(content_bytes)
                size_bytes = len(content_bytes)
            saved_paths.append(dst)
        except Exception:
            continue

    if not saved_paths:
        return None

    ext = os.path.splitext(safe_name)[1].lstrip(".").upper() or "FILE"
    record: Dict[str, Any] = {
        "name": safe_name,
        "label": label or safe_name,
        "portal": portal or "Portal Search",
        "ext": ext,
        "size_kb": round(size_bytes / 1024.0, 1),
        "source_url": source_url or "",
        "downloaded_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "path": saved_paths[0],
        "all_paths": saved_paths,
    }
    for dl_dir in dl_dirs:
        _update_manifest_in_dir(dl_dir, record)

    if manifest_list is not None:
        manifest_list[:] = [x for x in manifest_list if x.get("name") != safe_name]
        manifest_list.append(record)
    return record


def save_archival_pdf(
    output_pdf_path: str,
    title: str,
    source_url: str = "",
    screenshot_path: Optional[str] = None,
    body_text: str = "",
    extra_lines: Optional[List[str]] = None,
) -> bool:
    """Create a multi-page searchable archival PDF (extracted text summary + full proof PNG)."""
    try:
        doc = pymupdf.open()
        rect = pymupdf.Rect(36, 36, 559, 806)
        page1 = doc.new_page(width=595, height=842)
        esc = html_lib.escape
        summary_html = "".join(f"<li>{esc(ln)}</li>" for ln in (extra_lines or []) if str(ln or "").strip())
        clean_body = re.sub(r"\n{3,}", "\n\n", (body_text or "").strip())[:7500]
        html_doc = (
            "<div style='font-family:sans-serif;font-size:10pt;color:#111827;line-height:1.4;'>"
            f"<h2 style='margin:0 0 4px 0;color:#1E1B4B;font-size:13pt;'>{esc(title)}</h2>"
            f"<div style='font-size:8.5pt;color:#475569;margin-bottom:8px;'>Captured: {esc(time.strftime('%d/%m/%Y %H:%M:%S'))}"
            + (f"<br/>URL: {esc(source_url)}" if source_url else "")
            + "</div>"
            + (f"<ul style='margin:0 0 8px 14px;padding:0;font-size:9.5pt;'>{summary_html}</ul>" if summary_html else "")
            + (
                "<div style='border-top:1px solid #CBD5E1;padding-top:6px;white-space:pre-wrap;font-size:8.5pt;'>"
                + esc(clean_body).replace("\n", "<br/>")
                + "</div>"
                if clean_body
                else ""
            )
            + "</div>"
        )
        try:
            page1.insert_htmlbox(rect, html_doc)
        except Exception:
            fallback_txt = "\n".join(
                [title, f"URL: {source_url}" if source_url else "", f"Captured: {time.strftime('%d/%m/%Y %H:%M:%S')}"]
                + list(extra_lines or [])
                + ["---", clean_body[:3500]]
            )
            page1.insert_textbox(rect, fallback_txt, fontsize=9)

        if screenshot_path and os.path.isfile(screenshot_path):
            img_page = doc.new_page(width=842, height=595)
            img_rect = pymupdf.Rect(24, 24, 818, 571)
            img_page.insert_image(img_rect, filename=screenshot_path, keep_proportion=True)

        os.makedirs(os.path.dirname(output_pdf_path), exist_ok=True)
        doc.save(output_pdf_path, garbage=3, deflate=True)
        doc.close()
        return True
    except Exception:
        return False


def archive_portal_page_artifacts(
    page,
    dl_dirs: List[str],
    downloaded_records: List[Dict[str, Any]],
    stem: str,
    label: str,
    portal: str,
    source_url: str = "",
    screenshot_path: Optional[str] = None,
    body_text: str = "",
    raw_html: Optional[str] = None,
    extra_lines: Optional[List[str]] = None,
) -> List[Dict[str, Any]]:
    """Save standalone HTML, searchable archival PDF, and proof PNG of a portal search page into `downloaded_data/`."""
    if not dl_dirs:
        return []
    safe_stem = _safe_filename(stem, default="portal_record").rsplit(".", 1)[0]
    cur_url = source_url
    html_src = raw_html
    txt_src = body_text

    if page is not None:
        try:
            if not cur_url:
                cur_url = page.url or ""
        except Exception:
            pass
        if html_src is None:
            try:
                html_src = page.content()
            except Exception:
                html_src = ""
        if not txt_src:
            try:
                txt_src = page.inner_text("body")
            except Exception:
                txt_src = ""

    saved: List[Dict[str, Any]] = []
    if html_src and len(html_src.strip()) > 30:
        if cur_url and cur_url.startswith(("http://", "https://")) and "<base " not in html_src.lower():
            base_tag = f'<base href="{html_lib.escape(cur_url)}">'
            if re.search(r"<head\b[^>]*>", html_src, re.I):
                html_src = re.sub(r"(<head\b[^>]*>)", rf"\1\n{base_tag}", html_src, count=1, flags=re.I)
            else:
                html_src = base_tag + "\n" + html_src
        rec_html = write_downloaded_artifact(
            dl_dirs,
            f"{safe_stem}.html",
            content_text=html_src,
            label=f"{label} (HTML Page)",
            portal=portal,
            source_url=cur_url,
            manifest_list=downloaded_records,
        )
        if rec_html:
            saved.append(rec_html)

    # Save archival PDF
    with tempfile.TemporaryDirectory() as tmpd:
        tmp_pdf = os.path.join(tmpd, f"{safe_stem}.pdf")
        if save_archival_pdf(tmp_pdf, label, source_url=cur_url, screenshot_path=screenshot_path, body_text=txt_src, extra_lines=extra_lines):
            rec_pdf = write_downloaded_artifact(
                dl_dirs,
                f"{safe_stem}.pdf",
                src_path=tmp_pdf,
                label=f"{label} (PDF Document)",
                portal=portal,
                source_url=cur_url,
                manifest_list=downloaded_records,
            )
            if rec_pdf:
                saved.append(rec_pdf)

    if screenshot_path and os.path.isfile(screenshot_path):
        ext_img = os.path.splitext(screenshot_path)[1].lower() or ".png"
        rec_img = write_downloaded_artifact(
            dl_dirs,
            f"{safe_stem}{ext_img}",
            src_path=screenshot_path,
            label=f"{label} (Proof Screenshot)",
            portal=portal,
            source_url=cur_url,
            manifest_list=downloaded_records,
        )
        if rec_img:
            saved.append(rec_img)
    return saved


def attach_playwright_download_listener(
    ctx_or_page,
    dl_dirs: List[str],
    downloaded_records: List[Dict[str, Any]],
    portal_label: str = "Portal Download",
    on_saved: Optional[Callable[[Dict[str, Any]], None]] = None,
) -> None:
    """Persist any browser download event (PDFs, printouts, challans, 7/12s) automatically into `downloaded_data/`."""
    if ctx_or_page is None or not dl_dirs:
        return
    if getattr(ctx_or_page, "_maha_dl_attached", False):
        return
    setattr(ctx_or_page, "_maha_dl_attached", True)

    def _on_download(dl_obj) -> None:
        try:
            sug = _safe_filename(getattr(dl_obj, "suggested_filename", "") or f"download_{int(time.time())}.pdf")
            src_u = getattr(dl_obj, "url", "") or ""
            with tempfile.TemporaryDirectory() as tmpd:
                tmp_dst = os.path.join(tmpd, sug)
                dl_obj.save_as(tmp_dst)
                if os.path.isfile(tmp_dst) and os.path.getsize(tmp_dst) > 0:
                    rec = write_downloaded_artifact(
                        dl_dirs,
                        sug,
                        src_path=tmp_dst,
                        label=f"Downloaded File: {sug}",
                        portal=portal_label,
                        source_url=src_u,
                        manifest_list=downloaded_records,
                    )
                    if rec and on_saved:
                        try:
                            on_saved(rec)
                        except Exception:
                            pass
        except Exception:
            pass

    def _on_page(pg) -> None:
        try:
            if not getattr(pg, "_maha_dl_attached", False):
                setattr(pg, "_maha_dl_attached", True)
                pg.on("download", _on_download)
        except Exception:
            pass

    try:
        # Both BrowserContext (`page` event -> attach on every new tab) and Page (`download` event) are supported cleanly
        if hasattr(ctx_or_page, "pages"):
            for existing_p in ctx_or_page.pages:
                _on_page(existing_p)
            ctx_or_page.on("page", _on_page)
        else:
            ctx_or_page.on("download", _on_download)
    except Exception:
        pass


def export_maharera_pdfs_to_downloaded_data(
    rera_no: str,
    rera_proj_id: Optional[str],
    dl_dirs: List[str],
    downloaded_records: List[Dict[str, Any]],
) -> List[Dict[str, Any]]:
    """Download official MahaRERA search result HTML and Form C / Form F PDFs into `downloaded_data/`."""
    import base64
    import requests
    from core.verifier import USER_AGENT

    saved: List[Dict[str, Any]] = []
    if not dl_dirs or not rera_no or rera_no in ("N/A", "Not Detected"):
        return saved

    search_url = f"https://www.maharera.maharashtra.gov.in/projects-search-result?project_name={rera_no}"
    s = requests.Session()
    s.headers.update({"User-Agent": USER_AGENT})
    try:
        r_html = s.get(search_url, timeout=14)
        if r_html.status_code == 200 and r_html.text:
            rec_h = write_downloaded_artifact(
                dl_dirs,
                f"MahaRERA_{rera_no}_Search.html",
                content_text=r_html.text,
                label=f"MahaRERA Search Page ({rera_no})",
                portal="MahaRERA Public Portal",
                source_url=search_url,
                manifest_list=downloaded_records,
            )
            if rec_h:
                saved.append(rec_h)
            if not rera_proj_id:
                m_q = re.search(r'data-qstr=["\'](\d+)["\']', r_html.text)
                if m_q:
                    rera_proj_id = m_q.group(1)
    except Exception:
        pass

    if rera_proj_id:
        for doc_type, lbl in (("DocProjectCert", "Form_C_Certificate"), ("DocProjectExtCert", "Form_F_Extension")):
            fname = f"MahaRERA_{rera_no}_{lbl}.pdf"
            if any(os.path.isfile(os.path.join(d, fname)) for d in dl_dirs):
                continue
            try:
                resp = s.get(
                    "https://www.maharera.maharashtra.gov.in/project-document",
                    params={"id": str(rera_proj_id), "type": doc_type},
                    headers={"X-Requested-With": "XMLHttpRequest", "Referer": search_url},
                    timeout=14,
                )
                b64_m = re.search(r"data:application/pdf;base64,([A-Za-z0-9+/=]+)", resp.text or "")
                if b64_m:
                    pdf_bytes = base64.b64decode(b64_m.group(1))
                    rec_c = write_downloaded_artifact(
                        dl_dirs,
                        fname,
                        content_bytes=pdf_bytes,
                        label=f"MahaRERA {lbl.replace('_', ' ')} ({rera_no})",
                        portal="MahaRERA Public Portal",
                        source_url=f"https://www.maharera.maharashtra.gov.in/project-document?id={rera_proj_id}&type={doc_type}",
                        manifest_list=downloaded_records,
                    )
                    if rec_c:
                        saved.append(rec_c)
            except Exception:
                pass
    return saved


def scan_downloaded_data_dir(dir_path: Optional[str]) -> List[Dict[str, Any]]:
    """Return deduplicated metadata of all files saved inside `<dir_path>/downloaded_data/` (or `dir_path` itself)."""
    if not dir_path:
        return []
    dl_dir = dir_path if os.path.basename(os.path.normpath(dir_path)) == "downloaded_data" else os.path.join(dir_path, "downloaded_data")
    if not os.path.isdir(dl_dir):
        return []

    manifest_map: Dict[str, Dict[str, Any]] = {}
    manifest_p = os.path.join(dl_dir, "manifest.json")
    if os.path.isfile(manifest_p):
        try:
            with open(manifest_p, "r", encoding="utf-8") as mf:
                loaded = json.load(mf)
            if isinstance(loaded, list):
                for item in loaded:
                    if isinstance(item, dict) and item.get("name"):
                        manifest_map[item["name"]] = item
        except Exception:
            pass

    out: List[Dict[str, Any]] = []
    for fname in sorted(os.listdir(dl_dir)):
        if fname.lower() == "manifest.json" or fname.startswith("~$"):
            continue
        fp = os.path.join(dl_dir, fname)
        if not os.path.isfile(fp):
            continue
        ext = os.path.splitext(fname)[1].lower()
        if ext not in _ALLOWED_DL_EXTS:
            continue
        meta = dict(manifest_map.get(fname) or {})
        meta["name"] = fname
        meta["ext"] = ext.lstrip(".").upper() or "FILE"
        meta["size_kb"] = round(os.path.getsize(fp) / 1024.0, 1)
        meta["path"] = fp
        meta.setdefault("label", fname)
        meta.setdefault("portal", "Downloaded Portal Data")
        meta.setdefault("source_url", "")
        meta.setdefault("downloaded_at", time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(os.stat(fp).st_mtime)))
        out.append(meta)
    return out
