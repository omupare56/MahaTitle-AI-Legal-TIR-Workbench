"""
Free Local OCR Helper using Windows Built-in WinRT OCR (Windows.Media.Ocr) on Windows,
and Tesseract OCR (with adaptive background normalization) on macOS/POSIX + PyMuPDF.
Requires zero paid API keys.
"""

import concurrent.futures
import hashlib
import os
import shutil
import subprocess
import tempfile
from typing import Callable, Dict, List, Optional
import pymupdf

_PS_OCR_SCRIPT = r"""
param([string]$FileListPath)
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
})[0]

function Await($WinRtTask, $ResultType) {
    $asTask = $asTaskGeneric.MakeGenericMethod($ResultType)
    $netTask = $asTask.Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    $netTask.Result
}

$lang = New-Object Windows.Globalization.Language("en-US")
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
if (-not $engine) {
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
}
if (-not $engine) {
    exit 2
}

$mrEngine = $null
try {
    $mrLang = New-Object Windows.Globalization.Language("mr-IN")
    if ([Windows.Media.Ocr.OcrEngine]::IsLanguageSupported($mrLang)) {
        $mrEngine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($mrLang)
    }
} catch {}

$paths = Get-Content -Path $FileListPath -Encoding UTF8
foreach ($entry in $paths) {
    if (-not $entry) { continue }
    $parts = $entry -split "\|", 2
    $pageNum = $parts[0]
    $imgPath = $parts[1]
    if (-not (Test-Path $imgPath)) { continue }
    try {
        $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($imgPath)) ([Windows.Storage.StorageFile])
        $stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
        $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
        $bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
        $result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
        $enTxt = $result.Text
        Write-Output "<<<PAGE:$pageNum>>>"
        Write-Output $enTxt
        if ($mrEngine) {
            $alphaCount = ([regex]::Matches($enTxt, '[A-Za-z]')).Count
            if ($alphaCount -lt 220) {
                try {
                    $mrRes = Await ($mrEngine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
                    if ($mrRes.Text -and $mrRes.Text -match '[\u0900-\u097F]') {
                        Write-Output "[MARATHI OCR]"
                        Write-Output $mrRes.Text
                    }
                } catch {}
            }
        }
        $stream.Dispose()
    } catch {
        Write-Output "<<<PAGE:$pageNum>>>"
    }
}
"""


def select_priority_page_indices(total_pages: int, max_ocr_pages: int = 38) -> List[int]:
    """Select key pages of a long legal PDF so OCR captures headers, receipts, opening clauses, schedules, RERA, & goshwara fast."""
    if total_pages <= max_ocr_pages:
        return list(range(total_pages))
    indices = set()
    # Front block: receipts, Index II, valuation, challan AND opening Agreement party/schedule pages
    front_count = 30 if max_ocr_pages >= 65 else (24 if max_ocr_pages >= 45 else 16)
    indices.update(range(min(front_count, total_pages)))
    # Middle blocks: schedules, MahaRERA, CC/OC, chain recitals
    mid1_start = max(front_count, int(total_pages * 0.36))
    indices.update(range(mid1_start, min(total_pages, mid1_start + 8)))
    mid2_start = max(front_count, int(total_pages * 0.58))
    indices.update(range(mid2_start, min(total_pages, mid2_start + 9)))
    if max_ocr_pages >= 65:
        mid3_start = max(front_count, int(total_pages * 0.78))
        indices.update(range(mid3_start, min(total_pages, mid3_start + 8)))
    # Last pages: signatures, declarations, Aadhaar/KYC, Goshwara Part 1 & 2
    tail_count = 8 if max_ocr_pages >= 65 else 6
    indices.update(range(max(0, total_pages - tail_count), total_pages))
    return sorted(indices)[:max_ocr_pages]


def _run_ps_ocr_manifest(script_path: str, manifest_path: str) -> Dict[int, str]:
    """Execute the WinRT OCR PowerShell script on a manifest and parse <<<PAGE:N>>> blocks."""
    results: Dict[int, str] = {}
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script_path, manifest_path],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=180,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    if proc.returncode != 0 or not proc.stdout:
        return results
    current_page = None
    buf: List[str] = []
    for line in proc.stdout.splitlines():
        if line.startswith("<<<PAGE:") and line.endswith(">>>"):
            if current_page is not None and buf:
                results[int(current_page)] = "\n".join(buf)
            current_page = line[8:-3]
            buf = []
        else:
            buf.append(line)
    if current_page is not None and buf:
        results[int(current_page)] = "\n".join(buf)
    return results


def _find_tesseract_bin() -> Optional[str]:
    """Locate the Tesseract OCR binary on macOS/POSIX systems."""
    found = shutil.which("tesseract")
    if found:
        return found
    for cand in ("/opt/homebrew/bin/tesseract", "/usr/local/bin/tesseract", "/usr/bin/tesseract"):
        if os.path.isfile(cand):
            return cand
    return None


def _resolve_tesseract_langs(tess_bin: str) -> str:
    """Return 'eng+mar' if Marathi traineddata is installed, else 'eng'."""
    try:
        proc = subprocess.run(
            [tess_bin, "--list-langs"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=10,
        )
        langs = {ln.strip() for ln in (proc.stdout or "").splitlines() if ln.strip()}
        if "eng" in langs and "mar" in langs:
            return "eng+mar"
        if "eng" in langs:
            return "eng"
        if "mar" in langs:
            return "mar"
    except Exception:
        pass
    return "eng+mar"


def _save_normalized_ocr_image(pix: pymupdf.Pixmap, out_base: str) -> str:
    """Write an adaptive-thresholded PGM (or raw PNG fallback) for uneven/shadowed scans."""
    try:
        import numpy as np

        arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
        gray = arr[..., :3].mean(axis=2) if pix.n >= 3 else arr[..., 0].astype(np.float32)
        h, w = gray.shape
        bh, bw = max(1, h // 16), max(1, w // 16)
        small = gray[: bh * 16, : bw * 16].reshape(bh, 16, bw, 16).mean(axis=(1, 3))
        bg = np.repeat(np.repeat(small, 16, axis=0), 16, axis=1)
        bg_full = np.full_like(gray, 255.0)
        bg_full[: bg.shape[0], : bg.shape[1]] = bg
        bin_img = np.where(gray < bg_full - 12, 0, 255).astype(np.uint8)
        pgm_path = f"{out_base}.pgm"
        with open(pgm_path, "wb") as f:
            f.write(f"P5\n{w} {h}\n255\n".encode("ascii") + bin_img.tobytes())
        return pgm_path
    except Exception:
        png_path = f"{out_base}.png"
        pix.save(png_path)
        return png_path


def _run_tesseract_on_image(tess_bin: str, img_path: str, langs: str) -> str:
    """Run Tesseract OCR on a single image file and return recognized text."""
    try:
        proc = subprocess.run(
            [tess_bin, img_path, "stdout", "-l", langs, "--psm", "6"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=90,
        )
        if proc.returncode == 0 and proc.stdout:
            return proc.stdout
    except Exception:
        pass
    return ""


def _alnum_len(s: str) -> int:
    return sum(1 for ch in (s or "") if ch.isalnum())


def _ocr_chunk_worker_tesseract(pdf_path: str, page_indices: List[int], dpi: int) -> Dict[int, str]:
    """Render and Tesseract-OCR a subset of pages on macOS/POSIX (with adaptive binarization & rotation fallback)."""
    results: Dict[int, str] = {}
    tess_bin = _find_tesseract_bin()
    if not tess_bin or not page_indices:
        return results
    langs = _resolve_tesseract_langs(tess_bin)
    with tempfile.TemporaryDirectory() as tmpdir, pymupdf.open(pdf_path) as doc:
        image_pages: set = set()
        for idx in page_indices:
            if idx < 0 or idx >= len(doc):
                continue
            pg = doc[idx]
            if pg.get_images() or pg.rotation:
                image_pages.add(idx)
            pix = pg.get_pixmap(dpi=dpi)
            img_path = _save_normalized_ocr_image(pix, os.path.join(tmpdir, f"p_{idx + 1}"))
            results[idx + 1] = _run_tesseract_on_image(tess_bin, img_path, langs)

        sparse = [
            idx for idx in page_indices
            if idx in image_pages and _alnum_len(results.get(idx + 1, "")) < 18
        ]
        if sparse:
            probe = sparse[:3]
            angle_scores = {90: 0, 270: 0, 180: 0}
            for idx in probe:
                pg = doc[idx]
                for angle in (90, 270, 180):
                    mat = pymupdf.Matrix(dpi / 72.0, dpi / 72.0).prerotate(angle)
                    r_pix = pg.get_pixmap(matrix=mat, alpha=False)
                    r_path = _save_normalized_ocr_image(r_pix, os.path.join(tmpdir, f"p_{idx + 1}_r{angle}"))
                    txt = _run_tesseract_on_image(tess_bin, r_path, langs)
                    score = _alnum_len(txt)
                    angle_scores[angle] += score
                    if score > _alnum_len(results.get(idx + 1, "")) + 15:
                        results[idx + 1] = txt
            best_angle = max(angle_scores, key=lambda a: angle_scores[a])
            if angle_scores[best_angle] >= 45 and len(sparse) > len(probe):
                mat = pymupdf.Matrix(dpi / 72.0, dpi / 72.0).prerotate(best_angle)
                for idx in sparse[len(probe):]:
                    r_pix = doc[idx].get_pixmap(matrix=mat, alpha=False)
                    r_path = _save_normalized_ocr_image(r_pix, os.path.join(tmpdir, f"p_{idx + 1}_fix"))
                    txt = _run_tesseract_on_image(tess_bin, r_path, langs)
                    if _alnum_len(txt) > _alnum_len(results.get(idx + 1, "")):
                        results[idx + 1] = txt
    return results


def _ocr_chunk_worker(pdf_path: str, page_indices: List[int], dpi: int) -> Dict[int, str]:
    """Render and local-OCR a subset of pages in an isolated temp folder (WinRT on Windows, Tesseract on macOS/POSIX)."""
    results: Dict[int, str] = {}
    if not page_indices:
        return results
    if os.name != "nt":
        return _ocr_chunk_worker_tesseract(pdf_path, page_indices, dpi)
    with tempfile.TemporaryDirectory() as tmpdir:
        manifest_path = os.path.join(tmpdir, "files.txt")
        script_path = os.path.join(tmpdir, "run_ocr.ps1")
        with open(script_path, "w", encoding="utf-8") as sf:
            sf.write(_PS_OCR_SCRIPT)

        manifest_lines = []
        image_pages: set = set()
        with pymupdf.open(pdf_path) as doc:
            for idx in page_indices:
                if idx < 0 or idx >= len(doc):
                    continue
                img_path = os.path.join(tmpdir, f"p_{idx + 1}.png")
                pg = doc[idx]
                if pg.get_images() or pg.rotation:
                    image_pages.add(idx)
                pix = pg.get_pixmap(dpi=dpi)
                pix.save(img_path)
                manifest_lines.append(f"{idx + 1}|{img_path}")

            if not manifest_lines:
                return results
            with open(manifest_path, "w", encoding="utf-8") as mf:
                mf.write("\n".join(manifest_lines))

            results = _run_ps_ocr_manifest(script_path, manifest_path)

            # Auto-recover sideways/upside-down scanned PDFs (e.g. rot=270 landscape images)
            sparse = [
                idx for idx in page_indices
                if idx in image_pages and _alnum_len(results.get(idx + 1, "")) < 18
            ]
            if sparse:
                probe = sparse[:3]
                probe_manifest = []
                probe_map: Dict[int, tuple] = {}
                seq_id = 900000
                for idx in probe:
                    pg = doc[idx]
                    for angle in (90, 270, 180):
                        seq_id += 1
                        r_path = os.path.join(tmpdir, f"p_{idx + 1}_r{angle}.png")
                        mat = pymupdf.Matrix(dpi / 72.0, dpi / 72.0).prerotate(angle)
                        pg.get_pixmap(matrix=mat, alpha=False).save(r_path)
                        probe_manifest.append(f"{seq_id}|{r_path}")
                        probe_map[seq_id] = (idx, angle)

                with open(manifest_path, "w", encoding="utf-8") as mf:
                    mf.write("\n".join(probe_manifest))
                probe_res = _run_ps_ocr_manifest(script_path, manifest_path)

                angle_scores = {90: 0, 270: 0, 180: 0}
                for sid, (idx, angle) in probe_map.items():
                    txt = probe_res.get(sid, "")
                    score = _alnum_len(txt)
                    angle_scores[angle] += score
                    if score > _alnum_len(results.get(idx + 1, "")) + 15:
                        results[idx + 1] = txt

                best_angle = max(angle_scores, key=lambda a: angle_scores[a])
                if angle_scores[best_angle] >= 45 and len(sparse) > len(probe):
                    rem_manifest = []
                    mat = pymupdf.Matrix(dpi / 72.0, dpi / 72.0).prerotate(best_angle)
                    for idx in sparse[len(probe):]:
                        r_path = os.path.join(tmpdir, f"p_{idx + 1}_fix.png")
                        doc[idx].get_pixmap(matrix=mat, alpha=False).save(r_path)
                        rem_manifest.append(f"{idx + 1}|{r_path}")
                    if rem_manifest:
                        with open(manifest_path, "w", encoding="utf-8") as mf:
                            mf.write("\n".join(rem_manifest))
                        rem_res = _run_ps_ocr_manifest(script_path, manifest_path)
                        for pnum, txt in rem_res.items():
                            if _alnum_len(txt) > _alnum_len(results.get(pnum, "")):
                                results[pnum] = txt
    return results


def ocr_pdf_pages_windows(
    pdf_path: str,
    page_indices: List[int],
    dpi: int = 160,
    workers: int = 6,
    progress_cb: Optional[Callable[[int, int], None]] = None,
) -> str:
    """Render specified PDF pages to temporary PNGs and extract text using parallel Windows built-in OCR."""
    if not page_indices:
        return ""
    unique_indices = sorted(set(page_indices))
    n_workers = max(1, min(workers, len(unique_indices)))
    chunks = [unique_indices[i::n_workers] for i in range(n_workers)]

    all_pages: Dict[int, str] = {}
    done_pages = 0
    total_target = len(unique_indices)
    if n_workers == 1:
        chunk_res = _ocr_chunk_worker(pdf_path, chunks[0], dpi)
        all_pages.update(chunk_res)
        if progress_cb:
            progress_cb(total_target, total_target)
    else:
        with concurrent.futures.ThreadPoolExecutor(max_workers=n_workers) as pool:
            futs = {pool.submit(_ocr_chunk_worker, pdf_path, ch, dpi): len(ch) for ch in chunks if ch}
            for fut in concurrent.futures.as_completed(futs):
                all_pages.update(fut.result())
                done_pages = min(total_target, done_pages + futs[fut])
                if progress_cb:
                    progress_cb(done_pages, total_target)

    pages_text = [
        f"--- PAGE {pno} (OCR) ---\n{all_pages[pno]}"
        for pno in sorted(all_pages)
        if all_pages[pno].strip()
    ]
    return "\n".join(pages_text)


def ocr_image_file_windows(img_path: str) -> str:
    """Run bilingual local OCR directly on a standalone PNG/JPG image scan (WinRT on Windows, Tesseract on macOS/POSIX)."""
    if not img_path or not os.path.exists(img_path):
        return ""
    if os.name != "nt":
        tess_bin = _find_tesseract_bin()
        if not tess_bin:
            return ""
        langs = _resolve_tesseract_langs(tess_bin)
        txt = _run_tesseract_on_image(tess_bin, os.path.abspath(img_path), langs)
        if _alnum_len(txt) >= 18:
            return txt.strip()
        try:
            with tempfile.TemporaryDirectory() as tmpdir:
                pix = pymupdf.Pixmap(os.path.abspath(img_path))
                norm_path = _save_normalized_ocr_image(pix, os.path.join(tmpdir, "norm"))
                norm_txt = _run_tesseract_on_image(tess_bin, norm_path, langs)
                return (norm_txt or txt).strip()
        except Exception:
            return txt.strip()
    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            manifest_path = os.path.join(tmpdir, "files.txt")
            script_path = os.path.join(tmpdir, "run_ocr.ps1")
            with open(script_path, "w", encoding="utf-8") as sf:
                sf.write(_PS_OCR_SCRIPT)
            with open(manifest_path, "w", encoding="utf-8") as mf:
                mf.write(f"1|{os.path.abspath(img_path)}")
            proc = subprocess.run(
                ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script_path, manifest_path],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=60,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            if proc.returncode == 0 and proc.stdout:
                lines = [ln for ln in proc.stdout.splitlines() if not ln.startswith("<<<PAGE:")]
                return "\n".join(lines).strip()
    except Exception:
        pass
    return ""


def ocr_cache_path(pdf_path: str, suffix: str = "full") -> str:
    """Compute a deterministic OCR text cache path inside output/.ocr_cache."""
    from core.app_paths import get_data_dir

    cache_dir = os.path.join(get_data_dir(), "output", ".ocr_cache")
    os.makedirs(cache_dir, exist_ok=True)
    h = hashlib.sha256()
    with open(pdf_path, "rb") as f:
        while True:
            blk = f.read(1024 * 1024)
            if not blk:
                break
            h.update(blk)
    return os.path.join(cache_dir, f"{h.hexdigest()[:16]}_{suffix}.txt")
