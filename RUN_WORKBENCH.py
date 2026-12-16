"""
RUN_WORKBENCH.py
================
Clean desktop launcher for MahaTitle AI Web Workbench:
  1. Works silently under pythonw.exe (no black CMD window) by redirecting logs to output/workbench_desktop.log.
  2. Finds the first free localhost port (8000, 8050, 8051, 8052, 8080, 8088, 8090)
     so an existing background server never causes WinError 10048.
  3. Opens Chrome/Edge to http://127.0.0.1:<port>/ cleanly once the server is listening.
  4. Runs uvicorn on your real Windows desktop so Auto-Fill IGR Chrome works in 1 click.
"""

import argparse
import ctypes
import json
import os
import socket
import sys
import threading
import time
import urllib.error
import urllib.request
import webbrowser

from core.app_paths import get_data_dir, is_frozen

EXPECTED_BUILD = "2026-12-09-watch-v25"
_NO_PROXY_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))
_INSTANCE_MUTEX = None


def _is_port_open(port: int, timeout: float = 0.03) -> bool:
    sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    sock.settimeout(timeout)
    try:
        return sock.connect_ex(("127.0.0.1", port)) == 0
    except OSError:
        return False
    finally:
        sock.close()


def _local_get(url: str, timeout: float = 0.35, read_bytes: int = 8192) -> tuple[int, str]:
    with _NO_PROXY_OPENER.open(url, timeout=timeout) as resp:
        return int(resp.status), resp.read(read_bytes).decode("utf-8", errors="ignore")


def find_free_port(candidates=(8000, 8050, 8051, 8052, 8080, 8088, 8090)) -> int:
    for port in candidates:
        sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        try:
            sock.bind(("127.0.0.1", port))
            return port
        except OSError:
            continue
        finally:
            sock.close()
    sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        sock.bind(("127.0.0.1", 0))
        return int(sock.getsockname()[1])
    finally:
        sock.close()


def _find_existing_desktop_server(candidates=(8000, 8050, 8051, 8052, 8080, 8088, 8090)) -> str:
    """Reuse an already-running desktop MahaTitle AI server in milliseconds via /api/health."""
    for port in candidates:
        if not _is_port_open(port):
            continue
        base_url = f"http://127.0.0.1:{port}/"
        try:
            st, body = _local_get(f"http://127.0.0.1:{port}/api/health", timeout=0.25, read_bytes=1024)
            if st == 200:
                info = json.loads(body)
                if info.get("ok") and str(info.get("build") or "").lower() == EXPECTED_BUILD and not info.get("desktop_isolated"):
                    return base_url
        except Exception:
            continue
    return ""


def _setup_silent_logging() -> bool:
    """When launched windowless (--noconsole / pythonw.exe), redirect stdout/stderr to a log file cleanly."""
    is_windowless = (sys.stdout is None or sys.stderr is None)
    if is_windowless:
        out_dir = os.path.join(get_data_dir(), "output")
        os.makedirs(out_dir, exist_ok=True)
        log_path = os.path.join(out_dir, "workbench_desktop.log")
        log_f = open(log_path, "a", encoding="utf-8", buffering=1)
        sys.stdout = log_f
        sys.stderr = log_f
    else:
        for stream in (sys.stdout, sys.stderr):
            if hasattr(stream, "reconfigure"):
                try:
                    stream.reconfigure(encoding="utf-8", errors="replace")
                except Exception:
                    pass
    return is_windowless


def _acquire_app_mutex() -> None:
    """Register a named Windows mutex so Inno Setup upgrades/uninstalls know the server is running."""
    global _INSTANCE_MUTEX
    if os.name == "nt":
        try:
            _INSTANCE_MUTEX = ctypes.windll.kernel32.CreateMutexW(None, False, "MahaTitleAI_SingleInstance_Mutex")
        except Exception:
            _INSTANCE_MUTEX = None


def _run_self_test(port: int) -> int:
    """Verify frozen/runtime imports, clean client data dir bootstrap, and live local HTTP serving."""
    import asyncio
    import uvicorn
    import docx
    import pymupdf
    from playwright._impl._driver import compute_driver_executable
    from app import BASE_DIR, OUTPUT_DIR, app as _asgi_app

    docx.Document()
    _ = pymupdf.version
    drv_node, drv_cli = compute_driver_executable()
    if not os.path.exists(drv_node) or not os.path.exists(drv_cli):
        raise RuntimeError(f"Playwright driver missing: {drv_node} / {drv_cli}")
    if not os.path.isdir(OUTPUT_DIR):
        raise RuntimeError(f"Missing OUTPUT_DIR: {OUTPUT_DIR}")

    config = uvicorn.Config(_asgi_app, host="127.0.0.1", port=port, log_level="warning", log_config=None)
    server = uvicorn.Server(config)
    srv_thread = threading.Thread(target=lambda: asyncio.run(server.serve()), daemon=True)
    srv_thread.start()
    try:
        health_url = f"http://127.0.0.1:{port}/api/health"
        ok_health = False
        for _ in range(100):
            try:
                st, body = _local_get(health_url, timeout=0.5, read_bytes=1024)
                if st == 200 and json.loads(body).get("build", "").lower() == EXPECTED_BUILD:
                    ok_health = True
                    break
            except Exception:
                time.sleep(0.05)
        if not ok_health:
            raise RuntimeError("Frozen server failed /api/health probe")
        st_home, body_home = _local_get(f"http://127.0.0.1:{port}/", timeout=5.0, read_bytes=32768)
        if st_home != 200 or "MahaTitle" not in body_home:
            raise RuntimeError(f"Unexpected GET / response: status={st_home}")
        print(f"SELF_TEST_OK data_dir={BASE_DIR} port={port}")
        return 0
    finally:
        server.should_exit = True
        srv_thread.join(timeout=3.0)


def main() -> int:
    for idx, tok in enumerate(sys.argv[1:], start=1):
        if tok == "--data-dir" and idx + 1 < len(sys.argv):
            os.environ["MAHATITLE_DATA_DIR"] = os.path.abspath(sys.argv[idx + 1])
            break
        if tok.startswith("--data-dir="):
            os.environ["MAHATITLE_DATA_DIR"] = os.path.abspath(tok.split("=", 1)[1])
            break

    is_windowless = _setup_silent_logging()

    if len(sys.argv) >= 2 and sys.argv[1] == "--portal-worker":
        from core.browser_verifier import main_cli as _portal_worker_main

        return int(_portal_worker_main(sys.argv[2:]) or 0)
    if len(sys.argv) >= 2 and sys.argv[1] == "--igr-script":
        from RUN_IGR_SEARCH_NOW import main as _igr_script_main

        return int(_igr_script_main(sys.argv[2:]) or 0)

    parser = argparse.ArgumentParser(description="Start MahaTitle AI Desktop Server on a free port.")
    parser.add_argument("--check", action="store_true", help="Print selected free port and exit without starting uvicorn.")
    parser.add_argument("--self-test", action="store_true", help="Run full runtime/frozen HTTP self-test against data dir and exit.")
    parser.add_argument("--data-dir", help="Optional custom writable directory for customer documents & output reports.")
    args = parser.parse_args()

    if args.data_dir:
        os.environ["MAHATITLE_DATA_DIR"] = os.path.abspath(args.data_dir)

    if is_frozen() or os.environ.get("MAHATITLE_DATA_DIR"):
        get_data_dir()

    if not args.check and not args.self_test:
        existing_url = _find_existing_desktop_server()
        if existing_url:
            webbrowser.open_new_tab(existing_url)
            return 0
        _acquire_app_mutex()

    port = find_free_port()
    url = f"http://127.0.0.1:{port}/"
    health_url = f"http://127.0.0.1:{port}/api/health"
    print("=" * 68)
    print("  MahaTitle AI Desktop Server (Zero-Terminal Auto-Fill Chrome Ready)")
    print(f"  URL: {url}")
    print("=" * 68)

    if args.self_test:
        return _run_self_test(port)

    if args.check:
        return 0

    def _open_browser_when_ready() -> None:
        for _ in range(160):
            try:
                st, _ = _local_get(health_url, timeout=0.3, read_bytes=512)
                if st == 200:
                    break
            except Exception:
                time.sleep(0.05)
        try:
            webbrowser.open_new_tab(url)
        except Exception:
            pass

    threading.Thread(target=_open_browser_when_ready, daemon=True).start()

    import uvicorn
    from app import app as _asgi_app

    uvicorn_kw = {
        "host": "127.0.0.1",
        "port": port,
        "access_log": not is_windowless,
        "use_colors": not is_windowless,
    }
    if is_windowless:
        uvicorn_kw["log_config"] = None
    uvicorn.run(_asgi_app, **uvicorn_kw)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
