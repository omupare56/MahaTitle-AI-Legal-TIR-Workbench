"""Centralized path resolution for both development runs and frozen Inno-installed desktop EXEs."""

import os
import sys
import tempfile
from typing import Tuple


def is_frozen() -> bool:
    """Return True when executing from a PyInstaller-frozen binary."""
    return bool(getattr(sys, "frozen", False))


def is_vercel_or_serverless() -> bool:
    """Return True when executing inside Vercel or another read-only serverless runtime."""
    if os.environ.get("VERCEL") or os.environ.get("VERCEL_ENV") or os.environ.get("AWS_LAMBDA_FUNCTION_NAME"):
        return True
    flag = (os.environ.get("MAHATITLE_SERVERLESS") or "").strip().lower()
    return flag in ("1", "true", "yes")


def get_bundle_dir() -> str:
    """Return the read-only application bundle directory (repo root in dev, _MEIPASS/exe dir when frozen)."""
    if is_frozen():
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass and os.path.isdir(meipass):
            return os.path.abspath(meipass)
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _ensure_dir_writable(path: str) -> bool:
    try:
        os.makedirs(path, exist_ok=True)
        probe = os.path.join(path, ".write_test.tmp")
        with open(probe, "w", encoding="utf-8") as f:
            f.write("ok")
        os.remove(probe)
        return True
    except Exception:
        return False


def get_data_dir() -> str:
    """Return the writable root workspace for uploads, output reports, API settings, and client folders."""
    override = (os.environ.get("MAHATITLE_DATA_DIR") or "").strip()
    if override:
        target = os.path.abspath(override)
        for sub in ("uploads", "output", "customer_documents"):
            os.makedirs(os.path.join(target, sub), exist_ok=True)
        return target

    if not is_frozen():
        repo_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        if is_vercel_or_serverless() or not _ensure_dir_writable(repo_root):
            serverless_dir = os.path.join(tempfile.gettempdir(), "mahatitle_data")
            for sub in ("uploads", "output", "customer_documents"):
                os.makedirs(os.path.join(serverless_dir, sub), exist_ok=True)
            return os.path.abspath(serverless_dir)
        return repo_root

    docs_candidate = os.path.join(os.path.expanduser("~"), "Documents", "MahaTitle AI")
    local_candidate = os.path.join(
        os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"),
        "MahaTitle AI",
    )
    chosen = docs_candidate if _ensure_dir_writable(docs_candidate) else local_candidate
    for sub in ("uploads", "output", "customer_documents"):
        os.makedirs(os.path.join(chosen, sub), exist_ok=True)
    return os.path.abspath(chosen)


def get_allowed_roots() -> Tuple[str, ...]:
    """Return unique realpath roots permitted for project/demo document access."""
    data_real = os.path.realpath(get_data_dir())
    bundle_real = os.path.realpath(get_bundle_dir())
    if bundle_real == data_real:
        return (data_real,)
    return (data_real, bundle_real)


def get_resource_path(rel_path: str) -> str:
    """Resolve a bundled read-only asset or sample file, allowing user overrides in the data workspace."""
    clean_rel = (rel_path or "").replace("/", os.sep).replace("\\", os.sep).lstrip(os.sep)
    data_cand = os.path.join(get_data_dir(), clean_rel)
    if os.path.exists(data_cand):
        return data_cand
    return os.path.join(get_bundle_dir(), clean_rel)
