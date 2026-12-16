# -*- mode: python ; coding: utf-8 -*-
import os
from PyInstaller.utils.hooks import collect_all, collect_data_files, collect_submodules

ROOT = os.path.abspath(os.path.join(SPECPATH, ".."))

datas = []
binaries = []
hiddenimports = [
    "python_multipart",
    "multipart",
    "winsound",
    "uvicorn.logging",
    "uvicorn.loops",
    "uvicorn.loops.auto",
    "uvicorn.protocols",
    "uvicorn.protocols.http",
    "uvicorn.protocols.http.auto",
    "uvicorn.protocols.http.h11_impl",
    "uvicorn.protocols.websockets",
    "uvicorn.protocols.websockets.auto",
    "uvicorn.lifespan",
    "uvicorn.lifespan.on",
    "pydantic.deprecated.decorator",
    "docx",
    "rapidfuzz",
    "bs4",
    "pymupdf",
    "cryptography",
    "PIL",
    "requests",
    "app",
    "RUN_IGR_SEARCH_NOW",
]

# Collect python-docx XML templates, HTTPS CA certificates, Playwright driver/node, and core submodules
datas += collect_data_files("docx")
datas += collect_data_files("certifi")

pw_datas, pw_bins, pw_hidden = collect_all("playwright")
datas += pw_datas
binaries += pw_bins
hiddenimports += pw_hidden

for mod_pkg in ("uvicorn", "fastapi", "starlette", "pydantic", "core"):
    hiddenimports += collect_submodules(mod_pkg)

# Safe bundled read-only assets & built-in demo files (NEVER bundle client folders, uploads, or API keys)
for rel_dir in ("assets",):
    full_dir = os.path.join(ROOT, rel_dir)
    if os.path.isdir(full_dir):
        datas.append((full_dir, rel_dir))

for rel_file in (
    "Sample_Agreement_Demo.pdf",
    "Sample_Reference_Demo.docx",
    "README.md",
):
    full_f = os.path.join(ROOT, rel_file)
    if os.path.isfile(full_f):
        datas.append((full_f, "."))

icon_path = os.path.join(ROOT, "assets", "mahatitle.ico")

a = Analysis(
    [os.path.join(ROOT, "RUN_WORKBENCH.py")],
    pathex=[ROOT],
    binaries=binaries,
    datas=datas,
    hiddenimports=list(dict.fromkeys(hiddenimports)),
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["pytest", "unittest", "tkinter", "test"],
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="MahaTitleAI",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=icon_path if os.path.isfile(icon_path) else None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="MahaTitleAI",
)
