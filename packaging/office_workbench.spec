# -*- mode: python ; coding: utf-8 -*-
from pathlib import Path
from PyInstaller.utils.hooks import collect_all, collect_data_files, collect_submodules

ROOT = Path(SPECPATH).resolve().parent
SRC = ROOT / "src"

datas = [
    (str(SRC / "office_workbench" / "web" / "static"), "office_workbench/web/static"),
    (str(ROOT / "recipes"), "recipes"),
    (str(ROOT / "packaging" / "app.ico"), "packaging"),
]
binaries = []
hiddenimports = [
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
    "multipart",
    "python_multipart",
    "email.mime.multipart",
    "jinja2",
    "yaml",
    "pypdf",
    "openpyxl",
    "pandas",
    "matplotlib.backends.backend_agg",
    "lxml._elementpath",
]

# Collect required package templates, DLLs, and data files
for pkg in ("docx", "docxtpl", "pptx", "pypdfium2", "pypdfium2_raw"):
    try:
        d, b, h = collect_all(pkg)
        datas += d
        binaries += b
        hiddenimports += h
    except Exception:
        pass

try:
    datas += collect_data_files("matplotlib", includes=["mpl-data/**"])
except Exception:
    pass

hiddenimports += collect_submodules("office_workbench")

excludes = [
    "fitz",
    "PyMuPDF",
    "pytest",
    "httpx",
    "IPython",
    "jupyter",
    "notebook",
    "PyQt5",
    "PyQt6",
    "PySide6",
    "scipy",
    "sklearn",
    "torch",
    "tensorflow",
    "cv2",
    "sympy",
    "tornado",
    "bokeh",
    "plotly",
    "altair",
    "streamlit",
]

a = Analysis(
    [str(SRC / "office_workbench" / "launcher.py")],
    pathex=[str(SRC)],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=excludes,
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="织办工作台",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    icon=str(ROOT / "packaging" / "app.ico"),
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="织办工作台",
)
