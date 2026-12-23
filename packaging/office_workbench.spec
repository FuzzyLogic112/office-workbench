# -*- mode: python ; coding: utf-8 -*-
import sys
from pathlib import Path
from PyInstaller.utils.hooks import collect_all, collect_data_files, collect_submodules

ROOT = Path(SPECPATH).resolve().parent
SRC = ROOT / "src"

IS_WIN = sys.platform.startswith("win")
IS_MAC = sys.platform == "darwin"

APP_NAME = "织办工作台" if IS_WIN else ("OfficeWorkbench" if IS_MAC else "office-workbench")
ICON_PATH = (
    str(ROOT / "packaging" / "app.ico")
    if IS_WIN and (ROOT / "packaging" / "app.ico").is_file()
    else (
        str(ROOT / "packaging" / "app.icns")
        if IS_MAC and (ROOT / "packaging" / "app.icns").is_file()
        else None
    )
)

datas = [
    (str(SRC / "office_workbench" / "web" / "static"), "office_workbench/web/static"),
    (str(ROOT / "recipes"), "recipes"),
]
for icon_file in ("app.ico", "app.png"):
    ip = ROOT / "packaging" / icon_file
    if ip.is_file():
        datas.append((str(ip), "packaging"))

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

# Collect required package templates, DLLs/dylibs/so libs, and data files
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
    "botocore",
    "boto3",
    "pygame",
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
    name=APP_NAME,
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    icon=ICON_PATH,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name=APP_NAME,
)

if IS_MAC:
    app = BUNDLE(
        coll,
        name="OfficeWorkbench.app",
        icon=ICON_PATH,
        bundle_identifier="com.fuzzylogic112.officeworkbench",
        info_plist={
            "CFBundleDisplayName": "织办工作台",
            "CFBundleName": "OfficeWorkbench",
            "CFBundleShortVersionString": "1.0.0",
            "CFBundleVersion": "1.0.0",
            "NSHighResolutionCapable": True,
        },
    )
