# -*- mode: python ; coding: utf-8 -*-
from pathlib import Path
from PyInstaller.utils.hooks import collect_data_files, collect_submodules, copy_metadata

project_dir = Path(SPECPATH).resolve()

_EXCLUDED_STREAMLIT_PREFIXES = (
    "streamlit.testing",
    "streamlit.external.langchain",
)

datas = [
    (str(project_dir / "app.py"), "."),
    (str(project_dir / ".streamlit" / "config.toml"), ".streamlit"),
    (str(project_dir / "assets"), "assets"),
    (str(project_dir / "templates"), "templates"),
]
binaries = []
hiddenimports = [
    "sqlite3",
    "config.constants",
    "ui.cache",
    "ui.components.directory_table",
    "ui.dialogs",
    "ui.icons",
    "ui.sidebar",
    "ui.state",
    "ui.styles",
    "ui.tabs.broadcast_tab",
    "ui.tabs.dispatch_tab",
    "ui.tabs.history_tab",
    "ui.tabs.reports_tab",
    "ui.tabs.settings_tab",
    "utils.email_sender",
    "utils.excel_handler",
    "utils.history_store",
    "utils.pdf_generator",
    "utils.temp_storage",
    "utils.validators",
]

datas += collect_data_files("streamlit")
hiddenimports += collect_submodules(
    "streamlit",
    filter=lambda name: not name.startswith(_EXCLUDED_STREAMLIT_PREFIXES),
)

# Bundle streamlit_pdf package files (including pyproject.toml & frontend/build) without importing at build time
datas += collect_data_files("streamlit_pdf", include_py_files=True)
hiddenimports.append("streamlit_pdf")

for dist_name in (
    "streamlit",
    "streamlit-pdf",
    "pandas",
    "openpyxl",
    "reportlab",
    "pillow",
    "altair",
    "pyarrow",
):
    try:
        datas += copy_metadata(dist_name)
    except Exception:
        pass

icon_file = project_dir / "assets" / "app_icon.ico"

a = Analysis(
    [str(project_dir / "launcher.py")],
    pathex=[str(project_dir)],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "tkinter",
        "matplotlib",
        "scipy",
        "pytest",
        "IPython",
        "pydeck",
        "streamlit.testing",
        "streamlit.external.langchain",
    ],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="PayslipAutomation",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    icon=str(icon_file) if icon_file.exists() else None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name="PayslipAutomation",
)
