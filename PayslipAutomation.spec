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
    "openpyxl",
    "reportlab",
    "PIL",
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
    "pyarrow",
):
    try:
        datas += copy_metadata(dist_name)
    except Exception:
        pass

icon_file = project_dir / "assets" / "app_icon.ico"

_UNUSED_PYARROW_BIN_PREFIXES = (
    "pyarrow/arrow_flight",
    "pyarrow/arrow_python_flight",
    "pyarrow/parquet",
    "pyarrow/arrow_python_parquet",
    "pyarrow/arrow_s3",
    "pyarrow/arrow_substrait",
    "pyarrow/arrow_dataset",
    "pyarrow/arrow_acero",
    "pyarrow/_flight",
    "pyarrow/_parquet",
    "pyarrow/_dataset",
    "pyarrow/_acero",
    "pyarrow/_substrait",
    "pyarrow/_s3fs",
    "pyarrow/_orc",
    "pyarrow/_azurefs",
    "pyarrow/_gcsfs",
    "pyarrow/_hdfs",
)

_KEPT_ZONES = {
    "asia/ho_chi_minh",
    "asia/saigon",
    "asia/bangkok",
    "asia/singapore",
    "asia/tokyo",
    "asia/shanghai",
    "europe/london",
    "us/eastern",
    "us/pacific",
}


def _keep_binary(dest_name: str) -> bool:
    norm = dest_name.replace("\\", "/").lower()
    if norm.startswith(_UNUSED_PYARROW_BIN_PREFIXES):
        return False
    if norm.startswith("pil/_avif"):
        return False
    return True


def _keep_data(dest_name: str) -> bool:
    norm = dest_name.replace("\\", "/").lower()
    if norm.startswith(("pyarrow/include/", "pyarrow/src/")):
        return False
    if norm.startswith("pyarrow/") and norm.endswith(
        (".h", ".hpp", ".lib", ".pyx", ".pxd", ".pxi", ".cc", ".cpp")
    ):
        return False
    if "/zoneinfo/" in norm and norm.startswith(("tzdata/zoneinfo/", "pytz/zoneinfo/")):
        rel = norm.split("/zoneinfo/", 1)[1]
        if "/" not in rel or rel.endswith(".py") or rel.startswith("etc/") or rel in _KEPT_ZONES:
            return True
        return False
    return True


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
        "altair",
        "pyarrow.flight",
        "pyarrow.parquet",
        "pyarrow.dataset",
        "pyarrow.acero",
        "pyarrow.substrait",
        "pyarrow.orc",
        "PIL.AvifImagePlugin",
        "streamlit.testing",
        "streamlit.external.langchain",
    ],
    noarchive=False,
    optimize=0,
)
a.binaries = [entry for entry in a.binaries if _keep_binary(entry[0])]
a.datas = [entry for entry in a.datas if _keep_data(entry[0])]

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
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    icon=str(icon_file) if icon_file.exists() else None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="PayslipAutomation",
)
