"""Standalone Windows launcher for Tran Le Payslip Automation."""

from __future__ import annotations

import atexit
import os
import shutil
import socket
import subprocess
import sys
import threading
import time
import urllib.request
import webbrowser
from pathlib import Path

# Keep explicit imports so PyInstaller bundles all app modules cleanly
# Note: streamlit_pdf must NOT be imported before Streamlit Server initializes BidiComponentManager
from streamlit import config as _st_config
from streamlit.web import bootstrap

import config.constants as _constants
import ui.dialogs  # noqa: F401
import ui.styles  # noqa: F401
import utils.email_sender  # noqa: F401
import utils.excel_handler  # noqa: F401
import utils.history_store  # noqa: F401
import utils.pdf_generator  # noqa: F401
import utils.validators  # noqa: F401

HOST = "127.0.0.1"
DEFAULT_PORT = 8501
APP_MUTEX_NAMES = ("TranLePayslipAutomationMutex", r"Global\TranLePayslipAutomationMutex")
_DIRECT_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))
_MUTEX_HANDLES: list[int] = []


def _acquire_app_mutex() -> None:
    """Hold session and global OS mutexes while server runs so Inno Setup detects active instances."""
    if sys.platform == "win32":
        import ctypes

        for name in APP_MUTEX_NAMES:
            handle = ctypes.windll.kernel32.CreateMutexW(None, False, name)
            if handle:
                _MUTEX_HANDLES.append(handle)


def _configure_console_utf8() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def _is_streamlit_alive(port: int) -> bool:
    try:
        with _DIRECT_OPENER.open(f"http://{HOST}:{port}/_stcore/health", timeout=0.8) as resp:
            return resp.status == 200 and b"ok" in resp.read().lower()
    except Exception:
        return False


def _read_active_instance_port(port_file: Path) -> int | None:
    """Return the active port recorded in port_file if still alive; delete stale file otherwise."""
    if not port_file.is_file():
        return None
    try:
        port = int(port_file.read_text(encoding="utf-8").strip())
    except (OSError, ValueError):
        port = 0
    if 1 <= port <= 65535 and _is_streamlit_alive(port):
        return port
    try:
        port_file.unlink(missing_ok=True)
    except OSError:
        pass
    return None


def _register_port_file(port_file: Path, port: int) -> None:
    try:
        port_file.write_text(str(port), encoding="utf-8")
    except OSError:
        return

    def _cleanup() -> None:
        try:
            if port_file.is_file() and port_file.read_text(encoding="utf-8").strip() == str(port):
                port_file.unlink(missing_ok=True)
        except OSError:
            pass

    atexit.register(_cleanup)


def _find_free_port(start_port: int = DEFAULT_PORT, max_tries: int = 20) -> int:
    for port in range(start_port, start_port + max_tries):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            if sock.connect_ex((HOST, port)) != 0:
                return port
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.bind((HOST, 0))
        return int(sock.getsockname()[1])


def _find_edge_executable() -> str | None:
    found = shutil.which("msedge")
    if found:
        return found
    for env_key in ("ProgramFiles(x86)", "ProgramFiles", "LocalAppData"):
        base = os.environ.get(env_key)
        if base:
            candidate = Path(base) / "Microsoft" / "Edge" / "Application" / "msedge.exe"
            if candidate.is_file():
                return str(candidate)
    return None


def _open_ui(url: str, prefer_app_window: bool = True) -> None:
    if prefer_app_window:
        edge = _find_edge_executable()
        if edge:
            try:
                subprocess.Popen([edge, f"--app={url}"])
                return
            except OSError:
                pass
    webbrowser.open(url)


def _open_when_ready(port: int, prefer_app_window: bool) -> None:
    url = f"http://{HOST}:{port}"
    for _ in range(100):
        if _is_streamlit_alive(port):
            _open_ui(url, prefer_app_window=prefer_app_window)
            return
        time.sleep(0.2)
    _open_ui(url, prefer_app_window=prefer_app_window)


def main() -> None:
    _configure_console_utf8()
    os.chdir(_constants.APP_DIR)
    port_file = _constants.APP_DIR / ".server_port"

    argv = set(sys.argv[1:])
    headless = "--headless" in argv
    prefer_app_window = "--browser" not in argv

    active_port = _read_active_instance_port(port_file)
    if active_port is not None:
        if not headless:
            _open_ui(f"http://{HOST}:{active_port}", prefer_app_window=prefer_app_window)
        return

    (_constants.APP_DIR / "payslips").mkdir(parents=True, exist_ok=True)
    db_file = utils.history_store.init_db()
    port = _find_free_port(DEFAULT_PORT)
    _acquire_app_mutex()
    _register_port_file(port_file, port)
    url = f"http://{HOST}:{port}"
    app_script = str(_constants.BUNDLE_DIR / "app.py")

    print("=" * 64)
    print("  HỆ THỐNG TỰ ĐỘNG XUẤT & GỬI PHIẾU LƯƠNG — TRẦN LÊ")
    print(f"  Địa chỉ phần mềm : {url}")
    print(f"  Thư mục dữ liệu  : {_constants.APP_DIR}")
    print(f"  CSDL lịch sử     : {db_file}")
    print("  Lưu ý: Giữ cửa sổ này mở trong khi đang dùng phần mềm.")
    print("         Đóng cửa sổ này (hoặc nhấn Ctrl+C) để thoát hẳn.")
    print("=" * 64, flush=True)

    if not headless:
        threading.Thread(
            target=_open_when_ready,
            args=(port, prefer_app_window),
            daemon=True,
        ).start()

    flag_options = {
        "global_developmentMode": False,
        "server_address": HOST,
        "server_port": port,
        "server_headless": True,
        "server_fileWatcherType": "none",
        "browser_gatherUsageStats": False,
    }
    _st_config._main_script_path = app_script
    bootstrap.load_config_options(flag_options=flag_options)
    bootstrap.run(app_script, False, [], flag_options)


if __name__ == "__main__":
    main()
