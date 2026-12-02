"""Standalone Windows launcher for Tran Le Payslip Automation."""

from __future__ import annotations

import atexit
import os
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import urllib.request
import webbrowser
from pathlib import Path

import config.constants as _constants

HOST = "127.0.0.1"
DEFAULT_PORT = 8501
APP_MUTEX_NAMES = ("TranLePayslipAutomationMutex", r"Global\TranLePayslipAutomationMutex")
_DIRECT_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))
_MUTEX_HANDLES: list[int] = []
_LOG_STREAM: object | None = None


def _acquire_app_mutex() -> None:
    """Hold session and global OS mutexes only for frozen EXE runs."""
    if sys.platform == "win32" and getattr(sys, "frozen", False):
        import ctypes

        for name in APP_MUTEX_NAMES:
            handle = ctypes.windll.kernel32.CreateMutexW(None, False, name)
            if handle:
                _MUTEX_HANDLES.append(handle)


def _release_app_mutex() -> None:
    """Close held OS mutex handles before exiting."""
    if sys.platform == "win32" and _MUTEX_HANDLES:
        import ctypes

        while _MUTEX_HANDLES:
            handle = _MUTEX_HANDLES.pop()
            try:
                ctypes.windll.kernel32.CloseHandle(handle)
            except Exception:
                pass


def _configure_console_utf8(log_dir: Path | None = None) -> None:
    """Configure UTF-8 output, redirecting None streams in GUI/pythonw mode to launcher.log."""
    global _LOG_STREAM
    if sys.stdout is None or sys.stderr is None:
        log_path = (log_dir or _constants.APP_DIR) / "launcher.log"
        try:
            _LOG_STREAM = open(log_path, "w", encoding="utf-8", errors="replace", buffering=1)
        except OSError:
            _LOG_STREAM = open(os.devnull, "w", encoding="utf-8")
        if sys.stdout is None:
            sys.stdout = _LOG_STREAM  # type: ignore[assignment]
        if sys.stderr is None:
            sys.stderr = _LOG_STREAM  # type: ignore[assignment]

    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def _is_streamlit_alive(port: int) -> bool:
    try:
        with _DIRECT_OPENER.open(f"http://{HOST}:{port}/_stcore/health", timeout=0.1) as resp:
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


def _cleanup_port_file(port_file: Path, port: int) -> None:
    try:
        if port_file.is_file() and port_file.read_text(encoding="utf-8").strip() == str(port):
            port_file.unlink(missing_ok=True)
    except OSError:
        pass


def _register_port_file(port_file: Path, port: int) -> None:
    try:
        port_file.write_text(str(port), encoding="utf-8")
    except OSError:
        return

    atexit.register(_cleanup_port_file, port_file, port)


def _shutdown_server(port_file: Path, port: int) -> None:
    """Release port lock/mutexes and terminate the background server process."""
    _cleanup_port_file(port_file, port)
    _release_app_mutex()
    for stream in (sys.stdout, sys.stderr):
        try:
            if stream is not None:
                stream.flush()
        except Exception:
            pass
    os._exit(0)


def _bind_exclusive(sock: socket.socket) -> None:
    if hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
        try:
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        except OSError:
            pass


def _find_free_port(start_port: int = DEFAULT_PORT, max_tries: int = 20) -> int:
    # shortcut: bind() avoids Windows 2s loopback SYN-retransmit stall from connect_ex() on closed ports
    for port in range(start_port, start_port + max_tries):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            _bind_exclusive(sock)
            try:
                sock.bind((HOST, port))
                return port
            except OSError:
                continue
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        _bind_exclusive(sock)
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


def _edge_app_profile_dir() -> Path:
    base = Path(os.getenv("LOCALAPPDATA") or tempfile.gettempdir())
    profile_dir = base / "PayslipAutomation" / "edge_app_profile"
    profile_dir.mkdir(parents=True, exist_ok=True)
    return profile_dir


def _open_ui(url: str, prefer_app_window: bool = True) -> subprocess.Popen[bytes] | None:
    if prefer_app_window:
        edge = _find_edge_executable()
        if edge:
            try:
                profile_dir = _edge_app_profile_dir()
                return subprocess.Popen(
                    [
                        edge,
                        f"--app={url}",
                        f"--user-data-dir={profile_dir}",
                        "--no-first-run",
                        "--no-default-browser-check",
                        "--disable-background-mode",
                        "--disable-extensions",
                        "--disable-sync",
                    ]
                )
            except OSError:
                pass
    webbrowser.open(url)
    return None


def _active_session_count() -> int:
    from streamlit.runtime import Runtime

    if not Runtime.exists():
        return 0
    try:
        return int(Runtime.instance()._session_mgr.num_active_sessions())
    except Exception:
        return 0


def _wait_for_ui_close(
    connect_timeout_sec: float = 90.0,
    disconnect_grace_sec: float = 4.0,
    poll_interval_sec: float = 0.5,
) -> None:
    # msedge.exe delegates/relaunches on Windows and exits its initial PID immediately, so track live WebSocket sessions instead.
    deadline = time.monotonic() + connect_timeout_sec
    while time.monotonic() < deadline:
        if _active_session_count() > 0:
            break
        time.sleep(poll_interval_sec)
    else:
        return

    idle_since: float | None = None
    while True:
        if _active_session_count() > 0:
            idle_since = None
        else:
            now = time.monotonic()
            if idle_since is None:
                idle_since = now
            elif now - idle_since >= disconnect_grace_sec:
                return
        time.sleep(poll_interval_sec)


def _open_when_ready(
    port: int,
    prefer_app_window: bool,
    port_file: Path,
    auto_exit: bool = True,
) -> None:
    if prefer_app_window:
        _edge_app_profile_dir()
    url = f"http://{HOST}:{port}"
    for _ in range(600):
        if _is_streamlit_alive(port):
            break
        time.sleep(0.05)
    else:
        return
    _open_ui(url, prefer_app_window=prefer_app_window)
    if auto_exit:
        _wait_for_ui_close()
        _shutdown_server(port_file, port)


def main() -> None:
    os.chdir(_constants.APP_DIR)
    port_file = _constants.APP_DIR / ".server_port"

    argv = set(sys.argv[1:])
    headless = "--headless" in argv
    prefer_app_window = "--browser" not in argv
    auto_exit = "--no-auto-exit" not in argv

    active_port = _read_active_instance_port(port_file)
    if active_port is not None:
        if not headless:
            _open_ui(f"http://{HOST}:{active_port}", prefer_app_window=prefer_app_window)
        return

    _configure_console_utf8()

    (_constants.APP_DIR / "payslips").mkdir(parents=True, exist_ok=True)
    db_file = _constants.APP_DIR / "payslip_history.db"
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
            args=(port, prefer_app_window, port_file, auto_exit),
            daemon=True,
        ).start()

    from streamlit import config as _st_config
    from streamlit.web import bootstrap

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


def _report_fatal_error(exc: BaseException, headless: bool) -> None:
    """Persist startup traceback and alert the user so console crashes never vanish silently."""
    tb = traceback.format_exc()
    log_path = _constants.APP_DIR / "launcher_error.log"
    try:
        log_path.write_text(tb, encoding="utf-8")
    except OSError:
        pass
    if sys.stderr is not None:
        print(f"\n[LỖI KHỞI ĐỘNG] {exc}\n{tb}", file=sys.stderr, flush=True)
    if sys.platform == "win32" and not headless:
        try:
            import ctypes

            msg = (
                "Không thể khởi động ứng dụng Phiếu lương Trần Lê.\n\n"
                f"Lỗi: {exc}\n"
                f"Chi tiết đã lưu tại:\n{log_path}"
            )
            ctypes.windll.user32.MessageBoxW(None, msg, "Lỗi khởi động — Phiếu lương Trần Lê", 0x10)
        except Exception:
            pass


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        pass
    except Exception as exc:
        _report_fatal_error(exc, headless="--headless" in set(sys.argv[1:]))
        sys.exit(1)
