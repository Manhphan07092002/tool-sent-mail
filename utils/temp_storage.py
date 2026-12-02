"""Temporary directory lifecycle and ZIP packaging helpers."""

from __future__ import annotations

import atexit
import io
import shutil
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Iterable

_ACTIVE_TEMP_DIRS: set[str] = set()


def cleanup_old_temp_dirs(max_age_hours: float = 24.0) -> bool:
    """Clean up temporary payslip directories older than max_age_hours."""
    try:
        temp_base = Path(tempfile.gettempdir())
        now = datetime.now()
        for temp_dir in temp_base.glob("payslip_*"):
            if temp_dir.is_dir():
                try:
                    age_hours = (now - datetime.fromtimestamp(temp_dir.stat().st_mtime)).total_seconds() / 3600
                    if age_hours > max_age_hours:
                        shutil.rmtree(temp_dir, ignore_errors=True)
                except (OSError, PermissionError):
                    pass
    except Exception:
        pass
    return True


def make_temp_dir() -> str:
    """Create a tracked temporary directory prefixed with payslip_."""
    path = tempfile.mkdtemp(prefix="payslip_")
    _ACTIVE_TEMP_DIRS.add(path)
    return path


def cleanup_temp_dir(temp_dir_path: str | None) -> None:
    """Remove a tracked temporary directory if it resides under the OS temp root."""
    if temp_dir_path:
        _ACTIVE_TEMP_DIRS.discard(str(temp_dir_path))
        p = Path(temp_dir_path)
        if p.exists() and p.parent.resolve() == Path(tempfile.gettempdir()).resolve():
            shutil.rmtree(p, ignore_errors=True)


@atexit.register
def _cleanup_on_exit() -> None:
    for td in list(_ACTIVE_TEMP_DIRS):
        cleanup_temp_dir(td)


def build_zip_bytes(pdf_paths: Iterable[str | Path]) -> bytes:
    """Bundle existing PDF file paths into an in-memory ZIP archive."""
    existing = [Path(p) for p in pdf_paths if p and Path(p).exists()]
    if not existing:
        return b""
    buf = io.BytesIO()
    seen: dict[str, int] = {}
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for pdf_file in existing:
            name = pdf_file.name
            count = seen.get(name, 0) + 1
            seen[name] = count
            arcname = name if count == 1 else f"{pdf_file.stem}_{count}{pdf_file.suffix}"
            zf.write(pdf_file, arcname=arcname)
    return buf.getvalue()
