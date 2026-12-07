"""Local SQLite database for payslip password lookup, duplicate-send guard, and usage activity logs."""

import json
import re
import sqlite3
import tempfile
import unicodedata
from contextlib import closing
from datetime import datetime
from pathlib import Path
from typing import Iterable, List, Optional, Set

import pandas as pd

from config.constants import APP_DIR, BUNDLE_DIR

DEFAULT_DB_PATH = APP_DIR / "payslip_history.db"
DEFAULT_CONTACTS_PATH = BUNDLE_DIR / "templates" / "default_contacts.json"

DISPATCH_MODE_LABELS = {
    "live": "Gửi thật",
    "dry_run": "Chạy thử PDF",
    "test": "Gửi mail thử",
}

_INITIALIZED_CTIMES: dict[Path, int] = {}


def normalize_period_key(period: str) -> str:
    """Normalize a payroll period label (NFC, collapsed spaces, uppercase) for reliable matching."""
    txt = unicodedata.normalize("NFC", str(period or "")).strip()
    return re.sub(r"\s+", " ", txt).upper()


def _vn_fold(val: str) -> str:
    return unicodedata.normalize("NFC", str(val or "")).casefold()


def _vn_strip_accents(val: str) -> str:
    raw = str(val or "").replace("đ", "d").replace("Đ", "D")
    decomposed = unicodedata.normalize("NFKD", raw)
    return "".join(c for c in decomposed if not unicodedata.combining(c)).casefold()


def _vn_match(haystack: str, needle_fold: str, needle_ascii: str) -> bool:
    if not needle_fold:
        return True
    if needle_fold in _vn_fold(haystack):
        return True
    return bool(needle_ascii) and (needle_ascii in _vn_strip_accents(haystack))


def vn_matches(haystack: str, query: str) -> bool:
    """Case- and Vietnamese-accent-insensitive substring check."""
    q = query.strip()
    return True if not q else _vn_match(haystack, _vn_fold(q), _vn_strip_accents(q))


def _connect(db_path: Path) -> sqlite3.Connection:
    Path(db_path).parent.mkdir(parents=True, exist_ok=True)
    return sqlite3.connect(db_path, timeout=10)


def _resolve_db_path(db_path: Optional[Path]) -> Path:
    return (Path(db_path) if db_path is not None else Path(DEFAULT_DB_PATH)).resolve()


def init_db(db_path: Optional[Path] = None) -> Path:
    """Ensure SQLite database file, schema migrations, and indexes exist."""
    target = _resolve_db_path(db_path)
    with closing(_connect(target)) as conn, conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS send_history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                payroll_period TEXT NOT NULL,
                period_key TEXT NOT NULL DEFAULT '',
                emp_no TEXT NOT NULL,
                name TEXT NOT NULL,
                email TEXT NOT NULL,
                net_pay REAL NOT NULL,
                pdf_password TEXT NOT NULL,
                dispatch_mode TEXT NOT NULL DEFAULT 'live',
                status TEXT NOT NULL DEFAULT 'Đã gửi',
                detail TEXT NOT NULL DEFAULT '',
                sent_at TEXT NOT NULL
            )
            """
        )
        existing_cols = {r[1] for r in conn.execute("PRAGMA table_info(send_history)").fetchall()}
        for col_name, col_def in (
            ("period_key", "TEXT NOT NULL DEFAULT ''"),
            ("dispatch_mode", "TEXT NOT NULL DEFAULT 'live'"),
            ("status", "TEXT NOT NULL DEFAULT 'Đã gửi'"),
            ("detail", "TEXT NOT NULL DEFAULT ''"),
        ):
            if col_name not in existing_cols:
                conn.execute(f"ALTER TABLE send_history ADD COLUMN {col_name} {col_def}")

        missing_keys = conn.execute(
            "SELECT id, payroll_period FROM send_history WHERE period_key = '' OR period_key IS NULL"
        ).fetchall()
        if missing_keys:
            conn.executemany(
                "UPDATE send_history SET period_key = ? WHERE id = ?",
                [(normalize_period_key(p), row_id) for row_id, p in missing_keys],
            )

        conn.execute(
            "CREATE INDEX IF NOT EXISTS idx_history_period_email "
            "ON send_history (payroll_period, email)"
        )
        conn.execute(
            "CREATE INDEX IF NOT EXISTS idx_history_period_key_email "
            "ON send_history (period_key, email)"
        )
        conn.execute(
            "CREATE INDEX IF NOT EXISTS idx_history_mode_status "
            "ON send_history (dispatch_mode, status)"
        )

        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS activity_logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                action_type TEXT NOT NULL,
                payroll_period TEXT NOT NULL DEFAULT '',
                summary TEXT NOT NULL,
                detail TEXT NOT NULL DEFAULT '',
                status TEXT NOT NULL DEFAULT 'Thành công',
                created_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            "CREATE INDEX IF NOT EXISTS idx_activity_action_created "
            "ON activity_logs (action_type, id DESC)"
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS company_contacts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                emp_no TEXT NOT NULL DEFAULT '',
                name TEXT NOT NULL DEFAULT '',
                department TEXT NOT NULL DEFAULT '',
                email TEXT NOT NULL UNIQUE,
                updated_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS app_meta (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            )
            """
        )

    try:
        _INITIALIZED_CTIMES[target] = target.stat().st_ctime_ns
    except OSError:
        pass
    return target


def _ensure_db(db_path: Optional[Path] = None, *, create_if_missing: bool = True) -> Optional[Path]:
    """Run init_db only once per DB file creation lifecycle."""
    target = _resolve_db_path(db_path)
    try:
        ctime_ns = target.stat().st_ctime_ns
    except OSError:
        return init_db(target) if create_if_missing else None
    if _INITIALIZED_CTIMES.get(target) != ctime_ns:
        return init_db(target)
    return target


def record_sent(
    payroll_period: str,
    emp_no: str,
    name: str,
    email: str,
    net_pay: float,
    pdf_password: str = "",
    db_path: Optional[Path] = None,
    *,
    dispatch_mode: str = "live",
    status: str = "Đã gửi",
    detail: str = "",
) -> None:
    """Save a generated payslip record (live send, test send, or dry-run PDF) and its PDF password."""
    target = _ensure_db(db_path, create_if_missing=True)
    clean_period = unicodedata.normalize("NFC", str(payroll_period or "")).strip()
    p_key = normalize_period_key(clean_period)
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    mode_clean = str(dispatch_mode or "live").strip() or "live"
    status_clean = unicodedata.normalize("NFC", str(status or "Đã gửi")).strip() or "Đã gửi"
    detail_clean = unicodedata.normalize("NFC", str(detail or "")).strip()

    try:
        net_val = 0.0 if net_pay is None else float(net_pay)
        if net_val != net_val:
            net_val = 0.0
    except (TypeError, ValueError):
        net_val = 0.0

    with closing(_connect(target)) as conn, conn:
        conn.execute(
            """
            INSERT INTO send_history (
                payroll_period, period_key, emp_no, name, email,
                net_pay, pdf_password, dispatch_mode, status, detail, sent_at
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                clean_period,
                p_key,
                unicodedata.normalize("NFC", str(emp_no or "")).strip(),
                unicodedata.normalize("NFC", str(name or "")).strip(),
                str(email or "").strip().lower(),
                net_val,
                str(pdf_password or "").strip(),
                mode_clean,
                status_clean,
                detail_clean,
                now_str,
            ),
        )


def log_activity(
    action_type: str,
    summary: str,
    *,
    payroll_period: str = "",
    detail: str = "",
    status: str = "Thành công",
    db_path: Optional[Path] = None,
) -> None:
    """Append an application usage event to activity_logs."""
    target = _ensure_db(db_path, create_if_missing=True)
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with closing(_connect(target)) as conn, conn:
        conn.execute(
            """
            INSERT INTO activity_logs (
                action_type, payroll_period, summary, detail, status, created_at
            )
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                unicodedata.normalize("NFC", str(action_type or "")).strip(),
                unicodedata.normalize("NFC", str(payroll_period or "")).strip(),
                unicodedata.normalize("NFC", str(summary or "")).strip(),
                unicodedata.normalize("NFC", str(detail or "")).strip(),
                unicodedata.normalize("NFC", str(status or "Thành công")).strip(),
                now_str,
            ),
        )


def get_sent_emails_for_period(payroll_period: str, db_path: Optional[Path] = None) -> Set[str]:
    """Return emails already sent officially (live + Đã gửi) for duplicate-send protection."""
    target = _ensure_db(db_path, create_if_missing=False)
    if target is None:
        return set()
    p_key = normalize_period_key(payroll_period)
    if not p_key:
        return set()
    with closing(_connect(target)) as conn:
        rows = conn.execute(
            """
            SELECT DISTINCT lower(email)
            FROM send_history
            WHERE period_key = ? AND dispatch_mode = 'live' AND status = 'Đã gửi'
            """,
            (p_key,),
        ).fetchall()
    return {r[0] for r in rows if r[0]}


def list_history_periods(db_path: Optional[Path] = None) -> List[str]:
    """Return distinct payroll period labels ordered from newest to oldest."""
    target = _ensure_db(db_path, create_if_missing=False)
    if target is None:
        return []
    with closing(_connect(target)) as conn:
        rows = conn.execute(
            """
            SELECT payroll_period
            FROM send_history
            WHERE payroll_period != ''
            GROUP BY period_key
            ORDER BY MAX(id) DESC
            """
        ).fetchall()
    return [r[0] for r in rows if r[0]]


def query_history(
    search: str = "",
    limit: int = 300,
    db_path: Optional[Path] = None,
    *,
    period: str = "",
    mode: str = "",
    status: str = "",
    include_id: bool = False,
) -> pd.DataFrame:
    base_cols = [
        "payroll_period",
        "dispatch_mode",
        "emp_no",
        "name",
        "email",
        "net_pay",
        "pdf_password",
        "status",
        "detail",
        "sent_at",
    ]
    out_cols = (["id"] + base_cols) if include_id else base_cols
    target = _ensure_db(db_path, create_if_missing=False)
    if target is None:
        return pd.DataFrame(columns=out_cols)

    p_key = normalize_period_key(period) if period.strip() else ""
    mode_clean = mode.strip()
    status_clean = unicodedata.normalize("NFC", status.strip()) if status.strip() else ""
    kw_raw = search.strip()
    kw_fold = _vn_fold(kw_raw)
    kw_ascii = _vn_strip_accents(kw_raw)

    with closing(_connect(target)) as conn:
        conn.create_function("vn_contains", 1, lambda hay: _vn_match(hay, kw_fold, kw_ascii))
        clauses = []
        params: list = []
        if p_key:
            clauses.append("period_key = ?")
            params.append(p_key)
        if mode_clean:
            clauses.append("dispatch_mode = ?")
            params.append(mode_clean)
        if status_clean:
            clauses.append("status = ?")
            params.append(status_clean)
        if kw_fold:
            clauses.append(
                "(vn_contains(payroll_period) OR vn_contains(emp_no) "
                "OR vn_contains(name) OR vn_contains(email) OR vn_contains(detail))"
            )

        where_sql = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        select_cols = "id, " + ", ".join(base_cols) if include_id else ", ".join(base_cols)
        params.append(int(limit))
        rows = conn.execute(
            f"SELECT {select_cols} FROM send_history {where_sql} ORDER BY id DESC LIMIT ?",
            params,
        ).fetchall()
    return pd.DataFrame(rows, columns=out_cols)


def list_activity_types(db_path: Optional[Path] = None) -> List[str]:
    """Return distinct activity action types recorded in the database."""
    target = _ensure_db(db_path, create_if_missing=False)
    if target is None:
        return []
    with closing(_connect(target)) as conn:
        rows = conn.execute(
            "SELECT DISTINCT action_type FROM activity_logs WHERE action_type != '' ORDER BY action_type ASC"
        ).fetchall()
    return [r[0] for r in rows if r[0]]


def query_activity_logs(
    search: str = "",
    *,
    action_type: str = "",
    limit: int = 300,
    db_path: Optional[Path] = None,
) -> pd.DataFrame:
    cols = ["created_at", "action_type", "payroll_period", "summary", "detail", "status"]
    target = _ensure_db(db_path, create_if_missing=False)
    if target is None:
        return pd.DataFrame(columns=cols)

    act_clean = action_type.strip()
    kw_raw = search.strip()
    kw_fold = _vn_fold(kw_raw)
    kw_ascii = _vn_strip_accents(kw_raw)

    with closing(_connect(target)) as conn:
        conn.create_function("vn_contains", 1, lambda hay: _vn_match(hay, kw_fold, kw_ascii))
        clauses = []
        params: list = []
        if act_clean:
            clauses.append("action_type = ?")
            params.append(act_clean)
        if kw_fold:
            clauses.append(
                "(vn_contains(action_type) OR vn_contains(payroll_period) "
                "OR vn_contains(summary) OR vn_contains(detail) OR vn_contains(status))"
            )
        where_sql = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        params.append(int(limit))
        rows = conn.execute(
            f"SELECT {', '.join(cols)} FROM activity_logs {where_sql} ORDER BY id DESC LIMIT ?",
            params,
        ).fetchall()
    return pd.DataFrame(rows, columns=cols)


def unlock_history_records(
    record_ids: Iterable[int],
    db_path: Optional[Path] = None,
) -> int:
    """Unlock live sent records for resending while preserving their original PDF passwords in history."""
    target = _ensure_db(db_path, create_if_missing=False)
    ids = [int(i) for i in (record_ids or [])]
    if target is None or not ids:
        return 0
    placeholders = ",".join("?" for _ in ids)
    with closing(_connect(target)) as conn, conn:
        cur = conn.execute(
            f"UPDATE send_history SET status = 'Đã gỡ khóa (cho gửi lại)' "
            f"WHERE id IN ({placeholders}) AND dispatch_mode = 'live' AND status = 'Đã gửi'",
            ids,
        )
        return int(cur.rowcount or 0)


def export_db_bytes(db_path: Optional[Path] = None) -> bytes:
    """Create a transactionally consistent binary snapshot using SQLite's online backup API."""
    target = _ensure_db(db_path, create_if_missing=False)
    if target is None or not target.is_file():
        return b""
    with tempfile.NamedTemporaryFile(suffix=".db", delete=False) as tmp:
        tmp_path = Path(tmp.name)
    try:
        with closing(_connect(target)) as src, closing(sqlite3.connect(tmp_path)) as dst:
            src.backup(dst)
        return tmp_path.read_bytes()
    finally:
        tmp_path.unlink(missing_ok=True)


def get_db_stats(db_path: Optional[Path] = None) -> dict:
    """Return summary counts, modification timestamp, and resolved file location for the SQLite DB."""
    target = _ensure_db(db_path, create_if_missing=True)
    with closing(_connect(target)) as conn:
        total_records, live_sent, pwd_count = conn.execute(
            """
            SELECT
                COUNT(*),
                COALESCE(SUM(CASE WHEN dispatch_mode = 'live' AND status = 'Đã gửi' THEN 1 ELSE 0 END), 0),
                COALESCE(SUM(CASE WHEN pdf_password != '' THEN 1 ELSE 0 END), 0)
            FROM send_history
            """
        ).fetchone()
        act_count = conn.execute("SELECT COUNT(*) FROM activity_logs").fetchone()[0]
    try:
        mtime_ns = target.stat().st_mtime_ns
    except OSError:
        mtime_ns = 0
    return {
        "db_path": str(target),
        "mtime_ns": int(mtime_ns),
        "total_records": int(total_records),
        "live_sent_count": int(live_sent),
        "password_count": int(pwd_count),
        "activity_count": int(act_count),
    }


def upsert_company_contacts(rows: Iterable[dict], db_path: Optional[Path] = None) -> int:
    """Insert or update company directory contacts keyed by lowercase email."""
    target = _ensure_db(db_path, create_if_missing=True)
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    payload = []
    for rec in rows or ():
        mail = str(rec.get("Email") or rec.get("email") or "").strip().lower()
        if not mail or "@" not in mail:
            continue
        emp_no = str(rec.get("EmployeeNumber") or rec.get("emp_no") or "").strip()
        name = str(rec.get("Name") or rec.get("name") or "").strip() or mail.split("@")[0]
        dept = str(rec.get("Department") or rec.get("department") or "").strip()
        payload.append((emp_no, name, dept, mail, now_str))
    if not payload:
        return 0
    with closing(_connect(target)) as conn, conn:
        conn.executemany(
            """
            INSERT INTO company_contacts (emp_no, name, department, email, updated_at)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(email) DO UPDATE SET
                emp_no = CASE WHEN excluded.emp_no != '' THEN excluded.emp_no ELSE company_contacts.emp_no END,
                name = CASE WHEN excluded.name != '' THEN excluded.name ELSE company_contacts.name END,
                department = CASE WHEN excluded.department != '' THEN excluded.department ELSE company_contacts.department END,
                updated_at = excluded.updated_at
            """,
            payload,
        )
    return len(payload)


def seed_default_contacts(
    db_path: Optional[Path] = None,
    seed_path: Optional[Path] = None,
) -> int:
    """Seed company_contacts once from bundled default_contacts.json on fresh installs."""
    target = _ensure_db(db_path, create_if_missing=True)
    with closing(_connect(target)) as conn:
        already_seeded = conn.execute(
            "SELECT 1 FROM app_meta WHERE key = 'default_contacts_seeded'"
        ).fetchone()
        if already_seeded:
            return 0
        existing_count = int(conn.execute("SELECT COUNT(*) FROM company_contacts").fetchone()[0])

    if existing_count > 0:
        with closing(_connect(target)) as conn, conn:
            conn.execute(
                "INSERT OR REPLACE INTO app_meta (key, value) VALUES ('default_contacts_seeded', '1')"
            )
        return 0

    src = Path(seed_path) if seed_path is not None else Path(DEFAULT_CONTACTS_PATH)
    if not src.is_file():
        return 0
    try:
        records = json.loads(src.read_text(encoding="utf-8"))
    except Exception:
        return 0
    if not isinstance(records, list) or not records:
        return 0

    inserted = upsert_company_contacts(records, db_path=target)
    with closing(_connect(target)) as conn, conn:
        conn.execute(
            "INSERT OR REPLACE INTO app_meta (key, value) VALUES ('default_contacts_seeded', '1')"
        )
    return inserted


def update_company_contacts(rows: Iterable[dict], db_path: Optional[Path] = None) -> int:
    """Update existing company_contacts rows by id."""
    target = _ensure_db(db_path, create_if_missing=False)
    if target is None:
        return 0
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    updated = 0
    with closing(_connect(target)) as conn, conn:
        for rec in rows or ():
            cid = rec.get("id")
            mail = str(rec.get("Email") or "").strip().lower()
            if cid is None or not mail or "@" not in mail:
                continue
            cur = conn.execute(
                """
                UPDATE company_contacts
                SET emp_no = ?, name = ?, department = ?, email = ?, updated_at = ?
                WHERE id = ?
                """,
                (
                    str(rec.get("EmployeeNumber") or "").strip(),
                    str(rec.get("Name") or "").strip() or mail.split("@")[0],
                    str(rec.get("Department") or "").strip(),
                    mail,
                    now_str,
                    int(cid),
                ),
            )
            updated += int(cur.rowcount or 0)
    return updated


def delete_company_contacts(contact_ids: Iterable[int], db_path: Optional[Path] = None) -> int:
    """Delete company directory entries by row id."""
    target = _ensure_db(db_path, create_if_missing=False)
    ids = [int(i) for i in (contact_ids or [])]
    if target is None or not ids:
        return 0
    placeholders = ",".join("?" for _ in ids)
    with closing(_connect(target)) as conn, conn:
        cur = conn.execute(f"DELETE FROM company_contacts WHERE id IN ({placeholders})", ids)
        return int(cur.rowcount or 0)


def replace_contact_email(old_email: str, new_email: str, db_path: Optional[Path] = None) -> int:
    """Replace an outdated email in company_contacts without violating UNIQUE(email)."""
    target = _ensure_db(db_path, create_if_missing=False)
    old_m = str(old_email or "").strip().lower()
    new_m = str(new_email or "").strip().lower()
    if target is None or not old_m or not new_m or old_m == new_m or "@" not in new_m:
        return 0
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with closing(_connect(target)) as conn, conn:
        if conn.execute("SELECT 1 FROM company_contacts WHERE lower(email) = ?", (new_m,)).fetchone():
            cur = conn.execute("DELETE FROM company_contacts WHERE lower(email) = ?", (old_m,))
            return int(cur.rowcount or 0)
        cur = conn.execute(
            "UPDATE company_contacts SET email = ?, updated_at = ? WHERE lower(email) = ?",
            (new_m, now_str, old_m),
        )
        return int(cur.rowcount or 0)


def list_known_contacts(db_path: Optional[Path] = None) -> pd.DataFrame:
    """Return company directory contacts (falls back to send_history if directory is empty)."""
    cols = ["id", "EmployeeNumber", "Name", "Department", "Email"]
    target = _ensure_db(db_path, create_if_missing=False)
    if target is None:
        return pd.DataFrame(columns=cols)
    with closing(_connect(target)) as conn:
        dir_rows = conn.execute(
            "SELECT id, emp_no, name, department, email FROM company_contacts ORDER BY id ASC"
        ).fetchall()
        if dir_rows:
            return pd.DataFrame(dir_rows, columns=cols)

        hist_rows = conn.execute(
            "SELECT emp_no, name, email FROM send_history WHERE email != '' ORDER BY id DESC"
        ).fetchall()
    seen: set[str] = set()
    records = []
    for emp_no, name, email in hist_rows:
        clean_mail = str(email or "").strip()
        key = clean_mail.lower()
        if not key or key in seen:
            continue
        seen.add(key)
        records.append({
            "id": None,
            "EmployeeNumber": str(emp_no or "").strip(),
            "Name": str(name or "").strip() or clean_mail.split("@")[0],
            "Department": "",
            "Email": clean_mail,
        })
    return pd.DataFrame(records, columns=cols)
