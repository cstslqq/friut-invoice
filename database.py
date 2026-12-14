# database.py
import os
import sqlite3
import threading
from datetime import datetime, timedelta
from pathlib import Path


DB_PATH = None
_db_lock = threading.Lock()
_conn = None


def get_db_path() -> Path:
    """延迟获取本地数据库路径：优先 %AppData%/FruitInvoice/data.db，失败回退用户目录"""
    global DB_PATH
    if DB_PATH is not None:
        return DB_PATH

    candidates = []
    appdata = os.getenv("APPDATA")
    if appdata:
        candidates.append(Path(appdata) / "FruitInvoice")
    candidates.append(Path.home() / ".FruitInvoice")

    last_err = None
    for base in candidates:
        try:
            base.mkdir(parents=True, exist_ok=True)
            DB_PATH = base / "data.db"
            return DB_PATH
        except Exception as e:
            last_err = e

    raise RuntimeError(f"无法创建数据库目录: {last_err}")


def get_conn():
    global _conn
    if _conn is None:
        db_path = get_db_path()
        _conn = sqlite3.connect(str(db_path), check_same_thread=False, timeout=10)
        _conn.row_factory = sqlite3.Row
        _conn.execute("PRAGMA journal_mode=WAL;")
        _conn.execute("PRAGMA synchronous=NORMAL;")
        _conn.execute("PRAGMA temp_store=MEMORY;")
    return _conn


def init_db():
    """初始化表结构与索引，并执行自动清理"""
    global _conn
    try:
        with _db_lock:
            conn = get_conn()
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS invoices (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    invoice_no TEXT,
                    invoice_date TEXT,
                    amount REAL,
                    amount_str TEXT,
                    tax_no TEXT,
                    details TEXT,
                    filename TEXT,
                    image_path TEXT,
                    recognized_at TEXT,
                    is_low_conf INTEGER DEFAULT 0
                )
                """
            )
            conn.execute("CREATE INDEX IF NOT EXISTS idx_invoices_no ON invoices(invoice_no)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_invoices_time ON invoices(recognized_at)")
            conn.commit()
        # 自动清理：默认清理 365 天前的历史记录，防止数据库无限膨胀
        cleanup_older_than(365, auto=True)
    except Exception:
        # 初始化失败时清理连接，避免后续复用坏连接
        with _db_lock:
            try:
                if _conn is not None:
                    _conn.close()
            except Exception:
                pass
            _conn = None
        raise


def _to_float(amount_str: str):
    try:
        return float(str(amount_str).replace(",", "").strip())
    except Exception:
        return None


def exists_invoice(invoice_no: str) -> bool:
    """查询该发票号码是否在历史库中已存在"""
    clean_no = str(invoice_no).replace(" [⚠️长度异常]", "").strip()
    if not clean_no:
        return False
    with _db_lock:
        conn = get_conn()
        cur = conn.execute(
            "SELECT 1 FROM invoices WHERE invoice_no = ? LIMIT 1",
            (clean_no,),
        )
        return cur.fetchone() is not None


def insert_invoice(
    invoice_no: str,
    invoice_date: str,
    amount_str: str,
    tax_no: str,
    details: str,
    filename: str,
    image_path: str,
    is_low_conf: bool = False,
):
    """写入一条识别记录"""
    clean_no = str(invoice_no).replace(" [⚠️长度异常]", "").strip()
    amount_val = _to_float(amount_str)
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with _db_lock:
        conn = get_conn()
        conn.execute(
            """
            INSERT INTO invoices
            (invoice_no, invoice_date, amount, amount_str, tax_no, details,
             filename, image_path, recognized_at, is_low_conf)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                clean_no,
                invoice_date,
                amount_val,
                str(amount_str),
                tax_no,
                details,
                filename,
                image_path,
                now_str,
                1 if is_low_conf else 0,
            ),
        )
        conn.commit()


def search_records(
    invoice_no: str = "",
    date_str: str = "",
    amount_str: str = "",
    limit: int = 2000,
):
    """按条件搜索历史记录"""
    sql = "SELECT * FROM invoices WHERE 1=1"
    params = []

    if invoice_no.strip():
        sql += " AND invoice_no LIKE ?"
        params.append(f"%{invoice_no.strip()}%")

    if date_str.strip():
        sql += " AND (invoice_date LIKE ? OR recognized_at LIKE ?)"
        params.extend([f"%{date_str.strip()}%", f"%{date_str.strip()}%"])

    if amount_str.strip():
        sql += " AND (amount_str LIKE ? OR CAST(amount AS TEXT) LIKE ?)"
        params.extend([f"%{amount_str.strip()}%", f"%{amount_str.strip()}%"])

    sql += " ORDER BY id DESC LIMIT ?"
    params.append(limit)

    with _db_lock:
        conn = get_conn()
        cur = conn.execute(sql, params)
        return [dict(row) for row in cur.fetchall()]


def delete_records_by_ids(ids):
    if not ids:
        return 0
    placeholders = ",".join("?" for _ in ids)
    with _db_lock:
        conn = get_conn()
        cur = conn.execute(f"DELETE FROM invoices WHERE id IN ({placeholders})", ids)
        conn.commit()
        return cur.rowcount


def cleanup_older_than(days: int, auto: bool = False) -> int:
    if days <= 0:
        return 0
    cutoff = (datetime.now() - timedelta(days=days)).strftime("%Y-%m-%d %H:%M:%S")
    with _db_lock:
        conn = get_conn()
        cur = conn.execute("DELETE FROM invoices WHERE recognized_at < ?", (cutoff,))
        conn.commit()
        deleted = cur.rowcount
    if deleted > 0:
        vacuum_db(compact=not auto)
    return deleted


def cleanup_all() -> int:
    with _db_lock:
        conn = get_conn()
        cur = conn.execute("DELETE FROM invoices")
        conn.commit()
        deleted = cur.rowcount
    vacuum_db(compact=True)
    return deleted


def vacuum_db(compact: bool = False):
    with _db_lock:
        conn = get_conn()
        try:
            if compact:
                conn.execute("VACUUM")
            else:
                conn.execute("PRAGMA wal_checkpoint(TRUNCATE)")
        except Exception:
            pass


def get_count() -> int:
    with _db_lock:
        conn = get_conn()
        cur = conn.execute("SELECT COUNT(*) FROM invoices")
        row = cur.fetchone()
        return row[0] if row else 0