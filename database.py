# database.py
import os
import json
import sqlite3
import shutil
import threading
from datetime import datetime, timedelta
from pathlib import Path


DB_PATH = None
_db_lock = threading.Lock()
_conn = None

REVIEW_STATUSES = ("未复核", "已复核", "存疑")

# 允许通过 update_invoice_field 更新的字段白名单
_UPDATEABLE_FIELDS = {
    "invoice_no", "invoice_date", "amount", "amount_str", "tax_no",
    "details", "invoice_type", "invoice_code", "seller_name",
    "category", "review_status", "is_low_conf", "amount_suspicious",
    "field_scores",
}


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


def init_db(skip_cleanup: bool = False):
    """初始化表结构与索引，并执行自动清理；幂等迁移 v1.3.1/v1.3.2 新列"""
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

            # ===== v1.3.1 + v1.3.2 幂等迁移 =====
            cols = [row[1] for row in conn.execute("PRAGMA table_info(invoices)").fetchall()]
            migrations = [
                ("review_status",     "TEXT DEFAULT '未复核'"),
                ("invoice_type",      "TEXT DEFAULT ''"),
                ("invoice_code",      "TEXT DEFAULT ''"),
                ("seller_name",       "TEXT DEFAULT ''"),
                ("category",          "TEXT DEFAULT ''"),
                ("field_scores",      "TEXT DEFAULT ''"),
                ("amount_suspicious", "INTEGER DEFAULT 0"),
            ]
            for col, ddl in migrations:
                if col not in cols:
                    conn.execute(f"ALTER TABLE invoices ADD COLUMN {col} {ddl}")

            if "review_status" not in cols:
                conn.execute(
                    "UPDATE invoices SET review_status = '未复核' WHERE review_status IS NULL"
                )
            conn.commit()

        if not skip_cleanup:
            cleanup_older_than(365, auto=True)
    except Exception:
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


def load_existing_invoice_nos() -> set:
    """v1.3.2 P5：批量识别前预加载已有发票号集合"""
    with _db_lock:
        conn = get_conn()
        cur = conn.execute(
            "SELECT DISTINCT invoice_no FROM invoices "
            "WHERE invoice_no IS NOT NULL AND invoice_no != ''"
        )
        return {row[0] for row in cur.fetchall()}


def insert_invoice(
    invoice_no: str,
    invoice_date: str,
    amount_str: str,
    tax_no: str,
    details: str,
    filename: str,
    image_path: str,
    is_low_conf: bool = False,
    review_status: str = "未复核",
    invoice_type: str = "",
    invoice_code: str = "",
    seller_name: str = "",
    category: str = "",
    field_scores_json: str = "",
    amount_suspicious: int = 0,
):
    clean_no = str(invoice_no).replace(" [⚠️长度异常]", "").strip()
    amount_val = _to_float(amount_str)
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with _db_lock:
        conn = get_conn()
        cur = conn.execute(
            """
            INSERT INTO invoices
            (invoice_no, invoice_date, amount, amount_str, tax_no, details,
             filename, image_path, recognized_at, is_low_conf, review_status,
             invoice_type, invoice_code, seller_name, category,
             field_scores, amount_suspicious)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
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
                review_status if review_status in REVIEW_STATUSES else "未复核",
                invoice_type,
                invoice_code,
                seller_name,
                category,
                field_scores_json,
                int(amount_suspicious),
            ),
        )
        conn.commit()
        return cur.lastrowid


def insert_invoices_batch(items) -> list:
    """v1.3.2 P4（备用）：items 为 dict 列表，批量插入返回 id 列表"""
    if not items:
        return []
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with _db_lock:
        conn = get_conn()
        ids = []
        try:
            conn.execute("BEGIN")
            for item in items:
                clean_no = str(item.get("invoice_no", "")).replace(" [⚠️长度异常]", "").strip()
                amount_str = item.get("amount_str", "")
                cur = conn.execute(
                    """
                    INSERT INTO invoices
                    (invoice_no, invoice_date, amount, amount_str, tax_no, details,
                     filename, image_path, recognized_at, is_low_conf, review_status,
                     invoice_type, invoice_code, seller_name, category,
                     field_scores, amount_suspicious)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        clean_no,
                        item.get("invoice_date", ""),
                        _to_float(amount_str),
                        str(amount_str),
                        item.get("tax_no", ""),
                        item.get("details", ""),
                        item.get("filename", ""),
                        item.get("image_path", ""),
                        now_str,
                        1 if item.get("is_low_conf") else 0,
                        item.get("review_status", "未复核"),
                        item.get("invoice_type", ""),
                        item.get("invoice_code", ""),
                        item.get("seller_name", ""),
                        item.get("category", ""),
                        item.get("field_scores_json", ""),
                        int(item.get("amount_suspicious", 0)),
                    ),
                )
                ids.append(cur.lastrowid)
            conn.commit()
            return ids
        except Exception:
            conn.rollback()
            raise


def update_invoice_field(invoice_id, field: str, value) -> bool:
    """v1.3.2：按字段名更新一条记录的单个字段（白名单校验）"""
    if field not in _UPDATEABLE_FIELDS:
        return False
    if invoice_id is None:
        return False
    with _db_lock:
        conn = get_conn()
        cur = conn.execute(
            f"UPDATE invoices SET {field} = ? WHERE id = ?",
            (value, invoice_id),
        )
        conn.commit()
        return cur.rowcount > 0


def update_review_status(invoice_id, status: str) -> bool:
    if status not in REVIEW_STATUSES:
        return False
    return update_invoice_field(invoice_id, "review_status", status)


def search_records(
    invoice_no: str = "",
    date_str: str = "",
    amount_str: str = "",
    limit: int = 2000,
):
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


# ===================== 备份 / 恢复 =====================
def backup_database(dst_path: str) -> Path:
    dst = Path(dst_path)
    dst.parent.mkdir(parents=True, exist_ok=True)
    with _db_lock:
        conn = get_conn()
        try:
            conn.execute("PRAGMA wal_checkpoint(TRUNCATE)")
        except Exception:
            pass
    src = get_db_path()
    shutil.copy2(str(src), str(dst))
    return dst


def _validate_sqlite_file(path: Path) -> None:
    try:
        test = sqlite3.connect(str(path))
        try:
            test.execute("SELECT 1 FROM sqlite_master LIMIT 1").fetchone()
        finally:
            test.close()
    except Exception as e:
        raise ValueError(f"不是有效的 SQLite 数据库文件：{e}")


def restore_database(src_path: str) -> None:
    global _conn
    src = Path(src_path)
    if not src.exists():
        raise FileNotFoundError(f"备份文件不存在：{src_path}")
    _validate_sqlite_file(src)

    dst_path = get_db_path()
    with _db_lock:
        if _conn is not None:
            try:
                _conn.close()
            except Exception:
                pass
            _conn = None
        for suffix in ("", "-wal", "-shm", "-journal"):
            p = Path(str(dst_path) + suffix)
            if p.exists():
                try:
                    p.unlink()
                except Exception:
                    pass
        shutil.copy2(str(src), str(dst_path))
    init_db(skip_cleanup=True)