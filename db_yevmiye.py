import sqlite3
from pathlib import Path
from typing import Tuple

import pandas as pd

DEFAULT_DB_PATH = Path(r"D:\JustThinkFinance_DB\denetim_ve_satis.db")


def get_conn(db_path: Path = DEFAULT_DB_PATH) -> sqlite3.Connection:
    db_path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(db_path, timeout=30)
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("PRAGMA synchronous=NORMAL;")
    return conn


def init_yevmiye_tables(db_path: Path = DEFAULT_DB_PATH) -> None:
    conn = get_conn(db_path)
    cur = conn.cursor()
    cur.execute("""
    CREATE TABLE IF NOT EXISTS yevmiye_kayitlari (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        donem_etiketi TEXT,
        tarih TEXT,
        yevmiye_no TEXT,
        hesap_kodu TEXT,
        hesap_adi TEXT,
        borc REAL,
        alacak REAL,
        aciklama TEXT,
        kaynak_dosya TEXT
    )
    """)
    cur.execute("CREATE INDEX IF NOT EXISTS idx_yev_hesap ON yevmiye_kayitlari(hesap_kodu);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_yev_donem ON yevmiye_kayitlari(donem_etiketi);")
    conn.commit()
    conn.close()


def save_yevmiye_to_db(
    df_yevmiye: pd.DataFrame,
    donem_etiketi: str,
    db_path: Path = DEFAULT_DB_PATH,
) -> int:
    init_yevmiye_tables(db_path)
    conn = get_conn(db_path)
    cur = conn.cursor()
    inserted = 0
    try:
        cur.execute("BEGIN TRANSACTION;")
        cur.execute("DELETE FROM yevmiye_kayitlari WHERE donem_etiketi = ?;", (donem_etiketi,))
        for _, r in df_yevmiye.iterrows():
            cur.execute("""
            INSERT INTO yevmiye_kayitlari (
                donem_etiketi, tarih, yevmiye_no, hesap_kodu, hesap_adi,
                borc, alacak, aciklama, kaynak_dosya
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                donem_etiketi,
                str(r.get("Tarih", "")),
                str(r.get("Yevmiye_No", "")),
                str(r.get("Hesap_Kodu", "")),
                str(r.get("Hesap_Adi", "")),
                float(r.get("Borc") or 0.0),
                float(r.get("Alacak") or 0.0),
                str(r.get("Aciklama", "")),
                str(r.get("Kaynak_Dosya", "")),
            ))
            inserted += 1
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
    return inserted


def load_yevmiye_from_db(db_path: Path = DEFAULT_DB_PATH) -> Tuple[int, pd.DataFrame]:
    if not db_path.exists():
        return 0, pd.DataFrame()
    conn = get_conn(db_path)
    cur = conn.cursor()
    cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='yevmiye_kayitlari';")
    if not cur.fetchone():
        conn.close()
        return 0, pd.DataFrame()
    cnt = cur.execute("SELECT COUNT(*) FROM yevmiye_kayitlari;").fetchone()[0]
    df = pd.read_sql_query(
        "SELECT * FROM yevmiye_kayitlari ORDER BY tarih, yevmiye_no, hesap_kodu;",
        conn,
    )
    conn.close()
    return cnt, df
