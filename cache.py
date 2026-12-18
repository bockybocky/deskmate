# -*- coding: utf-8 -*-
"""只存在本機的信件正文快取；Outlook 的易變欄位一律不存。"""
import datetime
import os
import sqlite3
import sys
from contextlib import closing

import common

_warned = False
_cleaned_on = {}


def _warning(exc):
    global _warned
    if not _warned:
        print(f"Deskmate 本機快取暫時無法使用：{exc!r}", file=sys.stderr)
        _warned = True


def _connect():
    # 每次呼叫各開連線，避免 Flask 執行緒共用 sqlite 連線造成執行緒錯誤。
    db = common.CACHE_FILE
    conn = sqlite3.connect(db, timeout=5)
    try:
        conn.execute("""CREATE TABLE IF NOT EXISTS messages (
            entry_id TEXT PRIMARY KEY, last_modified TEXT, subject TEXT, sender TEXT,
            newest TEXT, cached_at TEXT)""")
        today = datetime.date.today().isoformat()
        if _cleaned_on.get(db) != today:
            cutoff = (datetime.datetime.now() - datetime.timedelta(days=120)).isoformat()
            conn.execute("DELETE FROM messages WHERE cached_at < ?", (cutoff,))
            conn.commit()
            _cleaned_on[db] = today
        return conn
    except Exception:
        conn.close()  # Windows 上先釋放檔案，壞資料庫才能安全改名成 .bad。
        raise


def _direct(item, limit):
    return common.newest_part(getattr(item, "Body", ""), limit)


def newest(item, limit=3000):
    entry_id = str(getattr(item, "EntryID", "") or "")
    modified = str(getattr(item, "LastModificationTime", "") or "")
    if not entry_id:
        return _direct(item, limit)
    try:
        with closing(_connect()) as conn, conn:
            row = conn.execute("SELECT last_modified, newest FROM messages WHERE entry_id=?", (entry_id,)).fetchone()
            if row and row[0] == modified:
                return (row[1] or "")[:limit]
            text = _direct(item, 3000)
            conn.execute("""INSERT OR REPLACE INTO messages
                (entry_id,last_modified,subject,sender,newest,cached_at) VALUES (?,?,?,?,?,?)""",
                (entry_id, modified, str(getattr(item, "Subject", "") or ""),
                 str(getattr(item, "SenderName", "") or ""), text[:3000], datetime.datetime.now().isoformat()))
            return text[:limit]
    except sqlite3.DatabaseError as exc:
        _warning(exc)
        db = common.CACHE_FILE
        try:
            if os.path.isfile(db):
                bad = db + ".bad"
                if os.path.exists(bad):
                    os.remove(bad)
                os.replace(db, bad)
        except OSError:
            pass
        text = _direct(item, 3000)
        # 壞檔移走後立刻嘗試建立乾淨資料庫；失敗仍回傳直接計算的正文。
        try:
            with closing(_connect()) as conn, conn:
                conn.execute("""INSERT OR REPLACE INTO messages
                    (entry_id,last_modified,subject,sender,newest,cached_at) VALUES (?,?,?,?,?,?)""",
                    (entry_id, modified, str(getattr(item, "Subject", "") or ""),
                     str(getattr(item, "SenderName", "") or ""), text[:3000], datetime.datetime.now().isoformat()))
        except sqlite3.Error:
            pass
        return text[:limit]
    except sqlite3.Error as exc:
        _warning(exc)
        return _direct(item, limit)


def clear():
    try:
        with closing(_connect()) as conn, conn:
            conn.execute("DELETE FROM messages")
        return True
    except sqlite3.Error as exc:
        _warning(exc)
        return False
