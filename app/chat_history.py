from __future__ import annotations

import datetime as dt
import json
import re
import sqlite3
import threading
from pathlib import Path
from typing import Any

from app.config import DATA_DIR, ensure_directories
from app.text_utils import strip_accents

CHAT_HISTORY_DB_PATH = DATA_DIR / "chat_history.db"


class ChatHistoryStore:
    """Lưu trữ vĩnh viễn lịch sử hội thoại KhoAI vào SQLite riêng biệt (không bị xóa khi reload dữ liệu kho)."""

    def __init__(self, db_path: Path = CHAT_HISTORY_DB_PATH) -> None:
        self.db_path = Path(db_path)
        self._lock = threading.RLock()
        self._init_db()

    def _connect(self) -> sqlite3.Connection:
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        conn = sqlite3.connect(str(self.db_path), check_same_thread=False)
        conn.row_factory = sqlite3.Row
        return conn

    def _init_db(self) -> None:
        ensure_directories()
        with self._lock:
            conn = self._connect()
            try:
                conn.execute("PRAGMA journal_mode=WAL;")
                conn.execute(
                    """
                    CREATE TABLE IF NOT EXISTS chat_sessions (
                        session_id TEXT PRIMARY KEY,
                        title TEXT NOT NULL,
                        created_at TEXT NOT NULL,
                        updated_at TEXT NOT NULL,
                        message_count INTEGER NOT NULL DEFAULT 0
                    )
                    """
                )
                conn.execute(
                    """
                    CREATE TABLE IF NOT EXISTS chat_messages (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        session_id TEXT NOT NULL,
                        role TEXT NOT NULL,
                        content TEXT NOT NULL,
                        meta_json TEXT NOT NULL DEFAULT '{}',
                        created_at TEXT NOT NULL
                    )
                    """
                )
                conn.execute(
                    "CREATE INDEX IF NOT EXISTS idx_chat_messages_session ON chat_messages(session_id, id)"
                )
                conn.execute(
                    "CREATE INDEX IF NOT EXISTS idx_chat_sessions_updated ON chat_sessions(updated_at DESC)"
                )
                conn.commit()
            finally:
                conn.close()

    @staticmethod
    def _make_title(text: str, max_len: int = 72) -> str:
        cleaned = re.sub(r"\s+", " ", str(text or "")).strip()
        if not cleaned:
            return "Cuộc trò chuyện mới"
        if len(cleaned) <= max_len:
            return cleaned
        return cleaned[: max_len - 1].rstrip() + "…"

    def append_turn(
        self,
        session_id: str,
        user_text: str,
        assistant_text: str,
        meta: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        sid = (session_id or "default").strip() or "default"
        u_txt = str(user_text or "").strip()
        a_txt = str(assistant_text or "").strip()
        now_iso = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        meta_str = json.dumps(meta or {}, ensure_ascii=False, default=str)

        with self._lock:
            conn = self._connect()
            try:
                cur = conn.cursor()
                existing = cur.execute(
                    "SELECT session_id, title FROM chat_sessions WHERE session_id = ?",
                    (sid,),
                ).fetchone()
                if existing is None:
                    title = self._make_title(u_txt, max_len=72)
                    cur.execute(
                        """
                        INSERT INTO chat_sessions (session_id, title, created_at, updated_at, message_count)
                        VALUES (?, ?, ?, ?, 0)
                        """,
                        (sid, title, now_iso, now_iso),
                    )
                else:
                    title = existing["title"]

                if u_txt:
                    cur.execute(
                        """
                        INSERT INTO chat_messages (session_id, role, content, meta_json, created_at)
                        VALUES (?, 'user', ?, '{}', ?)
                        """,
                        (sid, u_txt, now_iso),
                    )
                if a_txt:
                    cur.execute(
                        """
                        INSERT INTO chat_messages (session_id, role, content, meta_json, created_at)
                        VALUES (?, 'assistant', ?, ?, ?)
                        """,
                        (sid, a_txt, meta_str, now_iso),
                    )

                msg_count = cur.execute(
                    "SELECT COUNT(*) FROM chat_messages WHERE session_id = ?",
                    (sid,),
                ).fetchone()[0]
                cur.execute(
                    "UPDATE chat_sessions SET updated_at = ?, message_count = ? WHERE session_id = ?",
                    (now_iso, int(msg_count), sid),
                )
                conn.commit()
                return {
                    "session_id": sid,
                    "title": title,
                    "updated_at": now_iso,
                    "message_count": int(msg_count),
                }
            finally:
                conn.close()

    def list_sessions(self, query: str = "", limit: int = 60) -> list[dict[str, Any]]:
        lim = max(1, min(int(limit), 200))
        q_norm = strip_accents(query or "").strip()

        with self._lock:
            conn = self._connect()
            try:
                rows = conn.execute(
                    """
                    SELECT session_id, title, created_at, updated_at, message_count
                    FROM chat_sessions
                    ORDER BY updated_at DESC, rowid DESC
                    LIMIT ?
                    """,
                    (lim if not q_norm else 500,),
                ).fetchall()

                sessions = [dict(r) for r in rows]
                if not q_norm:
                    return sessions[:lim]

                matched: list[dict[str, Any]] = []
                for sess in sessions:
                    if q_norm in strip_accents(sess["title"]):
                        matched.append(sess)
                    else:
                        # Tìm trong nội dung tin nhắn của phiên (không dấu, không phân biệt hoa thường)
                        msg_rows = conn.execute(
                            "SELECT content FROM chat_messages WHERE session_id = ? LIMIT 100",
                            (sess["session_id"],),
                        ).fetchall()
                        if any(q_norm in strip_accents(mr["content"]) for mr in msg_rows):
                            matched.append(sess)
                    if len(matched) >= lim:
                        break
                return matched
            finally:
                conn.close()

    def get_session(self, session_id: str) -> dict[str, Any] | None:
        sid = (session_id or "").strip()
        if not sid:
            return None
        with self._lock:
            conn = self._connect()
            try:
                sess = conn.execute(
                    "SELECT session_id, title, created_at, updated_at, message_count FROM chat_sessions WHERE session_id = ?",
                    (sid,),
                ).fetchone()
                if sess is None:
                    return None
                msg_rows = conn.execute(
                    """
                    SELECT id, role, content, meta_json, created_at
                    FROM chat_messages
                    WHERE session_id = ?
                    ORDER BY id ASC
                    """,
                    (sid,),
                ).fetchall()
                messages: list[dict[str, Any]] = []
                for r in msg_rows:
                    try:
                        meta_obj = json.loads(r["meta_json"] or "{}")
                    except Exception:
                        meta_obj = {}
                    messages.append(
                        {
                            "id": r["id"],
                            "role": r["role"],
                            "content": r["content"],
                            "meta": meta_obj,
                            "created_at": r["created_at"],
                        }
                    )
                out = dict(sess)
                out["messages"] = messages
                return out
            finally:
                conn.close()

    def rename_session(self, session_id: str, title: str) -> bool:
        sid = (session_id or "").strip()
        new_title = self._make_title(title, max_len=120)
        if not sid or not title.strip():
            return False
        now_iso = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._lock:
            conn = self._connect()
            try:
                cur = conn.execute(
                    "UPDATE chat_sessions SET title = ?, updated_at = ? WHERE session_id = ?",
                    (new_title, now_iso, sid),
                )
                conn.commit()
                return cur.rowcount > 0
            finally:
                conn.close()

    def delete_session(self, session_id: str) -> bool:
        sid = (session_id or "").strip()
        if not sid:
            return False
        with self._lock:
            conn = self._connect()
            try:
                conn.execute("DELETE FROM chat_messages WHERE session_id = ?", (sid,))
                cur = conn.execute("DELETE FROM chat_sessions WHERE session_id = ?", (sid,))
                conn.commit()
                return cur.rowcount > 0
            finally:
                conn.close()
