"""
audit_log.py — Persistent SQLite audit trail for every GPT interaction.

Satisfies the Medtronic AI Platform governance requirement:
  "Monitor prompts, responses, and agent actions to ensure safety,
   compliance, and responsible AI usage."

Stored in: .cache/audit_log.sqlite3
"""

import csv
import io
import json
import os
import sqlite3
import threading
from datetime import datetime, timezone
from typing import Dict, List, Optional, Tuple

_CACHE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".cache")
_DB_PATH = os.path.join(_CACHE_DIR, "audit_log.sqlite3")
_LOCK = threading.Lock()


def _connect() -> sqlite3.Connection:
    os.makedirs(_CACHE_DIR, exist_ok=True)
    conn = sqlite3.connect(_DB_PATH)
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS audit_log (
            id             INTEGER PRIMARY KEY AUTOINCREMENT,
            ts             TEXT    NOT NULL,
            session_id     TEXT    DEFAULT '',
            app_user       TEXT    DEFAULT '',
            question       TEXT    DEFAULT '',
            answer_preview TEXT    DEFAULT '',
            source_files   TEXT    DEFAULT '[]',
            model_name     TEXT    DEFAULT '',
            analysis_type  TEXT    DEFAULT '',
            retrieval_hits INTEGER DEFAULT 0,
            cache_hits     INTEGER DEFAULT 0,
            response_chars INTEGER DEFAULT 0,
            duration_ms    INTEGER DEFAULT 0
        )
        """
    )
    conn.commit()
    return conn


def log_interaction(
    question: str = "",
    answer: str = "",
    source_files: Optional[List[str]] = None,
    model_name: str = "",
    analysis_type: str = "",
    retrieval_hits: int = 0,
    cache_hits: int = 0,
    duration_ms: int = 0,
    session_id: str = "",
    app_user: str = "",
) -> None:
    """Write one interaction record to the audit log (non-blocking, thread-safe)."""
    ts = datetime.now(timezone.utc).isoformat()
    answer_preview = (answer or "")[:500]
    sources_json = json.dumps(source_files or [])
    with _LOCK:
        conn = _connect()
        try:
            conn.execute(
                """
                INSERT INTO audit_log
                    (ts, session_id, app_user, question, answer_preview, source_files,
                     model_name, analysis_type, retrieval_hits, cache_hits,
                     response_chars, duration_ms)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    ts,
                    session_id or "",
                    app_user or "",
                    question or "",
                    answer_preview,
                    sources_json,
                    model_name or "",
                    analysis_type or "",
                    retrieval_hits,
                    cache_hits,
                    len(answer or ""),
                    duration_ms,
                ),
            )
            conn.commit()
        finally:
            conn.close()


def get_usage_stats() -> Dict:
    """Return aggregate statistics for the metrics dashboard."""
    with _LOCK:
        conn = _connect()
        try:
            total = conn.execute("SELECT COUNT(*) FROM audit_log").fetchone()[0]
            today = conn.execute(
                "SELECT COUNT(*) FROM audit_log WHERE date(ts) = date('now')"
            ).fetchone()[0]
            this_week = conn.execute(
                "SELECT COUNT(*) FROM audit_log WHERE ts >= datetime('now', '-7 days')"
            ).fetchone()[0]
            avg_chars = conn.execute(
                "SELECT COALESCE(AVG(response_chars), 0) FROM audit_log"
            ).fetchone()[0]
            retrieval_uses = conn.execute(
                "SELECT COUNT(*) FROM audit_log WHERE retrieval_hits > 0"
            ).fetchone()[0]
            cache_uses = conn.execute(
                "SELECT COUNT(*) FROM audit_log WHERE cache_hits > 0"
            ).fetchone()[0]
            analysis_counts: List[Tuple] = conn.execute(
                """
                SELECT analysis_type, COUNT(*) AS cnt
                FROM audit_log
                WHERE analysis_type != ''
                GROUP BY analysis_type
                ORDER BY cnt DESC
                """
            ).fetchall()
            recent: List[Tuple] = conn.execute(
                """
                SELECT ts, app_user, question, analysis_type,
                       retrieval_hits, cache_hits, response_chars, duration_ms
                FROM audit_log
                ORDER BY id DESC
                LIMIT 30
                """
            ).fetchall()
            unique_users = conn.execute(
                "SELECT COUNT(DISTINCT app_user) FROM audit_log WHERE app_user != ''"
            ).fetchone()[0]
            return {
                "total_interactions": total,
                "today": today,
                "this_week": this_week,
                "avg_response_chars": round(avg_chars),
                "retrieval_uses": retrieval_uses,
                "cache_uses": cache_uses,
                "analysis_counts": analysis_counts,
                "recent": recent,
                "unique_users": unique_users,
            }
        finally:
            conn.close()


def export_log_as_csv() -> str:
    """Return all audit log rows as a CSV string (for download / export)."""
    with _LOCK:
        conn = _connect()
        try:
            rows = conn.execute(
                """
                SELECT id, ts, session_id, app_user, question, analysis_type,
                       retrieval_hits, cache_hits, response_chars, duration_ms, source_files
                FROM audit_log
                ORDER BY id DESC
                """
            ).fetchall()
        finally:
            conn.close()
    buf = io.StringIO()
    writer = csv.writer(buf)
    writer.writerow([
        "id", "timestamp_utc", "session_id", "user", "question", "analysis_type",
        "retrieval_hits", "cache_hits", "response_chars", "duration_ms", "source_files",
    ])
    writer.writerows(rows)
    return buf.getvalue()
