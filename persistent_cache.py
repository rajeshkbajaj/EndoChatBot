import os
import sqlite3
import threading
from typing import Optional


_CACHE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".cache")
_DB_PATH = os.path.join(_CACHE_DIR, "app_cache.sqlite3")
_LOCK = threading.Lock()


def _connect() -> sqlite3.Connection:
    os.makedirs(_CACHE_DIR, exist_ok=True)
    connection = sqlite3.connect(_DB_PATH)
    connection.execute(
        """
        CREATE TABLE IF NOT EXISTS kv_cache (
            cache_key TEXT PRIMARY KEY,
            cache_value TEXT NOT NULL,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
        """
    )
    return connection


def get_cache_value(cache_key: str) -> Optional[str]:
    with _LOCK:
        connection = _connect()
        try:
            row = connection.execute(
                "SELECT cache_value FROM kv_cache WHERE cache_key = ?",
                (cache_key,),
            ).fetchone()
            return row[0] if row else None
        finally:
            connection.close()


def set_cache_value(cache_key: str, cache_value: str) -> None:
    with _LOCK:
        connection = _connect()
        try:
            connection.execute(
                """
                INSERT INTO kv_cache (cache_key, cache_value)
                VALUES (?, ?)
                ON CONFLICT(cache_key) DO UPDATE SET
                    cache_value = excluded.cache_value,
                    updated_at = CURRENT_TIMESTAMP
                """,
                (cache_key, cache_value),
            )
            connection.commit()
        finally:
            connection.close()


def delete_cache_keys_with_prefix(prefix: str) -> int:
    """Delete all cache entries whose key starts with *prefix*.
    Returns the number of rows deleted."""
    with _LOCK:
        connection = _connect()
        try:
            cursor = connection.execute(
                "DELETE FROM kv_cache WHERE cache_key LIKE ?",
                (prefix + "%",),
            )
            connection.commit()
            return cursor.rowcount
        finally:
            connection.close()
