import hashlib
import os
import re
import sqlite3
import threading
from typing import Dict, List, Tuple


_CACHE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".cache")
_DB_PATH = os.path.join(_CACHE_DIR, "retrieval_index.sqlite3")
_LOCK = threading.Lock()


def _connect() -> sqlite3.Connection:
    os.makedirs(_CACHE_DIR, exist_ok=True)
    connection = sqlite3.connect(_DB_PATH)
    connection.execute(
        """
        CREATE TABLE IF NOT EXISTS corpora (
            corpus_id TEXT PRIMARY KEY,
            manifest_hash TEXT NOT NULL,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
        """
    )
    connection.execute(
        """
        CREATE VIRTUAL TABLE IF NOT EXISTS retrieval_chunks USING fts5(
            corpus_id UNINDEXED,
            chunk_id UNINDEXED,
            source_name,
            source_path,
            content
        )
        """
    )
    return connection


def build_corpus_id(entries: List[Dict[str, str]]) -> str:
    manifest = []
    for entry in entries or []:
        manifest.append(
            "|".join(
                [
                    entry.get("name", ""),
                    entry.get("path", ""),
                    hashlib.sha256(entry.get("content", "").encode("utf-8")).hexdigest(),
                ]
            )
        )
    joined = "\n".join(sorted(manifest))
    return hashlib.sha256(joined.encode("utf-8")).hexdigest()


def _chunk_text(text: str, max_chars: int = 1800, overlap: int = 200) -> List[str]:
    text = (text or "").strip()
    if not text:
        return []
    chunks = []
    start = 0
    while start < len(text):
        end = min(start + max_chars, len(text))
        if end < len(text):
            split_at = text.rfind("\n", start, end)
            if split_at > start + max_chars // 2:
                end = split_at
        chunk = text[start:end].strip()
        if chunk:
            chunks.append(chunk)
        if end >= len(text):
            break
        start = max(start + 1, end - overlap)
    return chunks


def index_corpus_entries(entries: List[Dict[str, str]]) -> str:
    corpus_id = build_corpus_id(entries)
    manifest_hash = corpus_id
    with _LOCK:
        connection = _connect()
        try:
            existing = connection.execute(
                "SELECT manifest_hash FROM corpora WHERE corpus_id = ?",
                (corpus_id,),
            ).fetchone()
            if existing and existing[0] == manifest_hash:
                return corpus_id

            connection.execute("DELETE FROM retrieval_chunks WHERE corpus_id = ?", (corpus_id,))
            rows = []
            for entry in entries or []:
                chunks = _chunk_text(entry.get("content", ""))
                for chunk_index, chunk in enumerate(chunks, start=1):
                    chunk_id = f"{entry.get('name', 'entry')}:{chunk_index}"
                    rows.append(
                        (
                            corpus_id,
                            chunk_id,
                            entry.get("name", ""),
                            entry.get("path", ""),
                            chunk,
                        )
                    )
            if rows:
                connection.executemany(
                    "INSERT INTO retrieval_chunks (corpus_id, chunk_id, source_name, source_path, content) VALUES (?, ?, ?, ?, ?)",
                    rows,
                )
            connection.execute(
                """
                INSERT INTO corpora (corpus_id, manifest_hash)
                VALUES (?, ?)
                ON CONFLICT(corpus_id) DO UPDATE SET
                    manifest_hash = excluded.manifest_hash,
                    updated_at = CURRENT_TIMESTAMP
                """,
                (corpus_id, manifest_hash),
            )
            connection.commit()
            return corpus_id
        finally:
            connection.close()


def _fts_query(question: str) -> str:
    tokens = re.findall(r"[A-Za-z0-9_./:-]{3,}", question or "")
    if not tokens:
        return ""
    return " OR ".join(f'"{token.replace(chr(34), chr(34) * 2)}"' for token in sorted(set(tokens[:12])))


def retrieve_chunks(corpus_id: str, question: str, top_k: int = 6) -> List[Dict[str, str]]:
    """Return ranked source chunks for a question, including stable chunk IDs."""
    match_query = _fts_query(question)
    if not match_query:
        return []

    with _LOCK:
        connection = _connect()
        try:
            rows = connection.execute(
                """
                SELECT chunk_id, source_name, source_path, content
                FROM retrieval_chunks
                WHERE retrieval_chunks MATCH ? AND corpus_id = ?
                ORDER BY bm25(retrieval_chunks)
                LIMIT ?
                """,
                (match_query, corpus_id, top_k),
            ).fetchall()
        finally:
            connection.close()
    return [
        {"chunk_id": row[0], "source_name": row[1], "source_path": row[2], "content": row[3]}
        for row in rows
    ]


def retrieve_context(corpus_id: str, question: str, top_k: int = 6, char_budget: int = 120000) -> Tuple[str, int, List[str]]:
    """Return (context_text, hit_count, unique_source_names).

    unique_source_names is a deduplicated ordered list of file names whose chunks
    were included — ready for use as a "Sources Used" citation footer.
    """
    chunks = retrieve_chunks(corpus_id, question, top_k=top_k)
    if not chunks:
        return "", 0, []

    parts = []
    total_chars = 0
    hit_count = 0
    seen_sources: List[str] = []
    for chunk in chunks:
        source_name = chunk["source_name"]
        content = chunk["content"]
        block = f"{('=' * 60)}\n📄 RETRIEVED: {source_name}\n{('=' * 60)}\n{content.strip()}"
        if total_chars + len(block) > char_budget and parts:
            break
        parts.append(block)
        total_chars += len(block)
        hit_count += 1
        if source_name and source_name not in seen_sources:
            seen_sources.append(source_name)
    return "\n\n".join(parts), hit_count, seen_sources