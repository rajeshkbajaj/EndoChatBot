import json
import os
import re
import sqlite3
import threading
from typing import Callable, Dict, Iterable, List


_DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".cache", "knowledge_graph.sqlite3")
_LOCK = threading.RLock()
_STOP_WORDS = {
    "about", "after", "also", "are", "does", "from", "have", "into", "that",
    "their", "them", "then", "there", "these", "they", "this", "those", "what",
    "when", "where", "which", "while", "with", "would", "your",
}


def _connect() -> sqlite3.Connection:
    os.makedirs(os.path.dirname(_DB_PATH), exist_ok=True)
    connection = sqlite3.connect(_DB_PATH)
    connection.execute(
        """
        CREATE TABLE IF NOT EXISTS graph_chunks (
            corpus_id TEXT NOT NULL,
            chunk_id TEXT NOT NULL,
            source_name TEXT NOT NULL,
            PRIMARY KEY (corpus_id, chunk_id)
        )
        """
    )
    connection.execute(
        """
        CREATE TABLE IF NOT EXISTS graph_facts (
            corpus_id TEXT NOT NULL,
            chunk_id TEXT NOT NULL,
            source_name TEXT NOT NULL,
            subject TEXT NOT NULL,
            predicate TEXT NOT NULL,
            object TEXT NOT NULL,
            evidence TEXT NOT NULL,
            UNIQUE (corpus_id, chunk_id, subject, predicate, object, evidence)
        )
        """
    )
    return connection


def _normalize_whitespace(value: str) -> str:
    return " ".join((value or "").split())


def _parse_payload(raw_response: str) -> Dict:
    text = (raw_response or "").strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*|\s*```$", "", text, flags=re.IGNORECASE)
    payload = json.loads(text)
    if not isinstance(payload, dict) or not isinstance(payload.get("facts"), list):
        raise ValueError("Graph extraction response must contain a facts array.")
    return payload


def _validated_facts(payload: Dict, chunks: Dict[str, Dict[str, str]]) -> List[Dict[str, str]]:
    facts = []
    for candidate in payload["facts"]:
        if not isinstance(candidate, dict):
            continue
        chunk_id = candidate.get("chunk_id")
        chunk = chunks.get(chunk_id) if isinstance(chunk_id, str) else None
        if chunk is None:
            continue
        values = [candidate.get(key) for key in ("subject", "predicate", "object", "evidence")]
        if not all(isinstance(value, str) for value in values):
            continue
        subject, predicate, object_, evidence = [value.strip() for value in values]
        if not all((subject, predicate, object_, evidence)):
            continue
        if any(len(value) > 500 for value in (subject, predicate, object_)) or len(evidence) > 3000:
            continue
        if _normalize_whitespace(evidence) not in _normalize_whitespace(chunk.get("content", "")):
            continue
        facts.append({
            "chunk_id": chunk_id,
            "source_name": chunk.get("source_name", ""),
            "subject": subject,
            "predicate": predicate,
            "object": object_,
            "evidence": evidence,
        })
    return facts


def _query_terms(question: str) -> List[str]:
    terms = re.findall(r"[A-Za-z0-9][A-Za-z0-9_.:/-]{1,}", (question or "").lower())
    return list(dict.fromkeys(term for term in terms if term not in _STOP_WORDS))[:16]


def _find_relevant_facts(connection: sqlite3.Connection, corpus_id: str, question: str, limit: int) -> List[Dict[str, str]]:
    terms = _query_terms(question)
    if not terms:
        return []
    rows = connection.execute(
        """
        SELECT chunk_id, source_name, subject, predicate, object, evidence
        FROM graph_facts WHERE corpus_id = ?
        """,
        (corpus_id,),
    ).fetchall()
    fact_fields = ("chunk_id", "source_name", "subject", "predicate", "object", "evidence")
    facts = [dict(zip(fact_fields, row)) for row in rows]
    scored = []
    for fact in facts:
        searchable = " ".join((fact["subject"], fact["predicate"], fact["object"])).lower()
        score = sum(term in searchable for term in terms)
        if score:
            scored.append((score, fact))
    scored.sort(key=lambda item: (-item[0], item[1]["source_name"], item[1]["chunk_id"]))
    if not scored:
        return []

    selected = [fact for _, fact in scored[:limit]]
    selected_keys = {
        (fact["chunk_id"], fact["subject"], fact["predicate"], fact["object"])
        for fact in selected
    }
    linked_entities = {
        value.casefold()
        for fact in selected
        for value in (fact["subject"], fact["object"])
    }
    changed = True
    while changed and len(selected) < limit:
        changed = False
        for fact in facts:
            key = (fact["chunk_id"], fact["subject"], fact["predicate"], fact["object"])
            if key in selected_keys:
                continue
            if fact["subject"].casefold() not in linked_entities and fact["object"].casefold() not in linked_entities:
                continue
            selected.append(fact)
            selected_keys.add(key)
            linked_entities.update((fact["subject"].casefold(), fact["object"].casefold()))
            changed = True
            if len(selected) >= limit:
                break
    return selected[:limit]


def build_graph_context(
    corpus_id: str,
    question: str,
    chunks: Iterable[Dict[str, str]],
    extractor: Callable[[List[Dict[str, str]]], str],
    related_chunks: Callable[[List[str]], Iterable[Dict[str, str]]] = None,
    fact_limit: int = 20,
    max_expansion_rounds: int = 2,
) -> tuple[str, List[str]]:
    """Extract source-quoted triples on demand and return relevant connected facts."""
    if not corpus_id:
        return "", []
    chunk_map = {
        chunk.get("chunk_id", ""): chunk
        for chunk in chunks or []
        if chunk.get("chunk_id") and chunk.get("content", "").strip()
    }
    if not chunk_map:
        return "", []

    def cache_facts(candidate_chunks: Dict[str, Dict[str, str]]) -> None:
        with _LOCK:
            connection = _connect()
            try:
                known = {
                    row[0]
                    for row in connection.execute(
                        "SELECT chunk_id FROM graph_chunks WHERE corpus_id = ?",
                        (corpus_id,),
                    ).fetchall()
                }
            finally:
                connection.close()
        uncached = {
            chunk_id: chunk for chunk_id, chunk in candidate_chunks.items()
            if chunk_id not in known
        }
        if not uncached:
            return
        extracted = _validated_facts(_parse_payload(extractor(list(uncached.values()))), uncached)
        with _LOCK:
            connection = _connect()
            try:
                connection.executemany(
                    "INSERT OR IGNORE INTO graph_chunks (corpus_id, chunk_id, source_name) VALUES (?, ?, ?)",
                    [
                        (corpus_id, chunk_id, chunk.get("source_name", ""))
                        for chunk_id, chunk in uncached.items()
                    ],
                )
                connection.executemany(
                    """
                    INSERT OR IGNORE INTO graph_facts
                    (corpus_id, chunk_id, source_name, subject, predicate, object, evidence)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    """,
                    [
                        (
                            corpus_id, fact["chunk_id"], fact["source_name"], fact["subject"],
                            fact["predicate"], fact["object"], fact["evidence"],
                        )
                        for fact in extracted
                    ],
                )
                connection.commit()
            finally:
                connection.close()

    cache_facts(chunk_map)
    facts = []
    expansion_rounds = max(0, max_expansion_rounds)
    for expansion_round in range(expansion_rounds + 1):
        with _LOCK:
            connection = _connect()
            try:
                facts = _find_relevant_facts(connection, corpus_id, question, fact_limit)
            finally:
                connection.close()
        if not related_chunks or not facts or expansion_round >= expansion_rounds:
            break
        entities = list(dict.fromkeys(
            value
            for fact in facts
            for value in (fact["subject"], fact["object"])
        ))[:16]
        expanded = {
            chunk.get("chunk_id", ""): chunk
            for chunk in related_chunks(entities) or []
            if chunk.get("chunk_id") and chunk.get("content", "").strip()
        }
        new_chunks = {
            chunk_id: chunk for chunk_id, chunk in expanded.items()
            if chunk_id not in chunk_map
        }
        if not new_chunks:
            break
        chunk_map.update(new_chunks)
        cache_facts(new_chunks)

    if not facts:
        return "", []
    lines = [
        "Graph facts (each relation is supported by the exact source quotation below). "
        "Do not present a multi-edge connection as a directly stated fact; explain each hop."
    ]
    for fact in facts:
        lines.append(
            f"- {fact['subject']} --{fact['predicate']}--> {fact['object']} "
            f"[Source: {fact['source_name']}; evidence: {fact['evidence']}]"
        )
    source_names = list(dict.fromkeys(fact["source_name"] for fact in facts if fact["source_name"]))
    return "\n".join(lines), source_names