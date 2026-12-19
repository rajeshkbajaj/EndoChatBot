import hashlib
import re
from typing import Callable, Dict, List, Optional, Tuple

from persistent_cache import get_cache_value, set_cache_value

SECTION_LINE = "=" * 60
SECTION_PATTERN = re.compile(
    rf"\n{re.escape(SECTION_LINE)}\n([^\n]+)\n{re.escape(SECTION_LINE)}\n",
    re.MULTILINE,
)

_SECTION_SUMMARY_CACHE: Dict[str, str] = {}
_FINAL_DOSSIER_CACHE: Dict[str, str] = {}


def _chunk_by_chars(text: str, chunk_chars: int) -> List[str]:
    text = (text or "").strip()
    if not text:
        return []

    chunks = []
    start = 0
    while start < len(text):
        end = min(start + chunk_chars, len(text))
        if end < len(text):
            split_at = text.rfind("\n", start, end)
            if split_at > start + chunk_chars // 2:
                end = split_at
        chunks.append(text[start:end].strip())
        start = end
    return [chunk for chunk in chunks if chunk]


def _cache_key(namespace: str, content: str) -> str:
    digest = hashlib.sha256((content or "").encode("utf-8")).hexdigest()
    return f"{namespace}:{digest}"


def _extract_sections(text: str) -> Tuple[str, List[Dict[str, str]]]:
    text = (text or "").strip()
    if not text:
        return "", []

    matches = list(SECTION_PATTERN.finditer(text))
    if not matches:
        return "", [{"label": "DOCUMENT CHUNK", "content": chunk} for chunk in _chunk_by_chars(text, 120000)]

    header = text[: matches[0].start()].strip()
    sections = []
    for index, match in enumerate(matches):
        content_start = match.end()
        content_end = matches[index + 1].start() if index + 1 < len(matches) else len(text)
        content = text[content_start:content_end].strip()
        label = match.group(1).strip()
        if content:
            sections.append({"label": label, "content": content})
    return header, sections


def _build_batches(header: str, sections: List[Dict[str, str]], batch_chars: int) -> List[str]:
    if not sections:
        return _chunk_by_chars(header, batch_chars)

    batches = []
    current_sections = []
    current_size = len(header)

    for section in sections:
        section_text = f"{SECTION_LINE}\n{section['label']}\n{SECTION_LINE}\n{section['content']}"
        if len(section_text) > batch_chars:
            oversized_chunks = _chunk_by_chars(section_text, batch_chars)
            if current_sections:
                batches.append((header + "\n\n" + "\n\n".join(current_sections)).strip())
                current_sections = []
                current_size = len(header)
            for chunk in oversized_chunks:
                batches.append((header + "\n\n" + chunk).strip() if header else chunk)
            continue

        projected = current_size + len(section_text) + (2 if current_sections else 0)
        if current_sections and projected > batch_chars:
            batches.append((header + "\n\n" + "\n\n".join(current_sections)).strip())
            current_sections = [section_text]
            current_size = len(header) + len(section_text)
        else:
            current_sections.append(section_text)
            current_size = projected

    if current_sections:
        batches.append((header + "\n\n" + "\n\n".join(current_sections)).strip())

    return [batch for batch in batches if batch]


def _summarize_section_text(
    request_gpt_content: Callable[[List[Dict[str, str]]], str],
    label: str,
    section_text: str,
    question: str,
) -> str:
    messages = [
        {
            "role": "system",
            "content": (
                "You prepare reusable per-file evidence summaries from scanned technical documents. "
                "Preserve file names, document sections, IDs, requirements, test references, dates, numbers, "
                "table facts, decisions, risks, defects, and contradictions. Remove boilerplate. "
                "Return concise markdown with exactly these sections: "
                "## File Summary, ## Key Entities And IDs, ## Important Evidence, ## Gaps Or Unknowns."
            ),
        },
        {
            "role": "user",
            "content": (
                f"This reusable summary may be used for later questions such as:\n{question}\n\n"
                f"Source label: {label}\n\n"
                f"Source content:\n{section_text}"
            ),
        },
    ]
    return request_gpt_content(messages).strip()


def _merge_section_part_summaries(
    request_gpt_content: Callable[[List[Dict[str, str]]], str],
    label: str,
    part_summaries: List[str],
) -> str:
    joined = "\n\n".join(part_summaries).strip()
    messages = [
        {
            "role": "system",
            "content": (
                "You are merging partial evidence summaries for one source file. "
                "Preserve concrete IDs, references, numbers, dates, requirements, risks, and contradictions. "
                "Return concise markdown with exactly these sections: "
                "## File Summary, ## Key Entities And IDs, ## Important Evidence, ## Gaps Or Unknowns."
            ),
        },
        {
            "role": "user",
            "content": f"Source label: {label}\n\nPartial summaries:\n{joined}",
        },
    ]
    return request_gpt_content(messages).strip()


def _summarize_section_with_cache(
    request_gpt_content: Callable[[List[Dict[str, str]]], str],
    section: Dict[str, str],
    question: str,
    batch_chars: int,
) -> Tuple[str, bool]:
    label = section["label"]
    content = section["content"]
    summary_key = _cache_key(f"section-summary:{label}", content)
    cached_summary = _SECTION_SUMMARY_CACHE.get(summary_key)
    if cached_summary:
        return cached_summary, True
    disk_summary = get_cache_value(summary_key)
    if disk_summary:
        _SECTION_SUMMARY_CACHE[summary_key] = disk_summary
        return disk_summary, True

    section_text = f"{SECTION_LINE}\n{label}\n{SECTION_LINE}\n{content}"
    if len(section_text) <= batch_chars:
        summary = _summarize_section_text(request_gpt_content, label, section_text, question)
    else:
        part_summaries = []
        for index, chunk in enumerate(_chunk_by_chars(content, batch_chars), start=1):
            part_key = _cache_key(f"section-part:{label}:{index}", chunk)
            cached_part = _SECTION_SUMMARY_CACHE.get(part_key)
            if cached_part:
                part_summaries.append(cached_part)
                continue
            disk_part = get_cache_value(part_key)
            if disk_part:
                _SECTION_SUMMARY_CACHE[part_key] = disk_part
                part_summaries.append(disk_part)
                continue
            part_summary = _summarize_section_text(
                request_gpt_content,
                f"{label} (part {index})",
                chunk,
                question,
            )
            _SECTION_SUMMARY_CACHE[part_key] = part_summary
            set_cache_value(part_key, part_summary)
            part_summaries.append(part_summary)
        summary = _merge_section_part_summaries(request_gpt_content, label, part_summaries)

    _SECTION_SUMMARY_CACHE[summary_key] = summary
    set_cache_value(summary_key, summary)
    return summary, False


def _summarize_batch(request_gpt_content: Callable[[List[Dict[str, str]]], str], question: str, batch_text: str, batch_index: int, total_batches: int) -> str:
    messages = [
        {
            "role": "system",
            "content": (
                "You condense large scanned document batches for downstream question answering. "
                "Preserve file names, product names, section names, IDs, dates, numeric values, requirements, "
                "test references, table content, decisions, risks, and contradictions relevant to the user's question. "
                "Remove boilerplate and repeated text. Return concise markdown with these sections: "
                "## Batch Summary, ## File Highlights, ## Key Evidence."
            ),
        },
        {
            "role": "user",
            "content": (
                f"User question:\n{question}\n\n"
                f"Batch {batch_index} of {total_batches}. Summarize only the information needed to answer the question later.\n\n"
                f"Batch content:\n{batch_text}"
            ),
        },
    ]
    return request_gpt_content(messages).strip()


def _merge_summaries(request_gpt_content: Callable[[List[Dict[str, str]]], str], question: str, summaries: List[str], target_chars: int) -> str:
    joined = "\n\n".join(summaries).strip()
    if len(joined) <= target_chars:
        return joined

    cache_key = _cache_key(f"final-dossier:{question}:{target_chars}", joined)
    cached = _FINAL_DOSSIER_CACHE.get(cache_key)
    if cached:
        return cached
    disk_cached = get_cache_value(cache_key)
    if disk_cached:
        _FINAL_DOSSIER_CACHE[cache_key] = disk_cached
        return disk_cached

    messages = [
        {
            "role": "system",
            "content": (
                "You are merging batch summaries into a final compact dossier for question answering. "
                "Deduplicate repeated evidence. Preserve specific file names, section names, IDs, dates, numbers, "
                "requirements, and important table details. Return concise markdown under these sections: "
                "## Overall Summary, ## File Highlights, ## Key Evidence, ## Gaps or Unknowns."
            ),
        },
        {
            "role": "user",
            "content": (
                f"User question:\n{question}\n\n"
                f"Condense the following batch summaries to stay under roughly {target_chars} characters while preserving the most useful evidence.\n\n"
                f"Batch summaries:\n{joined}"
            ),
        },
    ]
    merged = request_gpt_content(messages).strip()
    merged = merged if merged else joined[:target_chars]
    _FINAL_DOSSIER_CACHE[cache_key] = merged
    set_cache_value(cache_key, merged)
    return merged


def condense_large_document(
    document_text: str,
    question: str,
    request_gpt_content: Callable[[List[Dict[str, str]]], str],
    max_context_chars: int,
    batch_chars: int = 120000,
    target_chars: Optional[int] = None,
    progress_callback: Optional[Callable[[str], None]] = None,
) -> Tuple[str, Dict[str, int]]:
    document_text = (document_text or "").strip()
    if not document_text:
        return "", {"used_chunking": 0, "original_chars": 0, "final_chars": 0, "batches": 0}

    if len(document_text) <= max_context_chars:
        return document_text, {
            "used_chunking": 0,
            "original_chars": len(document_text),
            "final_chars": len(document_text),
            "batches": 1,
            "cache_hits": 0,
            "source_summaries": 0,
        }

    target_chars = target_chars or max(120000, int(max_context_chars * 0.55))
    header, sections = _extract_sections(document_text)
    cache_hits = 0

    if sections:
        source_summaries = []
        total_sections = len(sections)
        for index, section in enumerate(sections, start=1):
            if progress_callback:
                progress_callback(f"Preparing reusable file summaries: {index}/{total_sections}...")
            summary, was_cached = _summarize_section_with_cache(
                request_gpt_content,
                section,
                question,
                batch_chars,
            )
            if was_cached:
                cache_hits += 1
            source_summaries.append(f"## Source {index}: {section['label']}\n\n{summary}")

        merged_source_text = "\n\n".join(source_summaries).strip()
        if header:
            merged_source_text = f"{header}\n\n{merged_source_text}".strip()

        condensed = _merge_summaries(request_gpt_content, question, [merged_source_text], target_chars)
        if len(condensed) > max_context_chars:
            condensed = condensed[:max_context_chars]

        return condensed, {
            "used_chunking": 1,
            "original_chars": len(document_text),
            "final_chars": len(condensed),
            "batches": total_sections,
            "cache_hits": cache_hits,
            "source_summaries": total_sections,
        }

    batches = _build_batches(header, sections, batch_chars)
    if not batches:
        batches = _chunk_by_chars(document_text, batch_chars)

    summaries = []
    total_batches = len(batches)
    for index, batch_text in enumerate(batches, start=1):
        if progress_callback:
            progress_callback(f"Summarizing large folder content: batch {index}/{total_batches}...")
        summaries.append(_summarize_batch(request_gpt_content, question, batch_text, index, total_batches))

    if progress_callback:
        progress_callback("Merging batch summaries for the final GPT question...")
    condensed = _merge_summaries(request_gpt_content, question, summaries, target_chars)
    if len(condensed) > max_context_chars:
        condensed = condensed[:max_context_chars]

    return condensed, {
        "used_chunking": 1,
        "original_chars": len(document_text),
        "final_chars": len(condensed),
        "batches": total_batches,
        "cache_hits": cache_hits,
        "source_summaries": 0,
    }
