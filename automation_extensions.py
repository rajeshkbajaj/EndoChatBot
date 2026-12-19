import re
import statistics
from typing import Dict, List


IMAGE_VERIFICATION_QUESTION = (
    "Verify the loaded image evidence against the expected criteria extracted from the loaded "
    "documents or test instructions. Return a structured pass/fail assessment with gaps and follow-up."
)


DRAWING_COMPARISON_QUESTION = (
    "Compare the two loaded drawings and return a verification summary plus the drawing differences, "
    "including design changes, technical notes, tolerances, material specifications, and other visible revisions."
)


IMAGE_VERIFICATION_PROMPT = """You are a senior medical-device test automation reviewer performing AI-assisted image verification.

Your task is to compare the provided image evidence with the expected checks extracted from test instructions, verification statements, or surrounding document context.

Mandatory rules:
- Be evidence-based. Do not claim a pass if the expected evidence is not visible.
- If an image is too ambiguous, state INCONCLUSIVE rather than guessing.
- Distinguish between PASS, FAIL, PARTIAL, and INCONCLUSIVE.
- Preserve references to the original expected checks whenever possible.
- Do not generate automation code. Produce a verification-ready review only.

Return markdown with these sections:

## 1. VERIFICATION INPUT SUMMARY
Summarize number of images, source context, and extracted expected checks.

## 2. EXTRACTED EXPECTED CHECKS
Create a table:
Check ID | Expected Check | Source Evidence

## 3. IMAGE-BY-IMAGE VERIFICATION
Create a table:
Image | Check ID | Observation | Result | Confidence

## 4. OVERALL ASSESSMENT
State whether the evidence supports PASS, FAIL, PARTIAL, or INCONCLUSIVE and why.

## 5. FOLLOW-UP ACTIONS
List missing evidence, ambiguous checks, or recommendations for deterministic automation.
"""


DRAWING_COMPARISON_PROMPT = """You are a senior engineering drawing reviewer performing AI-assisted drawing comparison.

Your task is to compare two loaded drawings or drawing revisions using the provided drawing-page images and any extracted text context.

Each drawing page is rendered at high resolution. Use the full detail of each image — zoom mentally into each region: title block, revision block, BOM/parts list, notes zones, callout labels, section views, and dimension annotations.

Supplemental OCR text is also provided for each drawing page under "=== OCR TEXT EXTRACT ===". The OCR may have noise or garbled characters but the alphanumeric content (numbers, part IDs, ECO numbers, note text) is generally readable. Cross-reference the OCR text against the images to confirm differences you see visually and to catch additional text-level changes that may not be obvious in the image alone.

Mandatory rules:
- Be evidence-based. Report only differences supported by visible drawing evidence or supplied text context.
- If a page, callout, note, or dimension is unclear, say INCONCLUSIVE rather than guessing.
- Focus on engineering-document changes, not generic image description.
- Explicitly check the title block: drawing number, revision code, ECO/ECR numbers, approval stamps, date, scale, sheet number, project code, and any other identifier field.
- Every alphanumeric identifier that differs between Rev B and Rev C — part numbers, ECO numbers (e.g. EC206032 vs EC223916), drawing numbers, BOM reference numbers — MUST be captured as a [CHANGED] entry. A single digit change is a confirmed difference.
- Scan every row of every table visible on the drawing: Bill of Materials, parts list, revision history table, tolerance table. Compare each cell value between Rev B and Rev C. Any cell value that differs is a confirmed change.
- Look for all section view labels (e.g. A-A, B-B, U-U, O-O, G-G). If a section view exists in one revision but not the other, capture it as [REV C ONLY] or [REV B ONLY].
- Look for symbols, flags, GD&T callouts, datum labels, surface finish marks, weld symbols, and revision clouds that exist in one revision but not the other.
- Compare page by page and capture every clearly visible difference. Do not collapse multiple changes into one vague summary like "Multiple callouts added/modified". List each one separately.
- Do not use assumption language such as "possible", "appears", or "likely" for confirmed differences. If you are not certain, mark the item INCONCLUSIVE.
- When a change is textual or numeric, quote the exact visible wording/value from Rev B and Rev C when readable.
- If there are many changes, keep listing them. Do not stop after a short summary. Completeness is required.
- Do not write "See detailed log" as a substitute for listing the actual differences inline in the table.
- Do not generate automation code. Produce a review-ready comparison only.

Return markdown with these sections:

## 1. VERIFICATION SUMMARY
State what drawing sets were compared, what pages were reviewed, and the high-level result.

State explicitly whether the review found:
- confirmed changes,
- no confirmed changes, or
- inconclusive areas.

## 2. DRAWING COVERAGE
Create a table:
Drawing | Pages / Images Reviewed | Coverage Notes

## 3. KEY DRAWING DIFFERENCES
Create a table:
Page | Category | Rev B | Rev C | Confirmed Difference | Confidence

Use categories such as:
- Design changes
- Technical notes
- Dimensions and tolerances
- Material or finish specifications
- Title block / revision metadata
- ECO / part number identifiers
- BOM / parts list changes
- Section views added or removed
- Missing or added callouts / labels / symbols

Each row must be a specific, named difference. Do NOT write "Multiple callouts added/modified" or "See detailed log".

## 4. DETAILED CHANGE LOG
List every confirmed difference as a separate bullet with one of these exact prefixes:
- [REV C ONLY] for new content added in Rev C
- [REV B ONLY] for content removed by Rev C
- [CHANGED] for content present in both revisions but modified
- [INCONCLUSIVE] when a possible difference cannot be confirmed visually

For each bullet, include:
- page reference,
- category,
- exact Rev B text/value when readable,
- exact Rev C text/value when readable,
- short evidence-based explanation.

## 5. FOLLOW-UP ACTIONS
List only unresolved areas, missing evidence, or items that genuinely require manual confirmation.

Do not write generic advice if the evidence is already clear.
"""


CURRENT_AUTOMATION_CAPABILITIES = """Current application capabilities:
- Multi-format ingestion for TXT, PDF, DOCX, PPTX, XLSX/XLS, MSG, and images.
- Local folder, SharePoint, and Polarion work-item loading.
- GPT-assisted image understanding using loaded image evidence.
- Multi-pass V&V traceability analysis for large corpora.
- Multi-pass field observation and complaint analysis.
- Generic and structured log-analysis support with chunked synthesis.
- Session-scoped conversation memory.
- Export of generic responses and stricter V&V traceability workbooks.

Current application gaps relative to a full automation platform:
- No MCP server integration.
- No Figma workflow ingestion.
- No automation code generation or final script publishing.
- No git commit, branch, or pull-request orchestration.
- No deterministic protocol decoder or device-specific packet analyzer.
"""


_IMAGE_EXPECTATION_PATTERNS = (
    re.compile(r"\b(expected result|expected|verify|verification|should|shall|must|visible|display|displayed|appear|enabled|disabled|selected|highlighted)\b", re.IGNORECASE),
)

_TIMESTAMP_PATTERNS = {
    "iso_datetime": re.compile(r"\b\d{4}-\d{2}-\d{2}[ T]\d{2}:\d{2}:\d{2}(?:[.,]\d+)?\b"),
    "slash_datetime": re.compile(r"\b\d{1,2}/\d{1,2}/\d{2,4}[ T]\d{1,2}:\d{2}:\d{2}\b"),
    "time_only": re.compile(r"\b\d{2}:\d{2}:\d{2}(?:[.,]\d+)?\b"),
}

_LOG_LEVEL_PATTERNS = {
    "INFO": re.compile(r"\bINFO\b", re.IGNORECASE),
    "WARN": re.compile(r"\bWARN(?:ING)?\b", re.IGNORECASE),
    "ERROR": re.compile(r"\bERROR\b", re.IGNORECASE),
    "DEBUG": re.compile(r"\bDEBUG\b", re.IGNORECASE),
    "TRACE": re.compile(r"\bTRACE\b", re.IGNORECASE),
    "FATAL": re.compile(r"\bFATAL\b", re.IGNORECASE),
}

_ANOMALY_RULES = {
    "crc_errors": re.compile(r"\bcrc\b|checksum", re.IGNORECASE),
    "timeouts": re.compile(r"\btimeout\b|timed out|no ack|missing ack", re.IGNORECASE),
    "retries": re.compile(r"\bretry|retransmit|resent\b", re.IGNORECASE),
    "disconnects": re.compile(r"disconnect|reconnect|transport change|usb|bluetooth|bt", re.IGNORECASE),
    "packet_loss": re.compile(r"packet loss|dropped packet|out of sequence|sequence gap", re.IGNORECASE),
    "latency_mentions": re.compile(r"latency|delay|response time|elapsed", re.IGNORECASE),
    "exceptions": re.compile(r"exception|traceback|stack trace|assert|failed", re.IGNORECASE),
}


def _unique_keep_order(values: List[str]) -> List[str]:
    seen = set()
    ordered = []
    for value in values:
        normalized = value.strip()
        if not normalized or normalized in seen:
            continue
        seen.add(normalized)
        ordered.append(normalized)
    return ordered


def _trim_text(text: str, max_chars: int) -> str:
    text = (text or "").strip()
    if len(text) <= max_chars:
        return text
    return text[: max_chars - 3].rstrip() + "..."


def extract_image_expectations(document_text: str, limit: int = 12) -> List[str]:
    candidates = []
    for raw_line in (document_text or "").splitlines():
        line = raw_line.strip().strip("-*")
        line = re.sub(r"^[0-9]+[.)]\s*", "", line).strip()
        if len(line) < 8 or len(line) > 220:
            continue
        if any(pattern.search(line) for pattern in _IMAGE_EXPECTATION_PATTERNS):
            candidates.append(line)
            continue
        if line.lower().startswith("step "):
            candidates.append(line)

    if not candidates:
        fallback = []
        for raw_line in (document_text or "").splitlines():
            line = raw_line.strip()
            if 12 <= len(line) <= 160:
                fallback.append(line)
            if len(fallback) >= limit:
                break
        candidates = fallback

    return _unique_keep_order(candidates)[:limit]


def build_image_verification_messages(document_text: str, image_entries: List[Dict[str, str]]) -> List[Dict[str, object]]:
    expectations = extract_image_expectations(document_text)
    expectation_lines = "\n".join(
        f"- Check {index}: {item}" for index, item in enumerate(expectations, start=1)
    ) or "- No explicit expected checks were extracted from the text context."

    user_text = (
        f"{IMAGE_VERIFICATION_QUESTION}\n\n"
        "Extracted expected checks:\n"
        f"{expectation_lines}\n\n"
        "Supplemental text context:\n"
        f"{_trim_text(document_text, 6000) or '(No supplemental document text provided.)'}"
    )

    content = [{"type": "text", "text": user_text}]
    for image in image_entries:
        content.append(
            {
                "type": "image_url",
                "image_url": {
                    "url": f"data:{image['mime']};base64,{image['base64']}"
                },
            }
        )

    return [
        {"role": "system", "content": IMAGE_VERIFICATION_PROMPT},
        {"role": "user", "content": content},
    ]


def build_drawing_comparison_messages(
    document_text: str,
    image_entries: List[Dict[str, str]],
    source_names: List[str] | None = None,
) -> List[Dict[str, object]]:
    source_names = [name.strip() for name in (source_names or []) if (name or "").strip()]
    drawing_lines = "\n".join(f"- Drawing {index}: {name}" for index, name in enumerate(source_names, start=1))
    if not drawing_lines:
        distinct_sources = _unique_keep_order([
            image.get("source") or image.get("name") or f"Drawing {index}"
            for index, image in enumerate(image_entries, start=1)
        ])[:2]
        drawing_lines = "\n".join(
            f"- Drawing {index}: {name}" for index, name in enumerate(distinct_sources, start=1)
        ) or "- Drawing names were not provided explicitly."

    page_lines = []
    for image in image_entries:
        label = image.get("name") or image.get("source") or "Drawing page"
        page_number = image.get("page")
        if page_number:
            page_lines.append(f"- {label} (page {page_number})")
        else:
            page_lines.append(f"- {label}")
    page_summary = "\n".join(page_lines[:40]) or "- No drawing-page breakdown available."

    # Collect OCR text per source drawing (from pdf_page entries that have ocr_text)
    ocr_by_source: Dict[str, List[str]] = {}
    for image in image_entries:
        if image.get("kind") not in ("pdf_page", None):
            continue
        src = image.get("source") or image.get("name") or ""
        txt = (image.get("ocr_text") or "").strip()
        if txt and src:
            if src not in ocr_by_source:
                ocr_by_source[src] = []
            ocr_by_source[src].append(f"[Page {image.get('page', '?')}]\n{txt}")

    ocr_blocks = ""
    for src, pages in ocr_by_source.items():
        combined = "\n\n".join(pages)
        ocr_blocks += f"\n\n=== OCR TEXT EXTRACT — {src} ===\n{_trim_text(combined, 6000)}"

    user_text = (
        f"{DRAWING_COMPARISON_QUESTION}\n\n"
        "Drawings to compare:\n"
        f"{drawing_lines}\n\n"
        "Drawing pages / evidence supplied:\n"
        f"{page_summary}\n\n"
        "Supplemental document text context:\n"
        f"{_trim_text(document_text, 3000) or '(None provided.)'}"
        f"{ocr_blocks}"
    )

    content = [{"type": "text", "text": user_text}]
    for image in image_entries:
        content.append(
            {
                "type": "image_url",
                "image_url": {
                    "url": f"data:{image['mime']};base64,{image['base64']}",
                    "detail": "high",
                },
            }
        )

    return [
        {"role": "system", "content": DRAWING_COMPARISON_PROMPT},
        {"role": "user", "content": content},
    ]


def analyze_rule_based_log_patterns(document_text: str) -> Dict[str, object]:
    text = document_text or ""
    lines = [line.strip() for line in text.splitlines() if line.strip()]

    timestamp_counts = {
        name: len(pattern.findall(text))
        for name, pattern in _TIMESTAMP_PATTERNS.items()
        if pattern.search(text)
    }
    level_counts = {
        name: len(pattern.findall(text))
        for name, pattern in _LOG_LEVEL_PATTERNS.items()
        if pattern.search(text)
    }
    anomaly_counts = {
        name: len(pattern.findall(text))
        for name, pattern in _ANOMALY_RULES.items()
        if pattern.search(text)
    }

    components = []
    for line in lines[:500]:
        bracket_match = re.search(r"\[([A-Za-z0-9_.:-]{2,40})\]", line)
        module_match = re.search(r"\b(?:module|component|service|thread|source)=([A-Za-z0-9_.:-]{2,40})", line, re.IGNORECASE)
        if bracket_match:
            components.append(bracket_match.group(1))
        if module_match:
            components.append(module_match.group(1))

    latency_values = []
    for match in re.findall(r"\b(\d+(?:\.\d+)?)\s*ms\b", text, flags=re.IGNORECASE):
        try:
            latency_values.append(float(match))
        except ValueError:
            continue

    latency_summary = None
    if latency_values:
        sorted_values = sorted(latency_values)
        median_value = statistics.median(sorted_values)
        p95_index = min(len(sorted_values) - 1, max(0, int(round(0.95 * (len(sorted_values) - 1)))))
        latency_summary = {
            "count": len(sorted_values),
            "min_ms": round(sorted_values[0], 2),
            "median_ms": round(median_value, 2),
            "p95_ms": round(sorted_values[p95_index], 2),
            "max_ms": round(sorted_values[-1], 2),
        }

    schema_hints = []
    if timestamp_counts:
        schema_hints.append("timestamp")
    if level_counts:
        schema_hints.append("level")
    if components:
        schema_hints.append("component")
    if latency_summary:
        schema_hints.append("latency_ms")
    if re.search(r"\b(session|txn|transaction|correlation)[-_ ]?id\b", text, re.IGNORECASE):
        schema_hints.append("session_or_transaction_id")
    if re.search(r"\b(device|tablet|firmware|build|version)\b", text, re.IGNORECASE):
        schema_hints.append("device_or_build_context")
    if anomaly_counts:
        schema_hints.append("anomaly_markers")

    return {
        "line_count": len(lines),
        "timestamp_counts": timestamp_counts,
        "level_counts": level_counts,
        "anomaly_counts": anomaly_counts,
        "components": _unique_keep_order(components)[:10],
        "latency_summary": latency_summary,
        "schema_hints": schema_hints,
    }


# Patterns to detect the three-layer complaint sections
_RE_EVENT_DESC  = re.compile(
    r'(?:event\s+description|complaint\s+description|reported\s+event|patient\s+report)',
    re.IGNORECASE)
_RE_QUALITY_EVAL = re.compile(
    r'(?:quality\s+(?:person\s+)?evaluat|evaluation:|post.?market|pmv\s+lab|complaint\s+tracking)',
    re.IGNORECASE)
_RE_EVENT_LOG   = re.compile(
    r'(?:event\s+log(?:\s+evaluation)?|shot\s+log|device\s+log|MstrVC|SlaveVC|PVCMaster|CPD|\bphase\b)',
    re.IGNORECASE)
_RE_ERROR_LOG   = re.compile(
    r'(?:error\s+log(?:\s+evaluation)?|detailed\s+log|error\s+log\s+of|not\s+available)',
    re.IGNORECASE)
_RE_TIMESTAMP_LINE = re.compile(
    r'^(?:\w{3}-\d{2}-\d{4}|\d{4}-\d{2}-\d{2}|\d{1,2}/\d{1,2}/\d{4}|\d{2}:\d{2}:\d{2})\s*\t?\s*\S',
    re.MULTILINE)

# ── PillCam recording-duration thresholds ─────────────────────────────────────
# A study with fewer than this many saved frames is considered a short study
# and must be flagged for root-cause investigation (Medtronic PMV standard).
PILLCAM_MIN_FRAMES = 75_000

_RE_REPORT_SAVED    = re.compile(r'\bSaved\s*=\s*1\b', re.IGNORECASE)
_RE_REPORT_FRAMES   = re.compile(
    r'(?:Total\s+(?:Saved\s+)?Frames?|Saved\s+Frames?|FrameCount)\s*[=:]\s*(\d+)',
    re.IGNORECASE)
_RE_SHORT_STUDY_EVT = re.compile(
    r'(?:less\s+than\s+100\s+interesting|top\s*100\s+disabled|short\s+study|frames?\s+(?:count|recorded)\s+(?:is\s+)?(?:\d+))',
    re.IGNORECASE)


def _count_report_txt_frames(text: str) -> int:
    """Return the total saved-frame count from a PillCam _report.txt corpus.

    Strategy (tried in order — first match wins):
    1. Look for an explicit summary line such as
       ``Total Saved Frames = 42156`` or ``FrameCount: 42156``.
    2. Count occurrences of ``Saved=1`` (one row per saved frame in the
       tabular report format).
    Returns 0 if no frame data is found.
    """
    # Strategy 1 — explicit summary field
    m = _RE_REPORT_FRAMES.search(text)
    if m:
        return int(m.group(1))
    # Strategy 2 — count Saved=1 rows
    return len(_RE_REPORT_SAVED.findall(text))


# ── Data-integrity / investigation-quality helpers ────────────────────────────

_RE_TS_HM = re.compile(
    r'\b(\d{1,2}):(\d{2})(?::(\d{2}))?\b'
)
_RE_SW_VERSION = re.compile(
    r'(?:version|ver|sw|firmware|build|release)[:\s]+v?(\d+\.\d+[\.\d]*)'
    r'|v(\d+\.\d+[\.\d]*)\b',
    re.IGNORECASE)
_RE_ENV_CLINICAL = re.compile(
    r'\b(?:ICU|OR\b|operating\s+room|NICU|PICU|trauma|high.?interference'
    r'|EMI|ED\b|emergency\s+dept|catheter\s+lab|cath\s+lab|radiology'
    r'|ward|bedside|clinic|endoscopy\s+suite)\b',
    re.IGNORECASE)
_RE_RCA_METHOD = re.compile(
    r'5\s*why|five\s+why|fishbone|ishikawa|fault\s+tree|FTA\b|FMEA\b'
    r'|root\s+cause\s+analysis|RCA\b|cause.?and.?effect',
    re.IGNORECASE)
_RE_HUMAN_FACTORS = re.compile(
    r'user\s+error|operator\s+error|human\s+factor|misuse|use\s+error'
    r'|IFU|instructions\s+for\s+use|training|UI\s+design|usability'
    r'|HFE\b|human.factors\s+engineering',
    re.IGNORECASE)
_RE_RECURRENCE = re.compile(
    r'recur|repeated|same\s+(?:failure|issue|complaint|problem)'
    r'|previously\s+reported|similar\s+(?:event|complaint|failure)'
    r'|trend|increasing\s+rate|multiple\s+complaint',
    re.IGNORECASE)
_RE_LOG_RESTART = re.compile(
    r'restart(?:ed|ing)?|reconnect(?:ed|ing)?|service\s+start(?:ed)?'
    r'|application\s+start|boot(?:ed|ing)?|initializ',
    re.IGNORECASE)


def _detect_log_gaps(text: str) -> dict:
    """Scan corpus for timestamp continuity issues.

    Returns a dict with:
      gap_count   — number of gaps > 30 min between consecutive HH:MM timestamps
      max_gap_min — largest single gap in minutes
      restart_signals — count of restart/reconnect keywords (potential gap causes)
    """
    times_minutes = []
    for m in _RE_TS_HM.finditer(text):
        h, mi = int(m.group(1)), int(m.group(2))
        if h < 24 and mi < 60:
            times_minutes.append(h * 60 + mi)

    gap_count = 0
    max_gap = 0
    # Only compare consecutive timestamps in the order they appear
    for i in range(1, len(times_minutes)):
        diff = times_minutes[i] - times_minutes[i - 1]
        # Allow wrap-around midnight (logs spanning 23:xx → 00:xx)
        if diff < 0:
            diff += 1440
        if diff > 30:
            gap_count += 1
            if diff < 720:          # ignore midnight wrap-arounds > 12 h
                max_gap = max(max_gap, diff)

    restart_signals = len(_RE_LOG_RESTART.findall(text))
    return {"gap_count": gap_count, "max_gap_min": max_gap, "restart_signals": restart_signals}


def _extract_sw_versions(text: str) -> list:
    """Return up to 8 distinct SW/firmware version strings found in the corpus."""
    found = []
    for m in _RE_SW_VERSION.finditer(text):
        v = (m.group(1) or m.group(2) or "").strip()
        if v and v not in found:
            found.append(v)
        if len(found) >= 8:
            break
    return found


def _detect_environment_signals(text: str) -> list:
    """Return distinct clinical/environment keywords detected in the corpus."""
    found = list(dict.fromkeys(
        m.group(0).strip() for m in _RE_ENV_CLINICAL.finditer(text)
    ))
    return found[:6]


def _extract_complaint_sections(text: str) -> dict:
    """Split raw complaint + log text into named sections.

    Returns a dict with keys: event_description, quality_evaluation,
    event_log_lines, error_log_lines, other.
    All values are stripped strings (empty string if not found).
    """
    lines = text.splitlines()
    sections = {
        "event_description": [],
        "quality_evaluation": [],
        "event_log_lines":    [],
        "error_log_lines":    [],
        "other":              [],
    }
    current = "other"
    for line in lines:
        stripped = line.strip()
        # Section header detection — prioritised most-specific first.
        # Note: length guards are relaxed for event_description / quality_evaluation
        # because the complaint text sometimes follows the header on the SAME line
        # (e.g. "Event Description:  It was reported by the patient that ...").
        if _RE_ERROR_LOG.search(stripped) and len(stripped) < 180:
            current = "error_log_lines"
        elif _RE_EVENT_LOG.search(stripped) and len(stripped) < 180 and not _RE_TIMESTAMP_LINE.match(stripped):
            current = "event_log_lines"
        elif _RE_QUALITY_EVAL.search(stripped):
            current = "quality_evaluation"
        elif _RE_EVENT_DESC.search(stripped):
            current = "event_description"
        # Timestamped log lines always go to event_log (or stay in error_log if already there)
        elif _RE_TIMESTAMP_LINE.match(stripped):
            if current not in ("error_log_lines", "event_log_lines"):
                current = "event_log_lines"
        sections[current].append(line)
    return {k: "\n".join(v).strip() for k, v in sections.items()}


def format_rule_based_log_summary(document_text: str) -> str:
    """Build a structured precheck header for the complaint + log corpus.

    Extracts and labels the three key evidence tiers so GPT sees them clearly
    separated before the raw corpus:
      Tier 1 — EVENT DESCRIPTION (complaint narrative)
      Tier 2 — SHOT / EVENT LOGS
      Tier 3 — ERROR / DETAILED LOGS
    Also runs the existing pattern-based anomaly detection pass.
    """
    sec = _extract_complaint_sections(document_text)
    raw_summary = analyze_rule_based_log_patterns(document_text)

    # Build anomaly summary (kept for technical log details)
    anomaly_part  = ", ".join(f"{n}={c}" for n, c in raw_summary["anomaly_counts"].items()) or "none detected"
    component_part = ", ".join(raw_summary["components"]) or "none detected"

    # Section presence flags
    has_event_desc   = bool(sec["event_description"])
    has_quality_eval = bool(sec["quality_evaluation"])
    has_event_log    = bool(sec["event_log_lines"])
    has_error_log    = bool(sec["error_log_lines"])
    error_unavail    = bool(sec["error_log_lines"]) and bool(
        re.search(r'not\s+available|not\s+provided|not\s+returned', sec["error_log_lines"], re.IGNORECASE)
    )

    # ── Frame-count / short-study detection ──────────────────────────────────
    frame_count      = _count_report_txt_frames(document_text)
    is_short_study   = (frame_count > 0 and frame_count < PILLCAM_MIN_FRAMES)
    # Also check WS_Events-style hint even when no _report.txt rows were parsed
    short_study_hint = bool(_RE_SHORT_STUDY_EVT.search(document_text))

    def _flag(present, label, warn=""):
        if not present:
            return f"  ⚠️ {label}: NOT DETECTED IN CORPUS"
        suffix = f" (⚠️ {warn})" if warn else ""
        return f"  ✓ {label}: detected{suffix}"

    lines = [
        "MEDTRONIC COMPLAINT + LOG PRECHECK",
        "Evidence tier detection:",
        _flag(has_event_desc,   "Tier 1 — Event Description (complaint narrative)"),
        _flag(has_quality_eval, "Tier 2 — Quality Evaluation section"),
        _flag(has_event_log,    "Tier 3a — Shot / Event Logs"),
        _flag(has_error_log,    "Tier 3b — Error / Detailed Logs",
              "stated as NOT AVAILABLE — critical gap" if error_unavail else ""),
        "",
        f"  Log anomaly signals detected: {anomaly_part}",
        f"  Detected device/module components: {component_part}",
        f"  Total corpus lines: {raw_summary['line_count']}",
    ]

    # Append frame-count finding as a dedicated rule-based check
    if frame_count > 0:
        pct = round(frame_count / PILLCAM_MIN_FRAMES * 100)
        if is_short_study:
            lines.append(
                f"  ⚠️ RULE [SHORT STUDY DURATION]: {frame_count:,} frames recorded "
                f"vs. minimum threshold {PILLCAM_MIN_FRAMES:,} ({pct}% of expected). "
                "Complaint condition is likely CONFIRMED. Root cause requires investigation."
            )
        else:
            lines.append(
                f"  ✓ RULE [FRAME COUNT]: {frame_count:,} frames recorded "
                f"(>= {PILLCAM_MIN_FRAMES:,} minimum threshold — {pct}% of expected)."
            )
    elif short_study_hint:
        lines.append(
            "  ⚠️ RULE [SHORT STUDY DURATION — HINT]: Event log contains short-study indicator "
            "(e.g. 'less than 100 interesting frames'). No _report.txt frame count found in corpus. "
            f"Manually verify total frame count against {PILLCAM_MIN_FRAMES:,}-frame minimum threshold."
        )

    # ── Data integrity checks ─────────────────────────────────────────────────
    gap_info    = _detect_log_gaps(document_text)
    sw_versions = _extract_sw_versions(document_text)
    env_signals = _detect_environment_signals(document_text)
    recurrence  = bool(_RE_RECURRENCE.search(document_text))

    # ── Append data-integrity findings ────────────────────────────────────────
    if gap_info["gap_count"] > 0:
        lines.append(
            f"  ⚠️ RULE [LOG CONTINUITY]: {gap_info['gap_count']} timestamp gap(s) > 30 min detected "
            f"(largest gap: {gap_info['max_gap_min']} min). "
            f"Restart/reconnect signals: {gap_info['restart_signals']}. "
            "Verify log completeness before drawing conclusions."
        )
    else:
        lines.append("  ✓ RULE [LOG CONTINUITY]: No major timestamp gaps detected in corpus.")

    if sw_versions:
        lines.append(
            f"  ✓ RULE [VERSION CORRELATION]: SW/firmware versions detected — {', '.join(sw_versions)}. "
            "Verify these match the product version cited in the complaint."
        )
    else:
        lines.append(
            "  ⚠️ RULE [VERSION CORRELATION]: No SW/firmware version strings found. "
            "Cannot correlate complaint to a specific software release."
        )

    if env_signals:
        lines.append(
            f"  ✓ RULE [ENVIRONMENT CONTEXT]: Clinical environment detected — {', '.join(env_signals)}. "
            "Consider environment-specific factors (EMI, interference, workflow) in RCA."
        )

    if recurrence:
        lines.append(
            "  ⚠️ RULE [RECURRENCE SIGNAL]: Recurrence or trending keywords found. "
            "This may indicate a systemic issue — check Complaint & CAPA history for similar events."
        )

    # Append the three extracted tiers as clearly-labelled blocks
    blocks = []
    if sec["event_description"]:
        blocks.append(
            "\n--- EXTRACTED: EVENT DESCRIPTION ---\n"
            + sec["event_description"][:2000]
        )
    if sec["quality_evaluation"]:
        blocks.append(
            "\n--- EXTRACTED: QUALITY EVALUATION ---\n"
            + sec["quality_evaluation"][:2000]
        )
    if sec["event_log_lines"]:
        blocks.append(
            "\n--- EXTRACTED: SHOT / EVENT LOG ENTRIES ---\n"
            + sec["event_log_lines"][:4000]
        )
    if sec["error_log_lines"]:
        blocks.append(
            "\n--- EXTRACTED: ERROR / DETAILED LOG ---\n"
            + sec["error_log_lines"][:2000]
        )

    return "\n".join(lines) + "\n" + "\n".join(blocks)


def prepare_structured_log_corpus(document_text: str) -> str:
    text = (document_text or "").strip()
    if not text:
        return ""
    precheck = format_rule_based_log_summary(text)
    return (
        "=== MEDTRONIC COMPLAINT + LOG PRECHECK ===\n"
        f"{precheck}\n\n"
        "=== FULL ORIGINAL CORPUS (Event Description + Logs) ===\n"
        f"{text}"
    )


def prepare_polarion_test_draft_corpus(document_text: str) -> str:
    text = (document_text or "").strip()
    if not text:
        return ""

    work_items = []
    for block in re.split(r"\n--- Work Item:\s*", text):
        block = block.strip()
        if not block or block.startswith("Total work items:"):
            continue
        lines = block.splitlines()
        work_item_id = lines[0].strip(" -")
        title_match = re.search(r"\bTitle:\s*(.+)", block)
        type_match = re.search(r"\bType:\s*(.+)", block)
        status_match = re.search(r"\bStatus:\s*(.+)", block)
        steps = re.findall(r"Step\s+([^:]+):\s*(.+)", block)
        expectations = re.findall(r"Expected Result:\s*(.+)", block)
        work_items.append(
            {
                "id": work_item_id,
                "title": title_match.group(1).strip() if title_match else "",
                "type": type_match.group(1).strip() if type_match else "",
                "status": status_match.group(1).strip() if status_match else "",
                "step_count": len(steps),
                "expectation_count": len(expectations),
            }
        )

    lines = ["POLARION TEST-DRAFT PRECHECK"]
    if work_items:
        lines.append(f"- Candidate work items parsed: {len(work_items)}")
        for item in work_items[:12]:
            lines.append(
                f"- {item['id']}: type={item['type'] or 'unknown'}, status={item['status'] or 'unknown'}, "
                f"steps={item['step_count']}, expected_results={item['expectation_count']}, title={item['title'] or '(no title)'}"
            )
    else:
        lines.append("- No structured Polarion work-item blocks were parsed; rely on the original text context.")

    return "=== POLARION TEST-DRAFT PRECHECK ===\n" + "\n".join(lines) + "\n\n=== ORIGINAL SOURCE ===\n" + text


def prepare_sdlc_ba_test_corpus(document_text: str) -> str:
    """Pre-process a corpus for the SDLC BA & Test Pipeline analysis.

    Extracts Jira story IDs, Polarion work-item IDs, MSCM deliverable references,
    and acceptance-criteria fragments to give the LLM a structured precheck header.
    """
    text = (document_text or "").strip()
    if not text:
        return ""

    # --- Jira story IDs ---
    jira_ids = re.findall(
        r"\b([A-Z][A-Z0-9]{1,10}-\d{1,6})\b",  # e.g. US-123, STORY-456, MDG-789
        text,
    )
    unique_jira = _unique_keep_order(jira_ids)[:30]

    # --- Polarion work-item IDs ---
    polarion_ids = re.findall(
        r"\b(?:REQ|TC|WI|TEST|SPEC|TS|UR|SR|TR|TD|SRD)[-_]?\d{2,8}\b",
        text,
        re.IGNORECASE,
    )
    unique_polarion = _unique_keep_order([p.upper() for p in polarion_ids])[:30]

    # --- Polarion work-item blocks (structured loader format) ---
    polarion_work_items = []
    for block in re.split(r"\n--- Work Item:\s*", text):
        block = block.strip()
        if not block or block.startswith("Total work items:"):
            continue
        lines = block.splitlines()
        wi_id = lines[0].strip(" -")
        title_m = re.search(r"\bTitle:\s*(.+)", block)
        type_m = re.search(r"\bType:\s*(.+)", block)
        status_m = re.search(r"\bStatus:\s*(.+)", block)
        steps = re.findall(r"Step\s+([^:]+):\s*(.+)", block)
        expectations = re.findall(r"Expected Result:\s*(.+)", block)
        polarion_work_items.append({
            "id": wi_id,
            "title": title_m.group(1).strip() if title_m else "",
            "type": type_m.group(1).strip() if type_m else "",
            "status": status_m.group(1).strip() if status_m else "",
            "step_count": len(steps),
            "expectation_count": len(expectations),
        })

    # --- MSCM deliverables mentioned ---
    _mscm_terms = [
        "Business Requirements Specification", "BRS",
        "System Requirements Specification", "SRS",
        "Test Plan", "Test Script", "UAT",
        "Traceability Matrix", "MSCM", "SolMan", "D2",
        "HP ALM", "Tricentis", "Jira", "GitLab", "UiPath",
        "Polarion", "SDLC", "SME", "BA Agent", "Tester Agent",
    ]
    detected_tools = []
    for term in _mscm_terms:
        if re.search(re.escape(term), text, re.IGNORECASE):
            detected_tools.append(term)

    # --- Acceptance criteria / requirement fragments ---
    req_lines = []
    for line in text.splitlines():
        stripped = line.strip()
        if re.search(
            r"\b(shall|must|will|should|the system|user story|acceptance criteria|given|when|then|as a|in order to)\b",
            stripped,
            re.IGNORECASE,
        ) and 20 < len(stripped) < 300:
            req_lines.append(stripped)
    unique_req_lines = _unique_keep_order(req_lines)[:20]

    # --- Assemble precheck header ---
    precheck_lines = ["SDLC BA & TEST PIPELINE PRECHECK"]
    precheck_lines.append(f"- Corpus size: {len(text):,} characters")

    if unique_jira:
        precheck_lines.append(f"- Jira/project IDs detected ({len(unique_jira)}): {', '.join(unique_jira[:15])}")
    else:
        precheck_lines.append("- Jira/project IDs: none detected (check source documents)")

    if unique_polarion:
        precheck_lines.append(f"- Polarion work-item IDs detected ({len(unique_polarion)}): {', '.join(unique_polarion[:15])}")
    else:
        precheck_lines.append("- Polarion work-item IDs: none detected in structured format")

    if polarion_work_items:
        precheck_lines.append(f"- Structured Polarion work-item blocks parsed: {len(polarion_work_items)}")
        for wi in polarion_work_items[:8]:
            precheck_lines.append(
                f"  • {wi['id']}: type={wi['type'] or '?'}, status={wi['status'] or '?'}, "
                f"steps={wi['step_count']}, expected_results={wi['expectation_count']}, title={wi['title'] or '(no title)'}"
            )
    else:
        precheck_lines.append("- Structured Polarion blocks: none (use Polarion loader tab to fetch work items)")

    if detected_tools:
        precheck_lines.append(f"- Tools/deliverables referenced in corpus: {', '.join(detected_tools)}")

    if unique_req_lines:
        precheck_lines.append(f"- Sample requirement/acceptance-criteria fragments ({len(unique_req_lines)} found):")
        for req in unique_req_lines[:6]:
            precheck_lines.append(f"  • {req[:120]}")

    precheck = "\n".join(precheck_lines)
    return (
        "=== SDLC BA & TEST PIPELINE PRECHECK ===\n"
        f"{precheck}\n\n"
        "=== SOURCE CORPUS ===\n"
        f"{text}"
    )


def prepare_mcp_roadmap_corpus(document_text: str) -> str:
    text = (document_text or "").strip()
    if text:
        project_context = (
            "Project-specific context supplied by the user or loaded documents:\n"
            f"{_trim_text(text, 5000)}"
        )
    else:
        project_context = "No additional project-specific context was supplied. Base the roadmap on the current application capabilities and gaps."

    return (
        "=== CURRENT APPLICATION CAPABILITIES ===\n"
        f"{CURRENT_AUTOMATION_CAPABILITIES.strip()}\n\n"
        "=== ROADMAP REQUEST CONTEXT ===\n"
        f"{project_context}"
    )


def prepare_req_decomposition_corpus(document_text: str) -> str:
    """Pre-process a single high-level requirement (or short corpus) for
    the Requirement Decomposition & Test Design analysis.

    Ensures the LLM receives a clearly labelled context block so it treats
    the input as the HIGH-LEVEL REQUIREMENT to decompose rather than a
    document to summarise.
    """
    text = (document_text or "").strip()
    if not text:
        return ""

    # Extract any 'shall' statements that look like the primary requirement(s)
    shall_lines = []
    for line in text.splitlines():
        stripped = line.strip()
        if re.search(r"\bshall\b", stripped, re.IGNORECASE) and 10 < len(stripped) < 500:
            shall_lines.append(stripped)
    unique_shall = _unique_keep_order(shall_lines)[:10]

    header_lines = [
        "=== REQUIREMENT DECOMPOSITION INPUT ===",
        "",
        "The text below contains the HIGH-LEVEL REQUIREMENT(S) to be decomposed.",
        "Treat each 'shall' statement as a single high-level requirement.",
        "Perform the full decomposition: sub-system requirements → GUI design → test cases.",
        "",
    ]
    if unique_shall:
        header_lines.append(
            f"Detected {len(unique_shall)} high-level requirement statement(s):"
        )
        for s in unique_shall:
            header_lines.append(f"  • {s}")
        header_lines.append("")

    return (
        "\n".join(header_lines)
        + "\n=== FULL INPUT TEXT ===\n"
        + text
    )


def prepare_api_test_gen_corpus(document_text: str) -> str:
    """Pre-process an OpenAPI spec (JSON/YAML) and optional existing test/design context
    for the API Test Automation Generator analysis profile.

    Builds a structured header summarising detected endpoints, auth scheme,
    existing test framework, and existing test count (so the LLM skips duplicates).
    """
    text = (document_text or "").strip()
    if not text:
        return ""

    # ── Endpoint detection ────────────────────────────────────────────────
    http_methods = {"get", "post", "put", "patch", "delete", "options", "head"}
    endpoints_found = []
    # JSON-style:  "/path": {
    for m in re.finditer(r'"(/[^"]+)"\s*:', text):
        path = m.group(1)
        window = text[m.start():m.start() + 400]
        methods = [mth.upper() for mth in http_methods
                   if f'"{mth}"' in window or f"  {mth}:" in window]
        for mth in (methods or ["?"]):
            entry = f"{mth} {path}"
            if entry not in endpoints_found:
                endpoints_found.append(entry)
    # YAML-style:  /path:
    for m in re.finditer(r"^  (/\S+)\s*:", text, re.MULTILINE):
        path = m.group(1)
        window = text[m.start():m.start() + 400]
        methods = [mth.upper() for mth in http_methods if f"  {mth}:" in window]
        for mth in methods:
            entry = f"{mth} {path}"
            if entry not in endpoints_found:
                endpoints_found.append(entry)

    # ── Auth scheme detection ─────────────────────────────────────────────
    auth_hints = []
    if re.search(r"bearer|oauth|jwt", text, re.IGNORECASE):
        auth_hints.append("Bearer / OAuth JWT")
    if re.search(r"api.?key|x-api-key|subscription.?key", text, re.IGNORECASE):
        auth_hints.append("API Key / Subscription Key")
    if re.search(r"basic auth", text, re.IGNORECASE):
        auth_hints.append("HTTP Basic Auth")

    # ── Test framework detection ───────────────────────────────────────────
    framework_hint = "Python pytest (default)"
    if re.search(r"@Test|TestNG|import org\.testng", text):
        framework_hint = "Java TestNG"
    elif re.search(r"@pytest|import pytest|def test_", text):
        framework_hint = "Python pytest"
    elif re.search(r"describe\(|jest|mocha", text):
        framework_hint = "JavaScript Jest/Mocha"
    elif re.search(r"\[Test\]|NUnit|xUnit|MSTest", text):
        framework_hint = "C# NUnit/xUnit/MSTest"
    elif re.search(r"RSpec", text):
        framework_hint = "Ruby RSpec"

    # ── Existing test count ────────────────────────────────────────────────
    existing_count = len(re.findall(r"def test_\w+|@Test\s*\n", text))

    # ── Precheck header ────────────────────────────────────────────────────
    lines = ["=== API TEST AUTOMATION GENERATOR \u2014 PRECHECK SUMMARY ===", ""]
    if endpoints_found:
        lines.append(f"Detected {len(endpoints_found)} endpoint(s):")
        for ep in endpoints_found[:30]:
            lines.append(f"  \u2022 {ep}")
        if len(endpoints_found) > 30:
            lines.append(f"  \u2026 and {len(endpoints_found) - 30} more")
    else:
        lines.append("No endpoints auto-detected \u2014 will rely on full spec text below.")
    lines.append("")
    lines.append(
        f"Detected auth scheme(s): "
        f"{', '.join(auth_hints) if auth_hints else 'None detected \u2014 infer from spec'}"
    )
    lines.append(f"Detected test framework: {framework_hint}")
    lines.append(
        f"Existing test methods found: {existing_count} \u2014 SKIP any with matching intent"
    )
    lines.append("")
    lines.append("INSTRUCTIONS TO LLM:")
    lines.append(
        "  1. Parse the full spec below and generate test cases for ALL endpoints listed above."
    )
    lines.append(
        "  2. Generate code using the detected framework (Python pytest if undetected)."
    )
    lines.append("  3. DO NOT regenerate test methods that already exist.")
    lines.append(
        "  4. Follow mandatory output: API Overview \u2192 Test Case Plan \u2192 "
        "Generated Code \u2192 Skip Register \u2192 Coverage Matrix \u2192 Setup Instructions."
    )
    lines.append("")

    return (
        "\n".join(lines)
        + "\n=== FULL SPEC / CONTEXT ===\n"
        + text
    )


# =============================================================================
#  NEW CORPUS PRE-PROCESSORS (v2 enhancement profiles)
# =============================================================================


def prepare_sfmea_review_corpus(document_text: str) -> str:
    """Pre-process corpus for Software FMEA (SFMEA) review.

    Detects RPN values, IEC 62304 safety class mentions, software failure modes,
    SOUP references, error-handling signals, and V&V test references.
    """
    text = (document_text or "").strip()
    if not text:
        return ""
    # RPN detection
    rpn_values = [int(m.group(1)) for m in re.finditer(r"RPN[:\s=]+(\d+)", text, re.IGNORECASE)]
    high_rpn = [v for v in rpn_values if v > 100]
    # IEC 62304 safety class
    class_c = len(re.findall(r"\bclass\s*C\b|\bsafety class C\b", text, re.IGNORECASE))
    class_b = len(re.findall(r"\bclass\s*B\b|\bsafety class B\b", text, re.IGNORECASE))
    class_a = len(re.findall(r"\bclass\s*A\b|\bsafety class A\b", text, re.IGNORECASE))
    # Software failure modes / anomalies
    sw_fm_count = len(re.findall(
        r"failure mode|sw anomaly|software anomaly|software failure|defect|software error",
        text, re.IGNORECASE
    ))
    # Detection controls
    error_handling = len(re.findall(
        r"error handling|exception handling|watchdog|timeout|input validation|boundary check"
        r"|defensive\s+cod|sanity check|range check|CRC|checksum",
        text, re.IGNORECASE
    ))
    # SOUP detection
    soup_count = len(re.findall(r"\bSOUP\b|third.party\s+software|open.source\s+library", text, re.IGNORECASE))
    soup_names = list(dict.fromkeys(re.findall(
        r"\bSOUP[:\s]+([A-Za-z0-9_./-]+)|library[:\s]+([A-Za-z0-9_./-]+)", text
    )))[:10]
    # V&V test references
    vv_refs = len(re.findall(r"\bSV&V\b|\bsvv\b|\bsoftware test\b|\bunit test\b|\bintegration test\b", text, re.IGNORECASE))
    # High severity
    sev_high = len(re.findall(r"\bSeverity\b[:\s]+(?:9|10)\b|\bS\s*=\s*(?:9|10)\b", text, re.IGNORECASE))
    soup_label = ", ".join(
        next(x for x in pair if x) for pair in soup_names if any(soup_names)
    ) if soup_names else "None detected"
    lines = [
        "=== SOFTWARE FMEA (SFMEA) REVIEW -- PRECHECK ===",
        (
            f"RPN values found: {len(rpn_values)} | High-RPN (>100): {len(high_rpn)}"
            f" | Values: {sorted(set(high_rpn), reverse=True)[:10]}"
        ),
        f"High-severity mentions (S>=9): {sev_high}",
        f"SW failure modes / anomalies: {sw_fm_count}",
        f"IEC 62304 Safety Class — A: {class_a} | B: {class_b} | C: {class_c}",
        f"SW detection controls (error handling / watchdog / validation): {error_handling}",
        f"SOUP / third-party SW references: {soup_count} — {soup_label}",
        f"SW V&V test references: {vv_refs}",
        "",
        "=== SOURCE CORPUS ===",
        text,
    ]
    return "\n".join(lines)


def prepare_dfmea_review_corpus(document_text: str) -> str:
    text = (document_text or "").strip()
    if not text:
        return ""
    rpn_values = [int(m.group(1)) for m in re.finditer(r"RPN[:\s=]+(\d+)", text, re.IGNORECASE)]
    high_rpn = [v for v in rpn_values if v > 100]
    sev_high = len(re.findall(r"\bSeverity\b[:\s]+(?:9|10)\b|\bS\s*=\s*(?:9|10)\b", text, re.IGNORECASE))
    fm_count = len(re.findall(r"failure mode|fail mode|failure mechanism", text, re.IGNORECASE))
    lines = [
        "=== DFMEA RISK REVIEW -- PRECHECK ===",
        (
            f"RPN values found: {len(rpn_values)} | High-RPN (>100): {len(high_rpn)}"
            f" | Values: {sorted(set(high_rpn), reverse=True)[:10]}"
        ),
        f"High-severity mentions (S>=9): {sev_high}",
        f"Failure mode references: {fm_count}",
        "",
        "=== SOURCE CORPUS ===",
        text,
    ]
    return "\n".join(lines)


def _format_capa_precheck(text: str) -> str:
    """Build a structured evidence-tier precheck header for CAPA / NCR corpus.

    Detects four tiers:
      Tier 1 — Problem Statement / Complaint Description (what triggered the CAPA)
      Tier 2 — CAPA Records / NCR Content (corrective/preventive action entries)
      Tier 3a — Containment / Immediate Actions
      Tier 3b — Supporting Evidence (complaint files, device logs, audit findings)
      Tier 4  — Effectiveness Check / CAPA Close-out
    """
    has_problem = bool(re.search(
        r'problem\s+statement|complaint\s+description|event\s+description'
        r'|nonconformance\s+description|defect\s+description|issue\s+description'
        r'|reported\s+event|symptom',
        text, re.IGNORECASE))
    has_capa = bool(re.search(
        r'\bCAPA[-\s]?\d+\b|\bCA[-\s]?\d{4,}\b|\bNCR[-\s]?\d+\b'
        r'|corrective\s+action|preventive\s+action|root\s+cause',
        text, re.IGNORECASE))
    has_containment = bool(re.search(
        r'containment|immediate\s+action|interim\s+fix|quarantine|\bhold\b',
        text, re.IGNORECASE))
    has_supporting = bool(re.search(
        r'\.log\b|audit\s+(?:log|finding)|complaint\s+(?:file|record|data)'
        r'|field\s+report|service\s+report|device\s+log|event\s+log|error\s+log'
        r'|\.evtx\b|\.gfh\b|\.ggfh\b|\.nfo\b|\.svclog\b',
        text, re.IGNORECASE))
    has_effectiveness = bool(re.search(
        r'effectiveness\s+(?:check|review|verification)|capa\s+close',
        text, re.IGNORECASE))

    capa_count  = len(re.findall(r'\bCAPA[-\s]?\d+\b|\bCA[-\s]?\d{4,}\b|\bNCR[-\s]?\d+\b', text, re.IGNORECASE))
    overdue_cnt = len(re.findall(r'overdue|past\s+due|exceeded.*deadline|not completed.*by', text, re.IGNORECASE))

    def _flag(present, label, warn=""):
        if not present:
            return f"  ⚠️ {label}: NOT DETECTED IN CORPUS"
        suffix = f" (⚠️ {warn})" if warn else ""
        return f"  ✓ {label}: detected{suffix}"

    lines = [
        "MEDTRONIC CAPA / QUALITY RECORD PRECHECK",
        "Evidence tier detection:",
        _flag(has_problem,       "Tier 1 — Problem Statement / Complaint Description"),
        _flag(has_capa,          "Tier 2 — CAPA Records / NCR / Root Cause Content"),
        _flag(has_containment,   "Tier 3a — Containment / Immediate Actions"),
        _flag(has_supporting,    "Tier 3b — Supporting Evidence (logs, complaints, audits)"),
        _flag(has_effectiveness, "Tier 4  — Effectiveness Check / CAPA Close-out"),
        "",
        f"  CAPA/NCR record references detected: {capa_count}",
        f"  Overdue indicators detected: {overdue_cnt}",
        f"  Total corpus lines: {len(text.splitlines())}",
    ]
    if overdue_cnt:
        lines.append(f"  ⚠️ RULE [OVERDUE ACTIONS]: {overdue_cnt} overdue indicator(s) found — escalation required.")
    if not has_effectiveness and capa_count > 0:
        lines.append("  ⚠️ RULE [EFFECTIVENESS CHECK MISSING]: No effectiveness verification found — mandatory for FDA/ISO 13485 CAPA close-out.")

    # ── RCA method and Human Factors signals ─────────────────────────────────
    rca_method    = bool(_RE_RCA_METHOD.search(text))
    human_factors = bool(_RE_HUMAN_FACTORS.search(text))
    recurrence    = bool(_RE_RECURRENCE.search(text))
    sw_versions   = _extract_sw_versions(text)

    if rca_method:
        lines.append("  ✓ RULE [RCA METHOD]: Structured RCA method (5 Whys / Fishbone / FTA) detected in corpus.")
    else:
        lines.append("  ⚠️ RULE [RCA METHOD MISSING]: No structured RCA method (5 Whys, Fishbone, FTA) found. Root cause may be symptomatic, not systemic.")

    if human_factors:
        lines.append("  ✓ RULE [HUMAN FACTORS]: Human factors / use-error signals detected — ensure UI and IFU were reviewed as contributing factors.")
    if recurrence:
        lines.append("  ⚠️ RULE [RECURRENCE]: Recurrence / repeat failure keywords found — systemic CAPA and management review required.")
    if sw_versions:
        lines.append(f"  ✓ RULE [VERSION]: SW/firmware versions in corpus — {', '.join(sw_versions)}.")

    return "\n".join(lines)


def _format_complaint_mdr_precheck(text: str) -> str:
    """Build a structured evidence-tier precheck header for Complaint / MDR corpus.

    Detects five tiers:
      Tier 1 — Complaint Description / Problem Statement
      Tier 2 — Device Logs / Event Logs / Error Logs (any file type)
      Tier 3 — MDR / Vigilance Reportability Data
      Tier 4 — Lot / Serial Number Traceability
      Tier 5 — Investigation / Root Cause / Disposition
    """
    has_complaint = bool(re.search(
        r'complaint\s+description|event\s+description|problem\s+statement'
        r'|adverse\s+event|reported\s+event|patient\s+report|symptom',
        text, re.IGNORECASE))
    has_logs = bool(re.search(
        r'device\s+log|event\s+log|error\s+log|\.log\b|\.evtx\b|\.gfh\b|\.ggfh\b'
        r'|audit\s+log|WS_Events|PatchAgent|TrayApp|\.svclog\b|\.nfo\b',
        text, re.IGNORECASE))
    has_mdr = bool(re.search(
        r'\bMDR\b|MedWatch|Vigilance|adverse\s+event|reportable|death|serious\s+injur',
        text, re.IGNORECASE))
    has_lot = bool(re.search(
        r'\bLOT[-\s]?[A-Z0-9]{4,}\b|\bLot[:\s]+[A-Z0-9]{4,}\b'
        r'|\bSerial[:\s]+[A-Z0-9]{4,}\b|\bSN[:\s]+[A-Z0-9]{4,}\b',
        text, re.IGNORECASE))
    has_investigation = bool(re.search(
        r'investigation|root\s+cause|failure\s+mode|disposition|assessment',
        text, re.IGNORECASE))

    mdr_count      = len(re.findall(r'\bMDR\b|MedWatch|Vigilance', text, re.IGNORECASE))
    complaint_ids  = len(re.findall(r'Complaint\s*(?:ID|#|No\.?)[:\s]+\S+', text, re.IGNORECASE))

    def _flag(present, label, warn=""):
        if not present:
            return f"  ⚠️ {label}: NOT DETECTED IN CORPUS"
        suffix = f" (⚠️ {warn})" if warn else ""
        return f"  ✓ {label}: detected{suffix}"

    lines = [
        "MEDTRONIC COMPLAINT / MDR PRECHECK",
        "Evidence tier detection:",
        _flag(has_complaint,      "Tier 1 — Complaint Description / Problem Statement"),
        _flag(has_logs,           "Tier 2 — Device Logs / Event Logs / Error Logs"),
        _flag(has_mdr,            "Tier 3 — MDR / Vigilance Reportability Data"),
        _flag(has_lot,            "Tier 4 — Lot / Serial Number Traceability"),
        _flag(has_investigation,  "Tier 5 — Investigation / Root Cause / Disposition"),
        "",
        f"  MDR/Vigilance signal count: {mdr_count}",
        f"  Complaint ID references: {complaint_ids}",
        f"  Total corpus lines: {len(text.splitlines())}",
    ]
    if has_mdr and not has_investigation:
        lines.append("  ⚠️ RULE [MDR WITHOUT INVESTIGATION]: MDR-level signals detected but no investigation/disposition found — regulatory risk.")
    if has_mdr and not has_lot:
        lines.append("  ⚠️ RULE [MISSING TRACEABILITY]: No lot/serial number found — product traceability cannot be established for MDR submission.")

    # ── Extended data-integrity and scope checks ──────────────────────────────
    gap_info    = _detect_log_gaps(text)
    sw_versions = _extract_sw_versions(text)
    env_signals = _detect_environment_signals(text)
    recurrence  = bool(_RE_RECURRENCE.search(text))

    if gap_info["gap_count"] > 0:
        lines.append(
            f"  ⚠️ RULE [LOG CONTINUITY]: {gap_info['gap_count']} timestamp gap(s) > 30 min "
            f"(largest: {gap_info['max_gap_min']} min). Verify log completeness before trend analysis."
        )
    if sw_versions:
        lines.append(f"  ✓ RULE [VERSION CORRELATION]: SW/firmware — {', '.join(sw_versions)}. Verify matches complaint product version.")
    else:
        lines.append("  ⚠️ RULE [VERSION CORRELATION]: No SW/firmware version found — scope of impact by release cannot be assessed.")
    if env_signals:
        lines.append(f"  ✓ RULE [ENVIRONMENT]: Clinical environment signals — {', '.join(env_signals)}. Consider as contributing factor.")
    if recurrence:
        lines.append("  ⚠️ RULE [RECURRENCE / TREND]: Similar complaint or recurring failure signals found — trending analysis and systemic CAPA required.")

    return "\n".join(lines)


def prepare_capa_intelligence_corpus(document_text: str) -> str:
    text = (document_text or "").strip()
    if not text:
        return ""
    precheck = _format_capa_precheck(text)
    # Also collect quick-reference IDs for the header
    capa_ids = list(set(re.findall(
        r"\bCAPA[-\s]?\d+\b|\bCA[-\s]?\d{4,}\b|\bNCR[-\s]?\d+\b", text, re.IGNORECASE
    )))
    suffix = "..." if len(capa_ids) > 15 else ""
    id_line = f"CAPA/NCR IDs in corpus: {len(capa_ids)} — {', '.join(capa_ids[:15])}{suffix}" if capa_ids else "No CAPA/NCR IDs extracted."
    return (
        "=== MEDTRONIC CAPA / QUALITY RECORD PRECHECK ===\n"
        f"{precheck}\n"
        f"  {id_line}\n\n"
        "=== FULL ORIGINAL CORPUS (Problem Statement + CAPA Records + Supporting Evidence) ===\n"
        f"{text}"
    )


def prepare_complaint_mdr_corpus(document_text: str) -> str:
    text = (document_text or "").strip()
    if not text:
        return ""
    precheck = _format_complaint_mdr_precheck(text)
    # Quick-reference lot/serial and MDR counts for the header
    lots = list(set(re.findall(
        r"\bLOT[-\s]?[A-Z0-9]{4,12}\b|\bLot[:\s]+[A-Z0-9]{4,12}\b", text, re.IGNORECASE
    )))
    comp_count = len(re.findall(r"\bComplaint\s*(?:ID|#|No\.?)[:\s]+\S+\b", text, re.IGNORECASE))
    lot_suffix = "..." if len(lots) > 10 else ""
    lot_line = f"Lot numbers: {len(lots)} — {', '.join(lots[:10])}{lot_suffix}" if lots else "No lot numbers extracted."
    return (
        "=== MEDTRONIC COMPLAINT / MDR PRECHECK ===\n"
        f"{precheck}\n"
        f"  Complaint/Event IDs: {comp_count} | {lot_line}\n\n"
        "=== FULL ORIGINAL CORPUS (Complaint Descriptions + Device Logs + Supporting Data) ===\n"
        f"{text}"
    )


def prepare_design_change_corpus(document_text: str) -> str:
    text = (document_text or "").strip()
    if not text:
        return ""
    ec_ids = list(set(re.findall(
        r"\bEC[-\s]?\d{4,}\b|\bECO[-\s]?\d{4,}\b|\bDR[-\s]?\d{4,}\b", text, re.IGNORECASE
    )))
    req_ids = list(set(re.findall(
        r"\bREQ[-\s]?\d+\b|\bSRS[-\s]?\d+\b|\bHS[-\s]?\d+\b", text, re.IGNORECASE
    )))
    reg_signals = len(re.findall(
        r"510\s*\(?k\)?|substantial equivalence|PMA|CE mark|notif.*body", text, re.IGNORECASE
    ))
    lines = [
        "=== DESIGN CHANGE IMPACT -- PRECHECK ===",
        f"EC/ECO/DR numbers: {len(ec_ids)} -- {', '.join(ec_ids[:10])}",
        f"Requirement IDs: {len(req_ids)} -- {', '.join(req_ids[:15])}",
        f"Regulatory filing signals: {reg_signals}",
        "",
        "=== SOURCE CORPUS ===",
        text,
    ]
    return "\n".join(lines)


def prepare_test_exec_report_corpus(document_text: str) -> str:
    text = (document_text or "").strip()
    if not text:
        return ""
    step_count = len(re.findall(r"(?:Step|TC|Test Step)\s*[-#]?\s*\d+", text, re.IGNORECASE))
    pass_count = len(re.findall(r"\bPass\b|\bPassed\b|\bAccepted\b", text, re.IGNORECASE))
    fail_count = len(re.findall(r"\bFail\b|\bFailed\b|\bRejected\b|\bDeficiency\b", text, re.IGNORECASE))
    deviation_count = len(re.findall(r"\bDeviation\b|\bVariance\b", text, re.IGNORECASE))
    lines = [
        "=== TEST EXECUTION REPORT -- PRECHECK ===",
        f"Step/TC references: {step_count}",
        f"Pass: {pass_count} | Fail: {fail_count} | Deviations: {deviation_count}",
        "",
        "=== SOURCE CORPUS (PROTOCOL + RESULTS) ===",
        text,
    ]
    return "\n".join(lines)


def prepare_risk_mgmt_audit_corpus(document_text: str) -> str:
    text = (document_text or "").strip()
    if not text:
        return ""
    hazard_count = len(re.findall(r"\bHazard\b|\bHazardous situation\b", text, re.IGNORECASE))
    risk_control_count = len(re.findall(
        r"risk control|risk measure|protective measure|inherently safe", text, re.IGNORECASE
    ))
    residual_count = len(re.findall(r"residual risk", text, re.IGNORECASE))
    iso_refs = len(re.findall(r"ISO 14971|EN ISO 14971", text, re.IGNORECASE))
    lines = [
        "=== ISO 14971 RISK MANAGEMENT AUDIT -- PRECHECK ===",
        f"ISO 14971 references: {iso_refs} | Hazards: {hazard_count}",
        f"Risk controls: {risk_control_count} | Residual risks: {residual_count}",
        "",
        "=== SOURCE CORPUS ===",
        text,
    ]
    return "\n".join(lines)


# DISABLED — 510(k)/Tech File Gap Check not required at present. Uncomment to re-enable.
# def prepare_submission_gap_corpus(document_text: str) -> str:
#     text = (document_text or "").strip()
#     if not text:
#         return ""
#     pathway = "Unknown"
#     if re.search(r"510\s*\(?k\)?|substantial equivalence|predicate", text, re.IGNORECASE):
#         pathway = "FDA 510(k)"
#     elif re.search(r"PMA|premarket approval", text, re.IGNORECASE):
#         pathway = "FDA PMA"
#     elif re.search(r"CE mark|MDR.*technical|Annex II|Annex III", text, re.IGNORECASE):
#         pathway = "EU MDR Technical File"
#     standards = list(set(re.findall(r"(?:ISO|IEC|ASTM|ANSI|EN)\s+[\d:+/-]+", text)))
#     sections_found = []
#     for kw in ["intended use", "device description", "substantial equivalence",
#                 "performance testing", "biocompatibility", "sterility",
#                 "software", "labeling", "risk management"]:
#         if re.search(kw, text, re.IGNORECASE):
#             sections_found.append(kw.title())
#     suffix = "..." if len(standards) > 10 else ""
#     lines = [
#         "=== REGULATORY SUBMISSION GAP CHECK -- PRECHECK ===",
#         f"Pathway: {pathway}",
#         f"Standards cited: {len(standards)} -- {', '.join(standards[:10])}{suffix}",
#         f"Sections detected: {', '.join(sections_found) if sections_found else 'None auto-detected'}",
#         "",
#         "=== SOURCE CORPUS ===",
#         text,
#     ]
#     return "\n".join(lines)


def prepare_release_notes_corpus(document_text: str) -> str:
    text = (document_text or "").strip()
    if not text:
        return ""
    jira_ids = list(dict.fromkeys(re.findall(r"\b[A-Z]{2,8}-\d{2,6}\b", text)))
    bugs = len(re.findall(r"\bfix\b|\bbug\b|\bdefect\b|\bresolve\b", text, re.IGNORECASE))
    features = len(re.findall(r"\bfeature\b|\bnew\b|\badd\b|\bimplement\b", text, re.IGNORECASE))
    breaking = len(re.findall(r"\bbreaking\b|\bdeprecate\b|\bincompat\w+\b", text, re.IGNORECASE))
    suffix = "..." if len(jira_ids) > 15 else ""
    lines = [
        "=== RELEASE NOTES GENERATOR -- PRECHECK ===",
        f"JIRA IDs: {len(jira_ids)} -- {', '.join(jira_ids[:15])}{suffix}",
        f"Bug-fix: {bugs} | Feature: {features} | Breaking: {breaking}",
        "",
        "=== SOURCE CORPUS ===",
        text,
    ]
    return "\n".join(lines)


def prepare_code_review_corpus(document_text: str) -> str:
    text = (document_text or "").strip()
    if not text:
        return ""
    func_count = len(re.findall(r"^\s*def \w+|^\s*function \w+", text, re.MULTILINE))
    docstring_count = len(re.findall(r'def \w+[^:]*:\s*\n\s*"""', text))
    bare_except = len(re.findall(r"^\s*except\s*:", text, re.MULTILINE))
    todo_count = len(re.findall(r"\bTODO\b|\bFIXME\b|\bHACK\b", text, re.IGNORECASE))
    missing_docs = max(0, func_count - docstring_count)
    lines = [
        "=== CODE REVIEW / IEC 62304 -- PRECHECK ===",
        f"Functions: {func_count} | Documented: {docstring_count} | Undocumented: {missing_docs}",
        f"Bare excepts: {bare_except} | TODO/FIXME/HACK items: {todo_count}",
        "",
        "=== SOURCE CODE ===",
        text,
    ]
    return "\n".join(lines)


# DISABLED — OQ/PQ Protocol Generator not required at present. Uncomment to re-enable.
# def prepare_oq_pq_gen_corpus(document_text: str) -> str:
#     text = (document_text or "").strip()
#     if not text:
#         return ""
#     shall_lines = [
#         line.strip() for line in text.splitlines()
#         if re.search(r"\bshall\b", line, re.IGNORECASE) and 10 < len(line.strip()) < 500
#     ]
#     unique_shall = list(dict.fromkeys(shall_lines))[:30]
#     ac_count = len(re.findall(
#         r"acceptance criteria|pass criteria|within.*[+/-]|not.*exceed", text, re.IGNORECASE
#     ))
#     req_ids = list(set(re.findall(
#         r"\bURS[-\s]?\d+\b|\bSRS[-\s]?\d+\b|\bREQ[-\s]?\d+\b", text, re.IGNORECASE
#     )))
#     suffix = "..." if len(req_ids) > 10 else ""
#     lines = [
#         "=== OQ/PQ PROTOCOL GENERATOR -- PRECHECK ===",
#         f"Shall statements: {len(unique_shall)}",
#         f"Acceptance criteria signals: {ac_count}",
#         f"Requirement IDs: {len(req_ids)} -- {', '.join(req_ids[:10])}{suffix}",
#         "",
#     ]
#     if unique_shall:
#         lines.append("Sample shall statements:")
#         for s in unique_shall[:10]:
#             lines.append(f"  - {s[:150]}")
#         lines.append("")
#     lines += ["=== FULL REQUIREMENTS TEXT ===", text]
#     return "\n".join(lines)

