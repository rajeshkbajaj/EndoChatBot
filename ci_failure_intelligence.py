import re
from collections import defaultdict
from typing import Any

from lxml import etree


MAX_RUN_FILES = 30
MAX_RUN_CHARS = 1_000_000
MAX_TEST_RESULTS = 20_000
MAX_FAILURE_GROUPS = 75

_FAILURE_PREFIX = re.compile(r"^\s*(?:FAILED|ERROR)\s+(.+?)(?:\s+-\s+(.*))?$", re.IGNORECASE)
_PASS_PREFIX = re.compile(r"^\s*PASSED?\s+(.+?)(?:\s+-\s+(.*))?$", re.IGNORECASE)
_TEST_FAILURE = re.compile(
    r"\b(?:test(?:case)?\s+)(?P<test>[\w./:\[\]-]+).*?\b(?P<status>failed|failure|error|timed?\s*out)\b(?::\s*(?P<message>.*))?",
    re.IGNORECASE,
)
_FAILURE_WORD = re.compile(r"\b(?:assertion\s+failed|exception|timed?\s*out|connection\s+refused|traceback)\b", re.IGNORECASE)
_GUID = re.compile(r"\b[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\b", re.IGNORECASE)
_TIMESTAMP = re.compile(r"\b\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}:\d{2}(?:\.\d+)?Z?\b")


def _local_name(element: Any) -> str:
    return etree.QName(element).localname.lower()


def _clean_message(value: str) -> str:
    return " ".join((value or "").split())[:500]


def _signature(value: str) -> str:
    text = _clean_message(value)
    text = _GUID.sub("<guid>", text)
    text = _TIMESTAMP.sub("<timestamp>", text)
    return text[:300] or "Failure details not reported"


def _stage_name(source: str, explicit_stage: str, metadata_stage: str = "") -> str:
    return (metadata_stage or explicit_stage or "Unspecified").strip()


def _record(source: str, stage: str, test: str, outcome: str, message: str, location: str, quote: str) -> dict[str, str]:
    details = _clean_message(message)
    return {
        "source": source,
        "stage": stage,
        "test": test or "(unattributed failure)",
        "outcome": outcome,
        "signature": _signature(details) if outcome == "failed" else "",
        "location": location,
        "quote": (quote or "").strip()[:500],
    }


def _parse_junit(root: Any, source: str, explicit_stage: str) -> list[dict[str, str]] | None:
    root_name = _local_name(root)
    if root_name not in {"testsuite", "testsuites"}:
        return None

    suites = [root] if root_name == "testsuite" else [node for node in root.iter() if _local_name(node) == "testsuite"]
    records = []
    for suite in suites:
        suite_stage = next((suite.get(key, "") for key in ("stage", "pipelineStage", "pipeline_stage") if suite.get(key)), "")
        stage = _stage_name(source, explicit_stage, suite_stage)
        for case in suite:
            if _local_name(case) != "testcase":
                continue
            name = case.get("name", "unknown test")
            class_name = case.get("classname", "")
            test_name = f"{class_name}.{name}" if class_name else name
            location = f"testcase {test_name}"
            children = {_local_name(child): child for child in case if _local_name(child) in {"failure", "error", "skipped"}}
            if "failure" in children or "error" in children:
                failure = children.get("failure")
                if failure is None:
                    failure = children.get("error")
                message = failure.get("message", "") or " ".join(" ".join(failure.itertext()).split())
                quote = message or _clean_message(" ".join(failure.itertext())) or "Failure reported without a message"
                records.append(_record(source, stage, test_name, "failed", message or quote, location, quote))
            elif "skipped" in children:
                continue
            else:
                records.append(_record(source, stage, test_name, "passed", "", location, f"{test_name}: passed"))
    return records


def _parse_trx(root: Any, source: str, explicit_stage: str) -> list[dict[str, str]] | None:
    if _local_name(root) not in {"testrun", "testresults"}:
        return None

    records = []
    for result in root.iter():
        if _local_name(result) != "unittestresult":
            continue
        test_name = result.get("testName", "unknown test")
        outcome = (result.get("outcome") or "").strip().lower()
        if outcome not in {"passed", "failed"}:
            continue
        stage = ""
        message = ""
        stack = ""
        for descendant in result.iter():
            name = _local_name(descendant)
            if name == "property" and (descendant.get("name") or descendant.get("Name") or "").lower() in {"stage", "pipelinestage", "pipeline_stage"}:
                stage = " ".join(descendant.itertext()).strip()
            elif name == "message":
                message = " ".join(descendant.itertext()).strip()
            elif name == "stacktrace":
                stack = " ".join(descendant.itertext()).strip()
        location = f"UnitTestResult {test_name}"
        quote = message or stack or f"{test_name}: {outcome}"
        records.append(_record(source, _stage_name(source, explicit_stage, stage), test_name, outcome, message or stack, location, quote))
    return records


def _parse_xml(content: str, source: str, explicit_stage: str) -> list[dict[str, str]] | None:
    encoded = content.encode("utf-8")
    if b"<!DOCTYPE" in encoded.upper():
        raise ValueError(f"{source}: DTD declarations are not supported in CI result XML.")
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False, recover=False)
    try:
        root = etree.fromstring(encoded, parser=parser)
    except etree.XMLSyntaxError:
        return None
    return _parse_junit(root, source, explicit_stage) or _parse_trx(root, source, explicit_stage)


def _parse_log(content: str, source: str, explicit_stage: str) -> list[dict[str, str]]:
    records = []
    stage = _stage_name(source, explicit_stage)
    for line_number, line in enumerate(content.splitlines(), 1):
        failure = _FAILURE_PREFIX.match(line)
        passed = _PASS_PREFIX.match(line)
        if failure:
            test_name, message = failure.group(1).strip(), failure.group(2) or line
            records.append(_record(source, stage, test_name, "failed", message, f"line {line_number}", line))
        elif passed:
            test_name = passed.group(1).strip()
            records.append(_record(source, stage, test_name, "passed", "", f"line {line_number}", line))
        else:
            match = _TEST_FAILURE.search(line)
            if match:
                test_name = match.group("test")
                message = match.group("message") or line
                records.append(_record(source, stage, test_name, "failed", message, f"line {line_number}", line))
            elif _FAILURE_WORD.search(line):
                records.append(_record(source, stage, "(unattributed failure)", "failed", line, f"line {line_number}", line))
    return records


def _classify_history(passed_runs: set[str], failed_runs: set[str]) -> tuple[str, str]:
    run_count = len(passed_runs | failed_runs)
    passed_only_runs = passed_runs - failed_runs
    if passed_only_runs and failed_runs and run_count >= 2:
        return "Intermittent pattern; possible flaky test", "High" if run_count >= 3 else "Moderate"
    if len(failed_runs) >= 2:
        return "Repeatable failure across uploaded runs", "High" if len(failed_runs) >= 3 else "Moderate"
    return "Single observed failure; history insufficient", "Low"


def analyze_ci_evidence(evidence_entries: list[dict[str, Any]], pipeline_stage: str = "") -> dict[str, Any]:
    if not evidence_entries:
        raise ValueError("Upload CI run artifacts or select loaded pipeline logs first.")
    if len(evidence_entries) > MAX_RUN_FILES:
        raise ValueError(f"Analyze at most {MAX_RUN_FILES} run artifacts at once.")

    records = []
    run_summaries = []
    unparsed_sources = []
    for entry in evidence_entries:
        source = (entry.get("name") or "unnamed run artifact").strip()
        source_stage = (entry.get("stage") or pipeline_stage).strip()
        content = entry.get("content") or ""
        if not isinstance(content, str):
            content = str(content)
        if len(content) > MAX_RUN_CHARS:
            raise ValueError(f"{source} exceeds {MAX_RUN_CHARS:,} characters. Split the artifact; no content was truncated.")
        parsed = _parse_xml(content, source, source_stage)
        source_records = parsed if parsed is not None else _parse_log(content, source, source_stage)
        if len(records) + len(source_records) > MAX_TEST_RESULTS:
            raise ValueError(f"CI analysis exceeds {MAX_TEST_RESULTS:,} test results. Split the run set; no results were dropped.")
        if not source_records:
            unparsed_sources.append(source)
        records.extend(source_records)
        run_summaries.append({
            "source": source,
            "pipeline_stages": sorted({record["stage"] for record in source_records}) or [source_stage or "Unspecified"],
            "passed": sum(record["outcome"] == "passed" for record in source_records),
            "failed": sum(record["outcome"] == "failed" for record in source_records),
            "result_records": len(source_records),
        })

    histories: dict[tuple[str, str], dict[str, set[str]]] = defaultdict(lambda: defaultdict(set))
    grouped_failures: dict[tuple[str, str, str], list[dict[str, str]]] = defaultdict(list)
    for record in records:
        histories[(record["stage"], record["test"])][record["source"]].add(record["outcome"])
        if record["outcome"] == "failed":
            grouped_failures[(record["stage"], record["test"], record["signature"])].append(record)

    groups = []
    for (stage, test_name, signature), failures in grouped_failures.items():
        failed_runs = {record["source"] for record in failures}
        outcomes = histories[(stage, test_name)]
        passed_runs = {source for source, statuses in outcomes.items() if "passed" in statuses}
        classification, confidence = _classify_history(passed_runs, failed_runs)
        evidence = [{
            "source": record["source"],
            "location": record["location"],
            "quote": record["quote"],
        } for record in failures[:3]]
        for source in sorted(passed_runs - failed_runs)[:1]:
            pass_record = next(record for record in records if record["source"] == source and record["stage"] == stage and record["test"] == test_name and record["outcome"] == "passed")
            evidence.append({"source": source, "location": pass_record["location"], "quote": pass_record["quote"]})
        groups.append({
            "pipeline_stage": stage,
            "test": test_name,
            "error_signature": signature,
            "classification": classification,
            "confidence": confidence,
            "failed_runs": sorted(failed_runs),
            "passed_runs": sorted(passed_runs),
            "evidence": evidence,
        })

    groups.sort(key=lambda group: (len(group["failed_runs"]), group["pipeline_stage"], group["test"]), reverse=True)
    limitations = []
    if unparsed_sources:
        limitations.append("No standard test outcomes or recognized failure lines were extracted from: " + ", ".join(unparsed_sources))
    if not pipeline_stage.strip() and any(record["stage"] == "Unspecified" for record in records):
        limitations.append("No pipeline stage was supplied; stage labels are Unspecified unless present in the report metadata.")
    if len(groups) > MAX_FAILURE_GROUPS:
        limitations.append(f"Only the first {MAX_FAILURE_GROUPS} failure groups are included in the model report.")

    return {
        "run_summaries": run_summaries,
        "failure_groups": groups[:MAX_FAILURE_GROUPS],
        "unparsed_sources": unparsed_sources,
        "limitations": limitations,
    }
