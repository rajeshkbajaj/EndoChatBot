import json
import re
from pathlib import Path


_MANIFEST_PATH = Path(__file__).with_name("agent_manifest.json")
_ACTION = re.compile(
    r"\b(run|perform|conduct|start|analy[sz]e|review|assess|generate|create|draft|"
    r"triage|decompose|verify|compare|categorize|categorise|build|prepare)\b",
    re.IGNORECASE,
)

_POLARION_PRODUCT = re.compile(
    r"\b(?:mano[\s_-]*(?:scan|view)|endo[\s_-]*flip|bravo(?:[\s_-]*genesis)?|polarion)\b",
    re.IGNORECASE,
)
_POLARION_ITEM = re.compile(r"\b(?:mans|mano)-\d+\b", re.IGNORECASE)
_FOLLOWUP_REFERENCE = re.compile(
    r"\b(?:it|its|itself|they|them|their|theirs|this|that|these|those|above|previous|same)\b",
    re.IGNORECASE,
)


def route_chat_source(question, project_id="", history=None):
    text = question or ""
    if _POLARION_PRODUCT.search(text) or _POLARION_ITEM.search(text):
        return "polarion"
    project_id = (project_id or "").strip()
    if project_id and re.fullmatch(r"[A-Za-z0-9_]+", project_id):
        if re.search(rf"\b{re.escape(project_id)}-\d+\b", text, re.IGNORECASE):
            return "polarion"
    if _FOLLOWUP_REFERENCE.search(text):
        for message in reversed(history or []):
            if message.get("role") == "user":
                if message.get("source") == "polarion":
                    return "polarion"
                break
    return "gpt"


_ROUTE_RULES = (
    ("catalog_requirement_coverage", re.compile(r"requirement coverage|coverage matrix|traceability review", re.I)),
    ("catalog_functional_spec", re.compile(r"functional spec(?:ification)?|specification draft", re.I)),
    ("catalog_test_failure_triage", re.compile(r"test failure triage|pipeline failure|build failure triage|triage\b.*\bfailures?", re.I)),
    ("catalog_data_analytics", re.compile(r"power\s*bi|powerbi|dashboard prep|data analytics", re.I)),
    ("vv", re.compile(r"\bv\s*&\s*v\b|verification and validation|traceability analysis", re.I)),
    ("fo", re.compile(r"field observation|complaint|service report|capa", re.I)),
    ("structured_logs", re.compile(r"structured log|telemetry analysis|log anomalies", re.I)),
    ("image_verify", re.compile(r"image verification|verify (?:the )?(?:image|photo|screenshot)|drawing comparison", re.I)),
    ("polarion_draft", re.compile(r"polarion.*(?:test|draft)|(?:test|draft).*polarion", re.I)),
    ("sdlc_ba_test", re.compile(r"sdlc|tricentis|ba and test pipeline", re.I)),
    ("req_decomposition", re.compile(r"requirement decomposition|decompose(?:\s+(?:this|the|a))?\s+requirements?|subsystem requirements", re.I)),
    ("api_test_gen", re.compile(r"api test|openapi", re.I)),
    ("roadmap", re.compile(r"automation roadmap|mcp roadmap", re.I)),
    ("logs", re.compile(r"log categorization|log categorisation|categorize(?:\s+\w+){0,3}\s+logs|categorise(?:\s+\w+){0,3}\s+logs|log analysis", re.I)),
)

_PROFILE_EXECUTION = {
    "vv": {"needs": "loaded documents", "profile": "vv"},
    "fo": {"needs": "field observation, complaint, or service evidence", "profile": "fo"},
    "logs": {"needs": "logs or records", "profile": "logs"},
    "structured_logs": {"needs": "logs, traces, or issue records", "profile": "structured_logs"},
    "image_verify": {"needs": "loaded image evidence", "profile": "image_verify"},
    "polarion_draft": {"needs": "loaded Polarion work items or test content", "profile": "polarion_draft"},
    "roadmap": {"needs": "no documents", "profile": "roadmap"},
    "sdlc_ba_test": {"needs": "project documents and/or Polarion work items", "profile": "sdlc_ba_test"},
    "req_decomposition": {"needs": "a high-level requirement", "profile": "req_decomposition"},
    "api_test_gen": {"needs": "an OpenAPI JSON or YAML specification", "profile": "api_test_gen"},
}

_GUIDED_WORKFLOWS = {
    "catalog_requirement_coverage": "Use the Requirement Coverage Review controls to select evidence and set review scope.",
    "catalog_functional_spec": "Use the Functional Specification Generator controls to select evidence and set the draft scope.",
    "catalog_test_failure_triage": "Use the Test Failure Triage controls to select logs and provide optional pipeline context.",
    "catalog_data_analytics": "Upload and profile a workbook in Data Analytics, then explicitly approve sending its profile to GPT.",
}


def load_agent_catalog():
    manifest = json.loads(_MANIFEST_PATH.read_text(encoding="utf-8"))
    catalog = []
    for capability in manifest.get("capabilities", []):
        agent = dict(capability)
        if agent["id"] == "qa":
            agent["routing"] = "Default chat assistant"
        elif agent["id"] in _PROFILE_EXECUTION:
            agent["routing"] = "Automatic from explicit chat requests"
            agent["evidence"] = _PROFILE_EXECUTION[agent["id"]]["needs"]
        elif agent["id"] in _GUIDED_WORKFLOWS:
            agent["routing"] = "Guided workflow; keeps its source and consent controls"
        else:
            agent["routing"] = "Sidebar workflow"
        catalog.append(agent)
    return catalog


def route_question(question, mode="Automatic"):
    if mode == "Document Q&A":
        return {"capability_id": "qa", "automatic": False}
    if not _ACTION.search(question or ""):
        return {"capability_id": "qa", "automatic": True}
    for capability_id, pattern in _ROUTE_RULES:
        if pattern.search(question):
            return {
                "capability_id": capability_id,
                "automatic": True,
                "guided": capability_id in _GUIDED_WORKFLOWS,
            }
    return {"capability_id": "qa", "automatic": True}


def get_agent(capability_id):
    return next(
        (agent for agent in load_agent_catalog() if agent.get("id") == capability_id),
        {"id": capability_id, "name": capability_id.replace("_", " ").title()},
    )


def get_guided_workflow_message(capability_id):
    return _GUIDED_WORKFLOWS.get(capability_id)


def get_profile_execution(capability_id):
    return _PROFILE_EXECUTION.get(capability_id)


def dispatch_chat_route(
    route,
    *,
    qa_executor,
    profile_executor,
    image_executor,
    has_document,
    has_images,
):
    capability_id = route["capability_id"]
    if capability_id == "qa":
        return qa_executor(), None

    guided_message = get_guided_workflow_message(capability_id)
    if guided_message:
        agent_name = get_agent(capability_id)["name"]
        return (True, f"This request is routed to **{agent_name}**. {guided_message}"), None

    execution = get_profile_execution(capability_id)
    if execution is None:
        return (False, "This agent is listed in the catalog but has no chat execution configured."), None

    if capability_id == "image_verify":
        if not has_images:
            return (
                True,
                "This request is routed to **Image Verification**. Load an image and its acceptance criteria, then repeat the request.",
            ), None
        return (True, image_executor()), "image_verify"

    if capability_id != "roadmap" and not has_document:
        agent_name = get_agent(capability_id)["name"]
        return (
            True,
            f"This request is routed to **{agent_name}**. Load {execution['needs']} and repeat the request.",
        ), None

    return (True, profile_executor(execution["profile"])), execution["profile"]