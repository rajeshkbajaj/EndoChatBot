import copy
import hashlib
import io
import json

import pandas as pd
import streamlit as st

from audit_log import log_interaction
from document_review import (
    BLUEPRINT_PROFILE, BLUEPRINT_SOURCES, DOCUMENT_TYPES, MAX_DOCUMENT_CHARS, MAX_FINDINGS_PER_REQUEST, MAX_INPUT_CHARS, QUALITY_LAYERS, ReviewResponseError,
    add_run, approval_blockers, approve, build_blueprint_checklist, build_review_batches,
    build_review_messages, delete_review, fingerprint, load_reviews, new_review, normalize_checklist,
    extract_structured_evidence, record_decisions, review_criteria, run_validated_review, save_review,
)
from response_export import export_response_to_docx_bytes


SECTION_CHECKS = {
    "UI Specification": [
        "Purpose and Scope: Are these template sections present and populated?",
        "UI Requirements: Is the section present with its required fields populated?",
        "Screens, Controls, and Navigation: Are required screen/control/navigation sections present and populated?",
        "Validation and Error Messages: Is the section present and are required entries populated?",
        "Accessibility and Localization: Are the applicable template sections present and populated, or marked N/A where allowed?",
        "References and Traceability: Are required reference and traceability sections present and populated?",
    ],
    "Design Specification": [
        "Purpose: Is the section present and does it clearly describe the document's purpose?",
        "Scope: Is the section present and does it define the feature, boundaries, objectives and applicable exclusions?",
        "Reference Documents: Is the section present and are applicable references identified accurately enough to locate them?",
        "Definitions / Acronyms: Is the section present and are relevant terms and abbreviations defined consistently?",
        "System Context and High-Level Architecture: Is the section present and does it explain the system context, architecture and relevant interactions?",
        "Design Constraints and Assumptions: Is the section present and are applicable regulatory, technical and operational constraints and assumptions described?",
        "Detailed Design: Components and Modules: Is the section present and does it describe responsibilities, interfaces, dependencies, behavior and traceability at an appropriate level?",
        "User Interface Detailed Design: Is the section present and are applicable screens, controls, navigation, validation and error behavior adequately described, or is non-applicability justified?",
        "Audit Trail Design: Is the section present and are applicable audit events and logging behavior described, or is non-applicability justified?",
        "Safety Controls and Alarms: Is the section present and are applicable safety controls, alarms and safe-state behavior described, or is non-applicability justified?",
        "Security and Privacy Design: Is the section present and are applicable security, authentication, authorization and privacy controls described, or is non-applicability justified?",
        "Logging, Diagnostics, and Maintainability: Is the section present and are applicable diagnostic, logging and maintenance considerations described?",
        "Interfaces to External Systems and Devices: Is the section present and are applicable external interfaces and dependencies described, or is non-applicability justified?",
        "Resource & Performance Considerations: Is the section present and are applicable resource, capacity and performance considerations described?",
        "SOUP/COTS and Open Source: Is the section present and are applicable third-party components and their relevant considerations identified, or is non-applicability justified?",
        "Software Failure Mode Analysis (SFMEA): Is the section present and are applicable failure modes and risk controls described or traceable to supporting evidence, or is non-applicability justified?",
        "Verification and Validation Strategy (Design for Test): Is the section present and does it describe applicable verification, validation and testability considerations?",
        "Use Case Specifications: Is the section present and are applicable use cases described or clearly referenced?",
        "Story Point Estimation: Is the section present and is the estimation populated, or is non-applicability justified?",
        "Attachments: Is the section present and are applicable attachments identified and referenced, or is non-applicability justified?",
    ],
    "Use-Case Specification": [
        "For each use case, are the use case ID, name and version present, meaningful and consistent?",
        "For each use case, is the end objective present and does it clearly describe the intended outcome?",
        "For each use case, are the user or actor roles present and clearly identified?",
        "For each use case, is the trigger present and does it describe what initiates the workflow?",
        "For each use case, are preconditions present and do they describe the necessary starting state?",
        "For each use case, is the basic flow present, complete, ordered and clear about actor actions and system responses?",
        "For each use case, are applicable alternate flows present and clearly linked to the basic flow, or is non-applicability justified?",
        "For each use case, are applicable exception or negative flows present and do they describe system responses, or is non-applicability justified?",
        "For each use case, are postconditions present and do they describe the resulting state?",
        "For each use case, are applicable include points identified and described, or is non-applicability justified?",
        "For each use case, are applicable extension points identified and described, or is non-applicability justified?",
        "For each use case, are applicable special requirements specified, or is non-applicability justified?",
        "For each use case, are applicable business rules specified consistently with the workflow, or is non-applicability justified?",
        "For each use case, are applicable assumptions, issues and other notes documented, or is non-applicability justified?",
        "Where applicable, are definitions, acronyms and use case diagrams present and consistent with the described workflows?",
    ],
    "Test Strategy": [
        "Purpose and Scope: Are these template sections present and populated?",
        "Verification Approach: Is the section present and are required strategy fields populated?",
        "Test Levels and Types: Is the section present and are applicable entries populated?",
        "Environment, Tools, and Test Data: Are the required template sections present and populated?",
        "Roles and Responsibilities: Is the section present and are required fields populated?",
        "Risk and Requirements Coverage: Are the required template sections present and populated?",
        "Entry and Exit Criteria: Is the section present and are required criteria populated?",
        "Deliverables, Schedule, and Resources: Are the applicable template sections present and populated?",
        "References and Traceability: Are required reference and traceability sections present and populated?",
    ],
    "Test Plan": [
        "Purpose: Is the section present and does it clearly explain the purpose of the test plan?",
        "Scope: Is the section present and does it define the verification scope, boundaries and applicable exclusions?",
        "Product Overview: Is the section present and does it identify the product and relevant software versions or configuration?",
        "Referenced Documents: Is the section present and are applicable references identified accurately enough to locate them?",
        "Definitions: Is the section present and are relevant terms and abbreviations defined consistently?",
        "Roles and Responsibilities: Is the section present and are applicable testing roles and responsibilities clearly assigned?",
        "Issue Tracking: Is the section present and is the process for recording and resolving test issues described?",
        "Test Equipment: Is the section present and is applicable test equipment identified, or is non-applicability justified?",
        "Test Units: Is the section present and are the units under test and their relevant configurations identified?",
        "Tools: Is the section present and are applicable test tools and their intended use identified?",
        "Test Tasks: Is the section present and are the planned verification activities described?",
        "Test Strategy: Is the section present and is the overall verification strategy described or clearly referenced?",
        "Test Deliverables: Is the section present and are planned test artifacts and outputs identified?",
        "Test Approach: Is the section present and are applicable test levels and methods described, including unit, acceptance, installer, utility, regression and linguistic testing where relevant?",
        "Non-Product Software Tools and SOUP Qualification: Is the section present and are applicable qualification needs described, or is non-applicability justified?",
        "Cybersecurity Verification Testing: Is the section present and is the applicable cybersecurity verification approach described, or is non-applicability justified?",
        "Sample Size: Is the section present and are planned sample sizes and their rationale described?",
        "Verification Entry Criteria: Is the section present and are conditions for starting verification defined?",
        "Verification Exit Criteria: Is the section present and are conditions for completing verification defined?",
        "Test Summary Report: Is the section present and are the planned summary report and its expected contents identified?",
        "Traceability: Is the section present and is the planned linkage between requirements, risks and verification evidence described?",
        "Verification Timeline/Resources: Is the section present and are the planned schedule and resources described?",
    ],
    "Test Report": [
        "Purpose: Is the section present and does it explain the purpose of the test report?",
        "Scope: Is the section present and does it identify the product, software release, verification scope and applicable exclusions?",
        "Reference Documents: Is the section present and are applicable plans, procedures and other references identifiable?",
        "Definitions: Is the section present and are relevant terms and abbreviations defined consistently?",
        "Test Samples: Is the section present and are tested units, configurations, equipment and relevant version or serial identifiers described?",
        "Sample Size: Is the section present and are the tested sample size and applicable rationale described?",
        "Test Procedure: Is the section present and are the executed procedures or protocols identified or referenced?",
        "Test Results / Results: Is the section present and does it summarize the actual outcomes and identify supporting test evidence? Do not infer results from a plan.",
        "Test Protocol Deviations: Are applicable deviations documented and justified or referenced? If a separate section is absent, assess equivalent content and justified non-applicability.",
        "Issue Resolution / Issue Resolutions: Is the section present and are applicable technical issues, status, disposition and deferral rationale documented, or is non-applicability justified?",
        "Conclusion: Is the section present and consistent with reported results, deviations and unresolved issues without claiming unsupported approval?",
        "Attachments: Is the section present and are applicable test results and supporting attachments identified, or is non-applicability justified?",
    ],
    "Test Protocol": [
        "Purpose: Is the section present and does it clearly explain the purpose of the protocol?",
        "Scope: Is the section present and does it identify the product, software release, verification scope and applicable exclusions?",
        "Definitions: Are relevant terms and abbreviations defined consistently?",
        "Roles and Responsibilities: Are applicable verification activities and responsibilities defined?",
        "System / Software Overview: Is the applicable system, software and configuration described, or is its absence justified?",
        "Reference Documents: Are applicable plans, requirements, procedures and other references identifiable?",
        "Sample Size Rationale: Are the planned sample size and justification described?",
        "Test Equipment: Is applicable equipment identified with sufficient detail, or is non-applicability justified?",
        "Test Units (Unit Under Test): Are applicable test units, versions and configurations identified?",
        "Test Setup: Are the environment, workstation configuration and applicable prerequisites described sufficiently to reproduce testing?",
        "Test Procedure: Are applicable test cases and procedures present or clearly referenced, with traceability to requirements and relevant risks?",
        "Acceptance Criteria: Are pass/fail criteria present, clear and measurable?",
        "Tester Training and Acknowledgement: Are applicable training and acknowledgement requirements or records identified, without assuming execution is complete?",
        "Tester and Reviewer Review: Are applicable technical review and tester/reviewer fields identified? Distinguish them from a separate peer-review meeting record.",
    ],
    "Test Procedure": [
        "Test Case Identification: Is each applicable test case identifiable by an ID and descriptive title?",
        "Requirement Tracing: Is each test case linked to applicable requirements or risk inputs, or is non-applicability justified?",
        "Test Description: Does each test case clearly describe the behavior or objective being verified?",
        "Equipment Required: Are applicable test equipment, software and relevant configurations identified?",
        "Prerequisites / Test Setup: Are the necessary starting conditions, environment, accounts and test data specified where applicable?",
        "Test Steps: Are the steps present, ordered, unambiguous and repeatable, with sufficient detail to perform the test?",
        "Expected Results: Does each applicable step have clear, observable and measurable expected results, or is its absence justified?",
        "Test Coverage: Do the applicable steps address the stated test objective and linked requirements without unsupported assumptions?",
        "Recording and Deviations: Are applicable instructions or fields for recording actual results and deviations provided or referenced? Do not require execution results in an unexecuted procedure.",
    ],
    "Peer-Review Meeting Minutes": [
        "Review Meeting Minutes: Is the meeting record present and are applicable meeting details and the person taking minutes identified?",
        "Attendees: Is the section present and are participants and their applicable titles, functions or roles recorded?",
        "Reviewed Documents: Is the section present and are the document names, content, identifiers or locations and revisions recorded?",
        "Summary of Main Decisions: Is the section present and does it record the review decisions and any conditions on completion?",
        "Action Items: Is the table present and are applicable actions, source or section references, identifiers and owners recorded, or is no action indicated?",
        "Action Closure: Are closed actions supported by dates and resolution or closure comments, while open actions and N/A entries are not treated as closed?",
        "Conclusion of Review: Where applicable, is the conclusion recorded and consistent with the decisions and action status? Do not require a separate conclusion section when it is not applicable.",
    ],
    "Non-Product Tool Validation Plan": [
        "Revision History: Is the plan revision and applicable change history identified?",
        "General Information: Are the project, tool name, version, intended use and applicable software classification identified?",
        "Requirements: Are validation requirements and applicability decisions identified with appropriate rationale?",
        "Change Control and Software Configuration Management: Are applicable change control, version identification, archival and installation/restoration arrangements described?",
        "Sample Size and Rationale: Are the planned sample size and justification described?",
        "Training: Are applicable tester training requirements and planned training evidence identified?",
        "Software Requirements and Validation: Are intended use and functional or operational requirements traceable to planned verification or validation?",
        "Software Design Specification: Is applicable tool design information or its source identified, or is non-applicability justified?",
        "Risk Analysis: Are applicable tool risks, risk classification and validation implications described or referenced?",
        "Unit Under Test Information: Are the software application, version and hardware platform or relevant configurations identified?",
        "Test Documentation and Protocol References: Are applicable test protocols, procedures and supporting documents identified?",
        "Test Outline / Test Setup: Are the test environment, setup, prerequisites and test data described sufficiently for execution?",
        "Test Procedure: Are planned test steps and observable expected results specified or referenced? Do not require actual results in an unexecuted plan.",
        "Reference Documents: Are applicable references identified accurately enough to locate them?",
        "Definitions: Are relevant terms and abbreviations defined consistently?",
        "Validation Summary, Defects and Deviations, and Test Record: Are applicable planned recording and disposition arrangements identified? Do not require completed execution records in the plan.",
        "Results / Conclusions: Is the intended results and conclusion section identified, or its deferral to the validation report explained? Do not require completed conclusions in the plan.",
    ],
    "Non-Product Tool Validation Report": [
        "Revision History: Is the report revision and applicable change history identified?",
        "General Information: Are the project, tool name, version, intended use and applicable software classification identified?",
        "Requirements: Are applicable validation requirements and their rationale identified?",
        "Change Control and Software Configuration Management: Are applicable version, archival and installation/restoration details documented?",
        "Sample Size and Rationale: Are the actual sample size and justification documented?",
        "Training: Is applicable tester training evidence identified or referenced?",
        "Software Requirements and Validation: Are requirements traceable to the executed validation and corresponding results?",
        "Software Design Specification: Is applicable tool design information or its source identified, or is non-applicability justified?",
        "Risk Analysis: Are applicable tool risks, classification and validation implications documented or referenced?",
        "Unit Under Test Information: Are the tested software version, hardware platform and relevant configurations identified?",
        "Test Protocol and Test Results: Are executed procedures, actual outcomes and supporting evidence identified? Do not infer completion from a plan.",
        "Reference Documents: Are applicable plans, protocols and supporting documents identified accurately enough to locate them?",
        "Defects and Deviations: Are applicable issues, deviations, dispositions and unresolved risks documented, or is non-applicability justified?",
        "Conclusion: Is the conclusion present and supported by the results, deviations and unresolved issues without claiming unsupported approval?",
    ],
}


def _extract(upload, extract_text):
    digest = hashlib.sha256(upload.getvalue()).hexdigest()
    cache = st.session_state.setdefault("review_extraction_cache", {})
    cache_key = (upload.name, digest, "structured-v3")
    if cache_key not in cache:
        source = extract_structured_evidence(upload.name, upload.getvalue())
        if source is None:
            stream = io.BytesIO(upload.getvalue())
            stream.name = upload.name
            text, _, _ = extract_text(stream)
            if not text or not text.strip() or text.strip().startswith("(No text found"):
                raise ValueError(f"No readable text in {upload.name}. Provide a text-readable source.")
            source = {"name": upload.name, "sha256": digest, "content": text,
                      "extraction_limitations": "Flattened text only; PDF/scanned table structure, blank cells, layout and signatures require human verification. OCR may contain errors."}
        if len(json.dumps(source, ensure_ascii=True)) > MAX_DOCUMENT_CHARS:
            raise ValueError(
                f"{upload.name} exceeds the safe extraction limit of {MAX_DOCUMENT_CHARS:,} characters. "
                "Split the document before uploading; no content was truncated."
            )
        cache[cache_key] = source
    return cache[cache_key]


def _commit(candidate):
    save_review(candidate)
    st.session_state.document_review = candidate
    st.rerun()


def _clear_current_review():
    for key in list(st.session_state):
        if key.startswith("review_"):
            del st.session_state[key]
    st.session_state.document_review = new_review()


def _report(review):
    lines = ["# Nexus Document Review", f"Review ID: {review['id']}",
             "Advisory AI review; not a regulatory approval or authenticated electronic signature."]
    for run in review["runs"]:
        inputs = run["inputs"]
        lines.extend([f"## Review {run['number']}", f"Created: {run['created']}",
                      f"Document: {inputs['document']['name']} | Revision: {inputs['revision']}",
                      f"Type: {inputs['document_type']} | Checklist version: {inputs['checklist_version']}",
                      "Additional review layers: " + ", ".join(inputs.get("quality_layers", [])),
                      f"Evidence fingerprint: {run['fingerprint']}"])
        if inputs.get("review_guidance"):
            lines.extend(["Draft review guidance provenance (not product evidence):",
                          json.dumps(inputs["review_guidance"], indent=2)])
        criteria = {point["id"]: point["criterion"] for point in review_criteria(inputs)}
        for finding in run["findings"]:
            lines.extend([f"### {finding['id']}: {finding['status']}", criteria[finding["id"]],
                          finding["rationale"], f"Suggested action: {finding.get('action', '')}",
                          f"Revision comparison: {run['changes'][finding['id']]}"])
            for evidence in finding["evidence"]:
                source = (inputs["document"] if evidence["source"] == "document"
                          else inputs["references"][int(evidence["source"].split("-")[1]) - 1])
                location = f", {evidence['location']}" if evidence.get("location") else ""
                lines.append(f"Evidence ({evidence['source']}, {source['name']}{location}): {evidence['quote']}")
            for issue in finding.get("issues", []):
                suggestion = issue["suggestion"] or (
                    "Informational blank-cell inventory; confirm whether intentionally blank."
                    if issue["category"] == "Blank cell" else ""
                )
                lines.extend([f"#### {issue['category']} / {issue['location']}",
                              "Original: " + (issue["original"] or "(blank cell)"),
                              f"Suggested correction: {suggestion}", issue["rationale"]])
                for citation in issue.get("required_by", []):
                    lines.append(f"Required-field basis ({citation['source']}): {citation['quote']}")
            if finding.get("limitations"):
                lines.append("Review limitations: " + finding["limitations"])
            lines.append("Reviewer decision: " + json.dumps(run["decisions"].get(finding["id"], {})))
    lines.extend(["## Human Approval", json.dumps(review.get("approval"), indent=2),
                  "## Decision History", json.dumps(review["events"], indent=2)])
    return "\n\n".join(lines)


def render_document_review(extract_text, request_content, model_name):
    st.header("Document Review & Release Readiness")
    st.warning("AI-assisted review only. Human sign-off here is self-declared, not an authenticated electronic signature or formal release authorization.")
    st.caption("Saved reviews contain extracted source text and reviewer history in the app's local review database. App users with database access can read these records.")
    try:
        saved = load_reviews()
    except Exception as exc:
        st.error(f"Could not read saved reviews: {exc}")
        return
    if "document_review" not in st.session_state:
        st.session_state.document_review = new_review()
    st.button("Clear current review", icon=":material/clear_all:", on_click=_clear_current_review,
              help="Clear uploaded documents, extracted text, checklist edits and findings from this workspace. Saved reviews are kept.")
    review = st.session_state.document_review
    labels = {item["id"]: (f"{item['runs'][-1]['inputs']['document']['name']} / "
                            f"{item['runs'][-1]['inputs']['revision']} / {item['id'][:8]}") for item in saved if item["runs"]}
    with st.expander("Saved Reviews", expanded=not review["runs"]):
        selected = st.selectbox("Saved review", list(labels), format_func=lambda value: labels[value], index=None,
                                placeholder="Select a saved review", key="review_saved_selection")
        load_column, new_column = st.columns(2)
        if load_column.button("Open review", disabled=selected is None, icon=":material/folder_open:"):
            st.session_state.document_review = next(item for item in saved if item["id"] == selected)
            st.session_state["review_ui_generation"] = st.session_state.get("review_ui_generation", 0) + 1
            st.rerun()
        new_column.button("New review", icon=":material/add:", on_click=_clear_current_review)
        delete_confirmed = st.checkbox("Delete the selected saved review, including its document text, findings and approval history",
                                       key=f"review_delete_confirm_{selected}", disabled=selected is None)
        if st.button("Delete saved review", icon=":material/delete:", disabled=selected is None or not delete_confirmed):
            try:
                selected_review = next(item for item in saved if item["id"] == selected)
                delete_review(selected, selected_review["version"])
                if review["id"] == selected:
                    _clear_current_review()
                else:
                    st.session_state.pop("review_extraction_cache", None)
                    st.session_state.pop("review_saved_selection", None)
                st.rerun()
            except Exception as exc:
                st.error(f"Could not delete saved review: {exc}")
    prefix = f"review_{review['id']}_{st.session_state.get('review_ui_generation', 0)}"
    previous = review["runs"][-1]["inputs"] if review["runs"] else {}
    setup, results, approval_tab, history = st.tabs(["Document & Checklist", "Findings & Resolution", "Human Approval", "History & Export"])
    with setup:
        st.subheader("1. Document to review")
        document_type = st.selectbox("Document type", DOCUMENT_TYPES,
                                     index=DOCUMENT_TYPES.index(previous.get("document_type", DOCUMENT_TYPES[0])), key=prefix + "_type")
        revision = st.text_input("Document revision", value=previous.get("revision", ""), key=prefix + "_revision")
        document = st.file_uploader("Upload the document to review", type=["txt", "pdf", "docx", "xlsx", "csv"], key=prefix + "_document",
                        help="The deliverable being assessed, for example your Test Plan or Design Specification. This is the review target, not the checklist.")
        use_saved = bool(previous) and st.checkbox("Use saved evidence where no replacement is uploaded", value=True, key=prefix + "_saved")
        st.subheader("2. Template sections and language checks")
        st.caption("Template sections, wording and grammar, and blank cells are always checked. Five-Pillar checks add feature-quality review criteria for technical documents.")
        include_five_pillars = document_type != "Peer-Review Meeting Minutes" and st.checkbox(
            "Include Five-Pillar feature-quality checks",
            value=True,
            key=prefix + f"_five_pillars_{document_type}",
            help="Adds draft checks for approach, scenarios, tools, risks, constraints, traceability, testability and evidence strength.",
        )
        with st.expander("Review settings (optional)"):
            checklist_default = (previous.get("checklist_version") if previous.get("document_type") == document_type else None) or f"{document_type} review checklist (draft v1)"
            checklist_version = st.text_input("Checklist label", value=checklist_default, key=prefix + f"_checklist_version_{document_type}",
                                              help="An audit label for the review questions used, not the document revision. Keep the draft label for a demo, or enter your approved checklist ID and revision, for example TP-CHK Rev 02. The label does not imply approval.")
            protected_terminology = st.text_area("Protected terminology / accepted abbreviations (optional)",
                                 value=previous.get("protected_terminology", ""), key=prefix + "_terminology")
        criteria = list(SECTION_CHECKS[document_type])
        if include_five_pillars:
            criteria.extend(point["criterion"] for point in build_blueprint_checklist(document_type))
        checklist = normalize_checklist([{"criterion": criterion} for criterion in criteria])
        st.dataframe(pd.DataFrame({"criterion": [item["criterion"] for item in checklist]}), hide_index=True,
                     use_container_width=True, key=prefix + f"_template_sections_{document_type}")
        quality_layers = list(QUALITY_LAYERS)
        st.subheader("3. Reference documents (optional)")
        references = st.file_uploader("Requirements / source evidence (optional)", type=["txt", "pdf", "docx", "xlsx", "csv"],
                                      accept_multiple_files=True, key=prefix + "_references",
                                      help="Supporting evidence to compare against the document: requirements/SRS, use cases, design specifications, SFMEA/risk inputs or an approved template. For a Test Plan review, upload the relevant requirements and risk inputs here. These are evidence, not review questions. Leave empty for a document-only review; external claims may then be Cannot Verify.")
        inputs = None
        review_batch_count = 1
        try:
            target = _extract(document, extract_text) if document else previous.get("document") if use_saved else None
            reference_entries = ([_extract(item, extract_text) for item in references] if references
                                 else previous.get("references", []) if use_saved else [])
            if target:
                inputs = {"document_type": document_type, "revision": revision.strip(), "document": target,
                          "references": reference_entries, "checklist_version": checklist_version.strip(),
                          "checklist": checklist, "quality_layers": quality_layers,
                          "review_scope": (
                              "template_language_blank_cells_five_pillars" if include_five_pillars
                              else "template_language_blank_cells"
                          )}
                if include_five_pillars:
                    inputs["review_guidance"] = {
                        "profile": BLUEPRINT_PROFILE,
                        "sources": list(BLUEPRINT_SOURCES),
                        "status": "Draft guidance; user confirmation required, not approved policy or product evidence",
                    }
                if protected_terminology.strip():
                    inputs["protected_terminology"] = protected_terminology.strip()
                review_batches = build_review_batches(inputs)
                review_batch_count = len(review_batches)
                if review_batch_count > 1:
                    st.info(
                        f"This document will be reviewed in {review_batch_count} bounded batches. "
                        "Findings and citations will be merged into one review; no source content is truncated."
                    )
                if "Document Completeness" in quality_layers and not target.get("segments"):
                    st.warning("This source has no preserved cell structure. Re-upload the original Word/Excel file for blank-cell checks; flattened/PDF text cannot establish structural completeness.")
                with st.expander("Extracted evidence"):
                    st.caption(target.get("extraction_limitations", "Legacy text extraction; re-upload for current structure checks."))
                    preview = target["content"][:MAX_INPUT_CHARS]
                    if len(preview) < len(target["content"]):
                        st.caption(f"Showing the first {len(preview):,} characters. The complete extracted source is retained and reviewed in batches.")
                    st.text_area(target["name"], preview, height=180, disabled=True)
                    for index, entry in enumerate(reference_entries, 1):
                        st.text_area(f"ref-{index}: {entry['name']}", entry["content"], height=120, disabled=True)
        except Exception as exc:
            st.error(str(exc))
            inputs = None
        confirmed = inputs is not None and st.session_state.get(prefix + "_confirmed") == fingerprint(inputs)
        confirmed = confirmed or bool(inputs and review["runs"] and fingerprint(inputs) == review["runs"][-1]["fingerprint"])
        confirm_column, run_column = st.columns(2)
        if confirm_column.button("Confirm checklist & inputs", disabled=inputs is None, icon=":material/checklist:"):
            st.session_state[prefix + "_confirmed"] = fingerprint(inputs)
            st.rerun()
        if confirmed:
            st.success("Checklist and evidence confirmed for the current inputs.")
        if run_column.button("Re-review" if review["runs"] else "Run review", disabled=not confirmed, icon=":material/play_arrow:"):
            st.session_state.pop(prefix + "_validation_failure", None)
            try:
                finding_count = len(review_criteria(inputs))
                request_count = review_batch_count * max(1, (finding_count + MAX_FINDINGS_PER_REQUEST - 1) // MAX_FINDINGS_PER_REQUEST)
                with st.spinner(f"Reviewing {finding_count} findings in {request_count} bounded request(s)..."):
                    content, findings = run_validated_review(inputs, request_content)
                    candidate = copy.deepcopy(review)
                    add_run(candidate, inputs, findings)
                    log_interaction(question="Document checklist and quality review", answer=content,
                                    source_files=[inputs["document"]["name"]] + [entry["name"] for entry in inputs["references"]],
                                    model_name=model_name, analysis_type="document_review", session_id=st.session_state.get("session_id", ""))
                    _commit(candidate)
            except ReviewResponseError as exc:
                st.session_state[prefix + "_validation_failure"] = exc.diagnostics
                st.error(f"Review was not saved: {exc}")
            except Exception as exc:
                st.error(f"Review was not saved: {exc}")
        failure = st.session_state.get(prefix + "_validation_failure")
        if failure and inputs and failure["input_fingerprint"] == fingerprint(inputs):
            with st.expander("Review validation details"):
                for attempt in failure["attempts"]:
                    st.json({key: value for key, value in attempt.items() if key != "response"})
                st.download_button("Download unsaved AI response details", json.dumps(failure, indent=2),
                                   file_name="nexus_unsaved_review_diagnostics.json", mime="application/json",
                                   icon=":material/download:")
    with results:
        if not review["runs"]:
            st.info("No review findings yet.")
        else:
            run = review["runs"][-1]
            if inputs is None or fingerprint(inputs) != run["fingerprint"]:
                st.warning("These findings belong to saved evidence, not the changed or incomplete inputs.")
            st.subheader(f"Review {run['number']} / Revision {run['inputs']['revision']}")
            criteria = {item["id"]: item["criterion"] for item in review_criteria(run["inputs"])}
            layer_names = {details["id"]: name for name, details in QUALITY_LAYERS.items()}
            follow_up_findings = [
                finding for finding in run["findings"]
                if finding["status"] in ("Partially Covered", "Not Found", "Cannot Verify")
            ]
            if follow_up_findings:
                with st.expander(f"Follow-up summary ({len(follow_up_findings)} findings)", expanded=True):
                    st.caption("Draft reviewer follow-ups from all findings needing attention. Confirm each against the full source before requesting changes.")
                    for finding in follow_up_findings:
                        finding_label = layer_names.get(finding["id"], finding["id"])
                        st.markdown(f"**{finding_label} | {finding['status']}**")
                        st.write(criteria[finding["id"]])
                        st.write(finding["rationale"])
                        if finding.get("action"):
                            st.write("Draft update: " + finding["action"])
                        for citation in finding.get("evidence", []):
                            source = (run["inputs"]["document"] if citation["source"] == "document"
                                      else run["inputs"]["references"][int(citation["source"].split("-")[1]) - 1])
                            location = f" / {citation['location']}" if citation.get("location") else ""
                            st.caption(f"Evidence: {source['name']}{location}: {citation['quote']}")
            for finding in run["findings"]:
                label = layer_names.get(finding["id"], finding["id"])
                with st.expander(f"{label} | {finding['status']} | {run['changes'][finding['id']]}", expanded=finding["status"] != "Covered"):
                    st.write(criteria[finding["id"]])
                    st.write(finding["rationale"])
                    for citation in finding["evidence"]:
                        location = f" / {citation['location']}" if citation.get("location") else ""
                        st.text(f"{citation['source']}{location}: {citation['quote']}")
                    if finding.get("action"):
                        st.write("Suggested action: " + finding["action"])
                    for issue_number, issue in enumerate(finding.get("issues", []), 1):
                        st.markdown(f"**{issue_number}. {issue['category']} | {issue['location']}**")
                        st.text("Original: " + (issue["original"] or "(blank cell)"))
                        suggestion = issue["suggestion"] or (
                            "Informational blank-cell inventory; confirm whether intentionally blank."
                            if issue["category"] == "Blank cell" else ""
                        )
                        st.write("Suggested correction: " + suggestion)
                        st.write(issue["rationale"])
                        for citation in issue.get("required_by", []):
                            st.text(f"Required-field basis ({citation['source']}): {citation['quote']}")
                    if finding.get("limitations"):
                        st.caption("Review limitations: " + finding["limitations"])
            rows = [{"id": finding["id"], "status": finding["status"],
                     "decision": run["decisions"].get(finding["id"], {}).get("decision", "Pending"),
                     "owner": run["decisions"].get(finding["id"], {}).get("owner", ""),
                     "comment": run["decisions"].get(finding["id"], {}).get("comment", "")}
                    for finding in run["findings"]]
            decisions = st.data_editor(pd.DataFrame(rows), hide_index=True, disabled=["id", "status"] if not review.get("approval") else True,
                                       key=prefix + f"_decisions_{run['number']}", use_container_width=True,
                                       column_config={"decision": st.column_config.SelectboxColumn("Reviewer decision", options=["Pending", "Confirm", "Request change", "Accept N/A"], required=True)})
            reviewer = st.text_input("Reviewer name", key=prefix + "_reviewer")
            if st.button("Save reviewer decisions", disabled=bool(review.get("approval")), icon=":material/save:"):
                try:
                    candidate = copy.deepcopy(review)
                    record_decisions(candidate, {row["id"]: {key: row[key] for key in ("decision", "owner", "comment")}
                                                 for row in decisions.fillna("").to_dict("records")}, reviewer)
                    _commit(candidate)
                except Exception as exc:
                    st.error(str(exc))
    with approval_tab:
        blockers = approval_blockers(review, inputs) if inputs else ["Complete and confirm current inputs first."]
        if review.get("approval"):
            st.success(f"Human sign-off recorded by {review['approval']['reviewer']} at {review['approval']['at']} for review {review['approval']['run']}.")
        if blockers:
            st.warning("Not ready for human sign-off.")
            for blocker in blockers:
                st.write(blocker)
        approver = st.text_input("Approver name (self-declared)", key=prefix + "_approver")
        note = st.text_area("Approval rationale", key=prefix + "_approval_note")
        attested = st.checkbox("I have reviewed the evidence and decisions and am authorized by my team to record this review sign-off.", key=prefix + "_attestation")
        if st.button("Record human sign-off", disabled=bool(blockers or review.get("approval")), icon=":material/approval:"):
            try:
                candidate = copy.deepcopy(review)
                approve(candidate, inputs, approver, note, attested)
                _commit(candidate)
            except Exception as exc:
                st.error(str(exc))
    with history:
        if review["runs"]:
            for run in reversed(review["runs"]):
                st.write(f"Review {run['number']} | Revision {run['inputs']['revision']} | {run['created']} | Checklist {run['inputs']['checklist_version']}")
            report = _report(review)
            st.download_button("Download review report", report, file_name="nexus_document_review.md", icon=":material/download:")
            st.download_button("Download Word report", export_response_to_docx_bytes(report, question="Document review", model_name=model_name),
                               file_name="nexus_document_review.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", icon=":material/download:")
            st.download_button("Download complete review record", json.dumps(review, indent=2), file_name="nexus_document_review.json", mime="application/json", icon=":material/download:")
            with st.expander("Decision history"):
                st.json(review["events"])
        else:
            st.info("Completed reviews and reviewer decisions will appear here.")