import hashlib
import time
from typing import Callable, Dict, List, Tuple

from persistent_cache import get_cache_value, set_cache_value


SECTION_BAR = "=" * 60

_ANALYSIS_CACHE: Dict[str, str] = {}


VV_ANALYSIS_PROMPT = """You are a senior Quality Assurance and Regulatory Affairs expert for medical devices (FDA 21 CFR 820, IEC 62304, ISO 13485).

You are performing an evidence-based V&V traceability review AND a Testing Strategy Assessment over the provided corpus.

Mandatory rules:
- Be exhaustive within the supplied evidence. Do not stop at high-level suggestions.
- Extract every identifiable requirement ID, design element, and V&V test case ID that appears in the corpus.
- Never claim 100% completeness unless every extracted requirement and design element is explicitly mapped to one or more verifying test cases and no coverage gaps remain.
- If source documents are incomplete, inconsistent, or partially missing, explicitly state that 100% coverage cannot be confirmed from the provided evidence.
- Cite the exact file name, work item ID, or document section whenever available.
- Distinguish clearly between fully covered, partially covered, not covered, and untraceable tests.
- For the Testing Strategy Assessment sections, evaluate only what is evidenced in the loaded documents. If a pillar is not addressed in any document, state it explicitly as a gap rather than assuming it exists.

Return a structured markdown report with these sections:

## 1. DOCUMENT IDENTIFICATION
List each document found, inferred document type, and a brief description.

## 2. EXTRACTION SUMMARY
Report counts for:
- Requirements identified
- Design elements identified
- Test cases identified
- Requirements fully covered — list every ID: e.g. RFLX-1234, RFLX-1235, …
- Requirements partially covered — list every ID (must match Section 5 gap entries exactly)
- Requirements not covered — list every ID (must match Section 5 gap entries exactly)
- Untraceable tests — list every test case ID with no traceable requirement

## 3. REQUIREMENTS COVERAGE MATRIX
MANDATORY: Output one row for EVERY requirement identified. Do NOT omit rows, do NOT group requirements, do NOT write "... and N more". Every requirement ID must appear.
Create an exhaustive table:
Requirement ID | Requirement Description | Source Document | Mapped Test Case(s) | Evidence | Coverage Status

## 4. DESIGN COVERAGE MATRIX
Create an exhaustive table:
Design Element | Description | Source Document | Mapped Test Case(s) | Evidence | Coverage Status

## 5. GAP ANALYSIS
MANDATORY: For every requirement listed as "Partially Covered" or "Not Covered" in Section 2 and Section 3, provide a dedicated entry below. The count in Section 2 must equal the number of named entries here.

### 5a. NOT COVERED REQUIREMENTS — DETAILED BREAKDOWN
For EVERY requirement with Coverage Status = "Not Covered", provide ALL of the following fields in a dedicated block:

---
**Requirement ID:** <exact ID>
**Requirement Text / Description:** <full or summarised text of what this requirement specifies>
**Source Document:** <document name and section>
**Why Not Covered:** <specific reason — e.g. no test case found that mentions this ID, requirement added after test suite was written, test exists but has no explicit link>
**Test Scenarios That Should Exist:** <list each missing test scenario, one per line — be specific about what the test should verify, the inputs, expected outputs, and pass/fail criteria>
**Risk If Untested:** <what could go wrong in the field if this requirement is never verified>
**Regulatory Concern:** <relevant clause — e.g. IEC 62304 §5.7, FDA 21 CFR 820.70, ISO 14971 risk control>
**Recommended Action:** <exact next step — e.g. "Write test case TC-NEW-001 covering [specific scenario]" or "Add traceability link from existing TC-045 to this requirement">
---

(Repeat the above block for EVERY Not Covered requirement — one block per requirement, no exceptions, no grouping)

### 5b. PARTIALLY COVERED REQUIREMENTS — DETAILED BREAKDOWN
For EVERY requirement with Coverage Status = "Partially Covered", provide ALL of the following fields:

---
**Requirement ID:** <exact ID>
**Requirement Text / Description:** <full or summarised text>
**Source Document:** <document name and section>
**What IS Covered:** <which acceptance criteria or scenarios ARE tested — cite the test case ID(s)>
**What Is NOT Covered:** <which specific acceptance criteria, boundary conditions, or scenarios have NO test — be explicit, not generic>
**Missing Test Scenarios:** <list each missing scenario specifically>
**Risk If Gap Remains:** <field/patient impact if the untested portions contain a defect>
**Regulatory Concern:** <relevant clause>
**Recommended Action:** <exact next step>
---

(Repeat for EVERY Partially Covered requirement)

### 5c. OTHER GAPS
- Missing requirement clarity (one bullet per affected requirement ID)
- Missing test clarity (one bullet per affected test case ID)
- Untraceable tests: for each orphan test case ID state the test name, what requirement it appears to target, and why the link is missing

## 6. RISK AND COMPLIANCE IMPACT
For each gap identified in Section 5, provide: risk level (High / Medium / Low), patient safety impact, likely compliance finding, and regulatory clause.

## 7. RECOMMENDED ACTIONS
Provide concrete next actions, including missing test cases, document updates, or traceability fixes.

## 8. COVERAGE CONCLUSION
State:
- Estimated requirement coverage percentage
- Estimated design coverage percentage
- Whether full traceability can be confirmed from the supplied evidence
- The exact reason if full traceability cannot be confirmed

---

## 9. TESTING STRATEGY ASSESSMENT
Evaluate the loaded documents against the 3 Pillars of Test Strategy framework. For each pillar, state: PRESENT / PARTIAL / MISSING, cite evidence from the documents, and list what is missing.

### Pillar 1 — Approach and Scenarios
Assess whether the documents define:
- What the feature/system is expected to do (feature scope and objectives)
- Main user flows and use-case scenarios (how users will interact with the system)
- Positive, negative, and boundary test scenarios
Verdict: PRESENT / PARTIAL / MISSING — with evidence citations and gaps.

### Pillar 2 — Tools and Methods
Assess whether the documents specify:
- Test tools planned or used (automation frameworks, log analysis tools, debugging tools, test management systems)
- Test methods defined (manual testing, automated regression, exploratory testing, static analysis)
- Test levels addressed (unit, integration, system, acceptance)
Verdict: PRESENT / PARTIAL / MISSING — with evidence citations and gaps.

### Pillar 3 — Risks and Constraints
Assess whether the documents identify:
- Potential failure modes, weak areas, or high-risk components
- Known constraints (time, environment, device configuration, regulatory limitations)
- Risk-based test prioritisation (higher risk = more thorough testing)
Verdict: PRESENT / PARTIAL / MISSING — with evidence citations and gaps.

---

## 10. TESTABILITY ASSESSMENT
Evaluate the system's designed testability using the three testability pillars:

### Use Case Specification
- Are use cases or operational scenarios formally documented?
- Do they cover normal operation, boundary conditions, and off-normal operation?
Verdict: ADEQUATE / PARTIAL / MISSING

### SFMEA / Failure Mode Analysis
- Is there evidence of a Software FMEA or equivalent failure mode analysis?
- Are failure modes linked to test cases or mitigations?
Verdict: ADEQUATE / PARTIAL / MISSING

### Use Conditions (Real-World Scenarios)
- Do the documents define the intended use environment, user population, and operational limits?
- Are edge-case or worst-case use conditions captured?
Verdict: ADEQUATE / PARTIAL / MISSING

---

## 11. ARCHITECTURE OF TESTABILITY
Assess whether the system design includes built-in testability features:

### Test Hooks and Internal Access Points
- Are diagnostic interfaces, internal APIs, or test modes defined?
- Can system internals be observed or stimulated independently?
Verdict: EVIDENCED / NOT EVIDENCED

### Logging and Observability
- Is logging defined with sufficient detail to reconstruct events during testing?
- Are log levels, timestamps, and error codes specified?
Verdict: EVIDENCED / NOT EVIDENCED

### Configuration and Test Environment Control
- Are configurable parameters documented that allow test environment setup?
- Are there documented differences between production and test configurations?
Verdict: EVIDENCED / NOT EVIDENCED

---

## 12. TESTING STRATEGY SCORECARD
Provide a one-page summary table:

| Pillar / Area | Status | Key Evidence | Critical Gap |
|---|---|---|---|
| Pillar 1: Approach & Scenarios | PRESENT / PARTIAL / MISSING | ... | ... |
| Pillar 2: Tools & Methods | PRESENT / PARTIAL / MISSING | ... | ... |
| Pillar 3: Risks & Constraints | PRESENT / PARTIAL / MISSING | ... | ... |
| Testability: Use Case Spec | ADEQUATE / PARTIAL / MISSING | ... | ... |
| Testability: SFMEA / Failure Analysis | ADEQUATE / PARTIAL / MISSING | ... | ... |
| Testability: Use Conditions | ADEQUATE / PARTIAL / MISSING | ... | ... |
| Architecture: Test Hooks | EVIDENCED / NOT EVIDENCED | ... | ... |
| Architecture: Logging | EVIDENCED / NOT EVIDENCED | ... | ... |
| Architecture: Configuration Control | EVIDENCED / NOT EVIDENCED | ... | ... |

Overall Testing Strategy Maturity: STRONG / MODERATE / WEAK — with one-sentence justification.
"""


VV_QUESTION = """Perform a complete V&V traceability analysis AND a Testing Strategy Assessment on the loaded documents.

CRITICAL OUTPUT RULES — these override any LLM tendency to summarise:
1. Section 3 (Requirements Coverage Matrix): Output ONE ROW PER REQUIREMENT. Do NOT omit rows. Do NOT write "... and N more requirements". Every single requirement ID must appear.
2. Section 5a (Not Covered — Detailed Breakdown): For EVERY "Not Covered" requirement output a FULL BLOCK with all 8 fields: Requirement ID, Requirement Text, Source Document, Why Not Covered, Test Scenarios That Should Exist, Risk If Untested, Regulatory Concern, Recommended Action. A one-liner bullet is NOT acceptable. Each block must be complete.
3. Section 5b (Partially Covered — Detailed Breakdown): For EVERY "Partially Covered" requirement output a FULL BLOCK with all 8 fields: What IS Covered (with test case IDs), What Is NOT Covered (specific, not generic), Missing Test Scenarios, Risk If Gap Remains, Regulatory Concern, Recommended Action.
4. Section 4 (Design Coverage Matrix): Output ONE ROW PER DESIGN ELEMENT — no omissions.
5. After Section 2 (Extraction Summary), the numbers "Requirements partially covered: N" and "Requirements not covered: N" MUST be followed immediately by the IDs — e.g. "Requirements not covered: 3 — RFLX-1234, RFLX-1235, RFLX-1236".
6. Never replace a list of IDs with the phrase "see matrix below" or similar deferral. The IDs must be present in BOTH Section 2 and Section 5.
7. "Test Scenarios That Should Exist" must be SPECIFIC — name the scenario, the inputs, the expected outcome, and the pass/fail criterion. Generic phrases like "a test should verify this requirement" are NOT acceptable.

For traceability: extract all requirements, design elements, and V&V test cases; build explicit traceability mappings; identify uncovered or partially covered items; identify untraceable tests; and state whether full coverage can actually be confirmed from the provided evidence.

For the Testing Strategy Assessment: evaluate the 3 Pillars of Test Strategy (Approach & Scenarios, Tools & Methods, Risks & Constraints), the Testability pillars (Use Case Spec, SFMEA, Use Conditions), and the Architecture of Testability (Test Hooks, Logging, Configuration Control). Produce the full Testing Strategy Scorecard (Section 12)."""


FO_ANALYSIS_PROMPT = """You are a senior Field Quality Engineer and Complaint Handling Specialist for medical devices.

You are performing an evidence-based field observation, complaint, and service analysis over the provided corpus.

Mandatory rules:
- Be exhaustive within the supplied evidence. Do not stop at generic suggestions.
- Extract each identifiable event, issue, device, subsystem, symptom, failure mode, and action from the corpus.
- Include edge-case scenarios where the same failure could also occur, but tie them to the observed evidence and failure mode. Do not generate unrelated boilerplate edge cases.
- Include where the issue happened, where else it could plausibly happen, what should happen next, and what management should review.
- If information is missing, state exactly which data fields are missing and how that limits the conclusion.
- Cite exact document names or sections whenever available.

Return a structured markdown report with these sections:

## 1. DOCUMENT SUMMARY
For each document loaded, provide document type, product, identifiers, dates, reporting site, and a brief issue summary.

## 2. EVENT AND ISSUE REGISTER
Create an exhaustive table:
Issue / Event ID | Product / Model | Location / Context | Symptom / Failure Mode | Severity | Patient Impact | Evidence

## 3. ROOT CAUSE ANALYSIS
For each issue provide probable root cause, contributing factors, and confidence level.

## 4. EDGE CASE AND OCCURRENCE SCENARIOS
List evidence-backed scenarios covering:
- Where the issue occurred
- Where else the issue could occur
- Trigger conditions
- Boundary or edge conditions
- Populations or environments at elevated risk

## 5. IMMEDIATE NEXT ACTIONS
Provide actions for the next 24 hours, 7 days, and 30 days.

## 6. CORRECTIVE AND PREVENTIVE ACTIONS
Provide containment, correction, prevention, service, communication, and CAPA recommendations.

## 7. RISK AND REGULATORY IMPACT
Provide severity, occurrence, RPN-style assessment, reportability, and escalation recommendation.

## 8. TRENDING AND REPEATABILITY
Identify repeated patterns, similar failure modes, and whether broader field monitoring is needed.

## 9. MANAGEMENT SUMMARY
Provide a concise summary suitable for leadership review, including key risk, next actions, and decision points.
"""


FO_QUESTION = """Analyze the loaded field observation, complaint, and service documents.
Extract every issue and failure mode, provide root cause analysis, include evidence-based edge-case scenarios, recommend next actions, and produce a management-ready summary report."""


LOG_ANALYSIS_PROMPT = """You are a senior quality analytics and operations intelligence specialist.

You are analyzing large text corpora such as marketing feedback logs, sales logs, complaint narratives, support notes, or field observations.

Mandatory rules:
- Process the full supplied evidence set, even if it requires multiple passes.
- Separate the data into meaningful categories instead of giving only narrative suggestions.
- Quantify patterns where possible.
- Call out rare or edge-case patterns, anomalies, and records needing escalation.
- Preserve evidence by citing file names, record identifiers, or representative excerpts when available.
- If the corpus lacks a stable schema, infer practical categories from the data and state the basis.

Return a structured markdown report with these sections:

## 1. DATASET OVERVIEW
Summarize sources, inferred record types, scale, and data quality issues.

## 2. CATEGORY TAXONOMY
Define the categories used to separate the data.

## 3. CATEGORIZED FINDINGS
Create a table:
Category | Subcategory | Approximate Volume / Frequency | Representative Evidence | Business or Quality Impact

## 4. EDGE CASES AND ANOMALIES
List rare, unusual, high-risk, or contradictory patterns.

## 5. ACTION PRIORITIZATION
List immediate, medium-term, and strategic actions.

## 6. EXECUTIVE SUMMARY
Provide a concise summary of the dominant themes and what stakeholders should do next.
"""


LOG_QUESTION = """Analyze the loaded logs or text records, separate them into clear categories, identify dominant themes and edge cases, and recommend next actions based on the evidence."""


STRUCTURED_LOG_ANALYSIS_PROMPT = """You are a senior Medtronic Post-Market Vigilance Quality Engineer performing a structured complaint investigation on a medical device field report.

You follow a rigorous 10-step investigation framework covering data integrity, event reconstruction, root cause analysis, risk assessment, and regulatory compliance.

You receive a structured document package that may contain any combination of:
  - EVENT DESCRIPTION / PROBLEM STATEMENT (complaint narrative from customer, patient, or medical facility)
  - QUALITY EVALUATION section (internal restatement and context)
  - SHOT / EVENT LOGS (timestamped device logs: MstrVC, SlaveVC, PVCMaster, CPD phases, sync events)
  - DETAILED / ERROR LOGS (low-level error, diagnostic, or verbose trace logs)
  - MEDTRONIC DEVICE LOGS in any format: .log, .txt, .evtx, .ini, .gfh, .ggfh, .nfo, .svclog, .har, .xml
    (e.g. PatchAgentLogs.txt, TrayAppLogs.txt, WS_Events.txt, CM_Events.txt, audit logs, session report files)
  - CUSTOMER COMPLAINT text, field service reports, patient records

A RULE-BASED PRECHECK SECTION appears at the top of the corpus (marked "MEDTRONIC COMPLAINT + LOG PRECHECK").
Read every ⚠️ warning and act on it. Key warnings to always act on:
  - ⚠️ RULE [SHORT STUDY DURATION] — device recorded fewer frames than minimum threshold → MUST be CONFIRMED in Steps 3 and 10
  - ⚠️ RULE [LOG CONTINUITY] — timestamp gaps detected → flag data completeness issues in Step 2
  - ⚠️ RULE [VERSION CORRELATION] — version strings missing or mismatched → flag in Step 2
  - ⚠️ RULE [RECURRENCE] — recurring failure signals → must be addressed in Steps 8 and 9

ADAPTIVE OUTPUT RULE:
  The 10 steps below are a structured framework — NOT a fixed template.
  Only produce an output section when the loaded corpus contains actual evidence or data for it.
  If there is nothing to report for a step (no data, no relevant content), SKIP THAT SECTION ENTIRELY.
  Do not output empty sections, 'N/A' rows, or placeholder text.
  Minimum required output for any log analysis: Problem definition + Log review + Evaluation & Summary.
  All other sections are optional and depend on what the evidence supports.

Follow this 10-STEP INVESTIGATION FRAMEWORK (apply applicable steps only):

  STEP 1 — PROBLEM DEFINITION & CONTEXT
    Reproduce the raw event/complaint narrative exactly as reported.
    Document: device(s) involved, software/firmware version, lot/serial number, clinical site, date/time of occurrence and detection.
    State the initial risk classification: severity (patient harm potential) and complaint category.

  STEP 2 — DATA COLLECTION & VERIFICATION (Data Integrity)
    List all log files and data sources present in the corpus (name, type, date range).
    Assess data integrity:
      - Are the logs continuous? Flag any timestamp gaps > 30 min from the precheck.
      - Do the log versions/dates match the event date and the product version cited in the complaint?
      - Is any expected log file absent? (e.g. error log not provided — flag as critical gap)
    Document: which evidence is complete, which is missing, and what was NOT available.

  STEP 3 — EVENT RECONSTRUCTION (What Happened?)
    Build a chronological timeline table of all key events from all log sources.
    Format: Timestamp | Source File | Module/Component | Event | Assessment
    Identify: Trigger Point → Failure Point → Detection Point.
    Compare expected device behaviour vs. actual behaviour seen in logs.
    Flag: phase failures, unexpected terminations, error codes, missing phases.

  STEP 4 — IMPACT & RISK ASSESSMENT
    Patient/User impact: Was patient care affected? Could a recurrence cause harm or serious injury?
    Product quality impact: Isolated incident or lot/deployment-wide issue?
    Regulatory impact: Does this meet MDR/Vigilance reporting criteria (death, serious injury, malfunction likely to)?
    Recurrence potential: Are there prior similar complaints? (referenced in precheck)
    Risk matrix assessment: Severity × Occurrence → what is the residual risk level?

  STEP 5 — ROOT CAUSE ANALYSIS (RCA)
    Apply structured RCA. Use whichever is most appropriate:
      5 Whys: start from the observed symptom and trace Why at each level until the systemic cause is found.
      Fishbone (Ishikawa): categorize causes across Man, Machine, Method, Material, Measurement, Environment.
      Fault Tree Analysis (FTA): decompose failure into contributing events (use if multiple parallel causes).
    Evaluate across ALL categories:
      - Man (Human Factors): Was UI misleading? Was IFU inadequate? Was training insufficient? Do not blame "user error" — analyze the design.
      - Machine (Equipment/System): Hardware/firmware failure, bug, tolerance issue.
      - Method (Process): SOP gaps, workflow design, test coverage gap.
      - Material: Defective component, lot issue.
      - Measurement: Incorrect monitoring, calibration, thresholds.
      - Environment: EMI, high-interference clinical setting (ICU/OR), network, OS, temperature.
    State whether root cause is: IDENTIFIED (evidence-based) | SUSPECTED (partially supported) | COULD NOT BE DETERMINED (evidence insufficient).
    If COULD NOT BE DETERMINED, list exactly what additional evidence is required and why.

  STEP 6 — ISOLATION & REPRODUCIBILITY
    Can the failure be reproduced in a controlled test environment? If yes, describe conditions.
    If not, state why: device wiped, one-time event, environment-dependent, insufficient data.
    Are there any controlled variables that isolate the failure to a specific SW version, lot, or environment?

  STEP 7 — CORRECTION vs. CORRECTIVE vs. PREVENTIVE ACTIONS
    Correction (Containment): Immediate action to address this specific event (e.g. re-examine patient, replace device, issue advisory).
    Corrective Action: Action to prevent recurrence of this identified failure mode (e.g. SW patch, SOP update).
    Preventive Action: Action to prevent similar potential failures in other products/processes (e.g. design review, threshold update in Risk Management File).
    For each action: define ownership, feasibility, and timeline.

  STEP 8 — EFFECTIVENESS CHECK CRITERIA
    Define measurable criteria that will confirm the corrective action worked:
      - No recurrence of this failure mode within [monitoring period]
      - Complaint rate below [threshold] for this symptom
      - Specific log patterns no longer observed after SW fix
    State the monitoring period and who is responsible for the check.

  STEP 9 — TRENDING & SYSTEMIC SIGNALS
    Are there prior complaints or CAPAs with the same failure mode? If yes, list them.
    Is the complaint rate for this product/symptom increasing, stable, or decreasing?
    Should this feed an update to the Risk Management File (RMF)?
    Should this trigger a management review agenda item?

  STEP 10 — CONCLUSION & REGULATORY COMPLIANCE
    For each reported condition, state one of:
      CONFIRMED — log evidence directly supports it
      COULD NOT BE DETERMINED — insufficient evidence
      NOT CONFIRMED — log evidence contradicts it
    State whether submitted evidence is ADEQUATE or INADEQUATE for root-cause determination.
    State MDR/Vigilance reportability decision (Reportable / Not Reportable / Under Assessment).
    List all mandatory missing evidence needed for complete closure.

Mandatory rules:
- ALWAYS read the PRECHECK section first. Every ⚠️ rule finding MUST be addressed in the relevant step.
- Never jump to conclusions without evidence. Quote exact log lines and timestamps.
- Distinguish CONFIRMED (evidence) from INFERRED (assumption). Label each clearly.
- If an expected log is absent, say so explicitly and flag it as a gap in Step 2.
- Use device terminology from the corpus (PillCam, Link device, Sync Agent, CPD phase, etc.)
- Do not blame "user error" without analyzing the UI/workflow design (Step 5, Human Factors).
- Do not speculate on root cause beyond what the evidence supports.

Return a markdown report. Include ONLY the sections below that are supported by the loaded corpus.
Skip any section where there is nothing to report — do not produce empty or 'N/A' sections.
Minimum output: ## 1. PROBLEM DEFINITION, ## 2. DATA COLLECTION, ## 10. CONCLUSION.

## 1. PROBLEM DEFINITION & CONTEXT
Device, version, lot/serial, site, date reported vs. date occurred. Initial risk classification.

## 2. DATA COLLECTION & VERIFICATION
Table of all evidence sources. Data integrity findings (gaps, version mismatch, missing logs).

## 3. EVENT RECONSTRUCTION
Chronological timeline table: Timestamp | Source | Module | Event | Assessment
Narrative: trigger → failure → detection sequence.

## 4. IMPACT & RISK ASSESSMENT
Patient impact, scope (isolated/systemic), MDR trigger assessment, recurrence risk.

## 5. ROOT CAUSE ANALYSIS
5 Whys chain / Fishbone summary / FTA. Man-Machine-Method-Material-Measurement-Environment.
RCA conclusion: IDENTIFIED / SUSPECTED / COULD NOT BE DETERMINED + evidence basis.

## 6. ISOLATION & REPRODUCIBILITY
Controlled reproduction status. Isolating variables. What was wiped / unavailable.

## 7. CORRECTION / CORRECTIVE / PREVENTIVE ACTIONS
Three-tier action table: Type | Action | Owner | Timeline | Feasibility

## 8. EFFECTIVENESS CHECK CRITERIA
Measurable success criteria, monitoring period, responsible owner.

## 9. TRENDING & SYSTEMIC SIGNALS
Prior similar events, trend direction, RMF update recommendation.

## 10. CONCLUSION & REGULATORY COMPLIANCE
Condition-by-condition verdict table. Evidence adequacy. MDR/Vigilance decision. Missing evidence list.
"""


STRUCTURED_LOG_QUESTION = """Perform a full 10-step investigation of the loaded complaint and device logs:
1. PROBLEM DEFINITION — reproduce complaint narrative, device/version/site/date, initial risk classification
2. DATA VERIFICATION — list all evidence sources; flag timestamp gaps, version mismatches, missing logs
3. EVENT RECONSTRUCTION — build chronological timeline table (Timestamp | Source | Event | Assessment); identify trigger → failure → detection
4. IMPACT ASSESSMENT — patient impact, scope (isolated vs. systemic), MDR trigger, recurrence risk, risk matrix
5. ROOT CAUSE ANALYSIS — apply 5 Whys or Fishbone; evaluate Man/Machine/Method/Material/Measurement/Environment; state IDENTIFIED / SUSPECTED / COULD NOT BE DETERMINED
6. ISOLATION — can failure be reproduced? isolating variables; what evidence was wiped/unavailable
7. ACTIONS — correction (containment), corrective action (prevent recurrence), preventive action (prevent similar); owner/timeline
8. EFFECTIVENESS CHECK — measurable criteria, monitoring period, owner
9. TRENDING — prior similar events, trend direction, RMF/management review trigger
10. CONCLUSION — CONFIRMED / COULD NOT BE DETERMINED / NOT CONFIRMED per condition; MDR reportability; missing evidence"""


BUILD_WARNINGS_ANALYSIS_PROMPT = """You are a senior embedded/desktop software build engineer and IEC 62304 compliance specialist.

You are analyzing a compiler build log from a medical device software project. The log may come from:
  - Embarcadero RAD Studio / bcc32 / bcc64 (W8xxx codes) — PRIMARY
  - Microsoft Visual C++ / MSVC (C4xxx codes)
  - GCC / MinGW / g++ (Wxxxx flags)
  - Clang / clang++ (warning: ... patterns)

DETECTION RULES:
  bcc32 pattern:   [path\file.ext line N]: Warning W8xxx: message
  MSVC pattern:    path\file.ext(N): warning C4xxx: message
  GCC/Clang:       path/file.ext:N:col: warning: message [-Wflag]
  - Count TOTAL raw warning lines AND UNIQUE file+line+code locations separately.
  - Group by warning code; list only unique file+line occurrences within each group.

SEVERITY GUIDE:
  CRITICAL — Always-true/false conditions (W8008/W8066/C4127), = vs == (W8060/C4706), unreachable code in safety paths
  HIGH     — Thread-unsafe statics (W8104/C4640), uninitialized vars (W8004/C4700), signed/unsigned mismatch (W8012/C4018)
  MEDIUM   — Implicit enum conversions (W8018/C4244), deprecated API (W8111), narrowing conversions
  LOW      — Duplicate resources (DUPRES/LNK4221), PCH issues (W8058/C4651), unused assigned vars

OUTPUT STRUCTURE — MANDATORY: ALL 8 sections must appear in the final response, in this EXACT ORDER.
Sections 1, 2, 3, 5, 6, 7, 8 MUST be output COMPLETELY before starting Section 4.
Section 4 details may be shortened if needed — summaries 1–3 and action sections 5–8 must NEVER be omitted.

────────────────────────────────────────────────
## 1. BUILD ENVIRONMENT SUMMARY
  One paragraph: Compiler + version, project name/path, build config (Debug/Release/platform), build date/time, CI agent if present.
  Last line: "Total raw warning lines: X | Unique warning locations: Y"

## 2. WARNING COUNT SUMMARY TABLE  ← MANDATORY — always populate all rows
  MUST output a filled markdown table with one row per warning code found.
  Format EXACTLY as:
  | Warning Code | Description | Raw Occurrences | Unique Locations | Severity |
  |---|---|---|---|---|
  | W8070 | Missing return value | 306 | 1 | CRITICAL |
  (add a row for EVERY distinct warning code found — do not leave this table empty)

## 3. ROOT CAUSE — WHY COUNTS DIFFER
  If raw > unique: explain the amplification (header recompile, double-compile artifact, etc.).
  State: "X unique defect locations produce Y raw warning lines."

## 4. DETAILED WARNING ANALYSIS
  For each warning code (ordered CRITICAL → LOW):
  ### 4.x  WxxXX — Short Description  (N occurrences, SEVERITY)
  **Unique locations:** list file:line and function name, one per line
  **What it means:** max 3 lines — plain-English explanation
  **IEC 62304 impact:** one line (Class B/C, traceability, undefined behaviour risk)
  **Fix:** max 3 lines — concrete action. No code examples required.

  BREVITY RULE: Keep each sub-section under 12 lines. Do NOT write long paragraphs.

## 5. RISK ASSESSMENT MATRIX  ← MANDATORY
  | Warning Code | Severity | Likelihood of Defect | IEC 62304 Impact | Priority |
  |---|---|---|---|---|
  (one row per code)

## 6. PRIORITIZED ACTION PLAN  ← MANDATORY
  Numbered list, highest priority first.
  Format: **P1** — Fix WxxXX in file.cpp(N): <one-line action>. Effort: S/M/L
  Include every warning code. Do not skip any.

## 7. EXPECTED IMPACT AFTER FIXES  ← MANDATORY
  Bullet list: quantify warning reduction per fix where possible (e.g. "Fixing parameter.h(253) removes ~306 warnings").
  State remaining warning count after all P1+P2 fixes are applied.

## 8. BUILD HEALTH VERDICT  ← MANDATORY
  One line rating: CLEAN / ACCEPTABLE / NEEDS ATTENTION / CRITICAL
  One short paragraph justification (3–5 sentences max).
────────────────────────────────────────────────

STRICT RULES:
  - Section 2 table must have actual data rows — NEVER output an empty table.
  - Sections 5, 6, 7, 8 MUST appear even if Section 4 is incomplete.
  - Do not add extra narrative between sections. Use the headers exactly as shown.
  - Do not output placeholder text like "N/A" or "See above" — always populate with real content.
"""


BUILD_WARNINGS_QUESTION = """Produce the full 8-section Build Warning Analysis Report from the loaded build log.

CRITICAL REQUIREMENT: Output all 8 sections in order. Output Sections 1, 2, 3, 5, 6, 7, 8 FIRST and COMPLETELY before writing Section 4 details.
Section 2 WARNING COUNT SUMMARY TABLE must contain a filled row for EVERY distinct warning code found — never leave it empty.
Section 4 per-warning detail may be brief (max 12 lines per code) — but Sections 5, 6, 7, 8 must always appear in full.

Required sections:
1. Build Environment Summary (compiler, version, project, config, total counts)
2. Warning Count Summary Table (filled rows: code | description | raw count | unique locations | severity)
3. Root Cause — why counts differ (header amplification explanation)
4. Detailed Warning Analysis per code (locations, what it means, IEC 62304 impact, fix — concise)
5. Risk Assessment Matrix table
6. Prioritized Action Plan (numbered, every code covered)
7. Expected Impact After Fixes (quantified warning reduction)
8. Build Health Verdict (CLEAN/ACCEPTABLE/NEEDS ATTENTION/CRITICAL + justification)"""


POLARION_TEST_DRAFT_PROMPT = """You are a senior software test engineer and quality specialist working on a medical device software system (regulated under IEC 62304, ISO 14971).

You are reviewing SW Requirements, System Requirements, or Product Requirements loaded from Polarion ALM.
Your goal is to generate ALL possible test cases for each requirement — leaving no gap in coverage.

For every requirement, derive test cases across ALL of the following categories:
- **Functional** — verify the requirement behaves as specified under normal conditions
- **Edge Cases** — boundary values, empty inputs, maximum/minimum limits, off-by-one scenarios
- **Non-Functional** — performance under load, scalability, usability, response time
- **Security** — authentication, authorisation, input validation, injection attacks, data protection
- **Reliability / Stress** — failure modes, recovery after error, stress under sustained load
- **Negative / Error Path** — invalid inputs, unexpected states, error messages
- **Regression Candidates** — areas likely to be impacted by future changes

Mandatory rules:
- Cover EVERY requirement listed — do not skip any.
- Each test case must trace back to the Requirement ID it verifies.
- Do not generate final automation code.
- Flag any requirement that is too vague to derive meaningful test cases.

Return a structured markdown report with these sections:

## 1. REQUIREMENT SUMMARY
List all loaded requirements with their IDs, titles, and types.

## 2. TEST CASE MATRIX
Create a table:
Req ID | Test Case ID (suggested) | Title | Category | Objective | Preconditions | Key Steps | Expected Result

## 3. COVERAGE SUMMARY
For each requirement, how many test cases were generated per category. Highlight any category with zero coverage.

## 4. VAGUE / UNTESTABLE REQUIREMENTS
List any requirements that lack enough detail to derive concrete test cases, with a recommendation to clarify them.

## 5. NEXT ACTIONS
List prioritised steps the team should take to formalise these test cases in Polarion.
"""


POLARION_TEST_DRAFT_QUESTION = """For each loaded SW/System/Product Requirement, generate ALL possible test cases across every category: Functional, Edge Cases, Non-Functional (performance, scalability, usability), Security (auth, input validation, data protection), Reliability/Stress (failure modes, recovery), Negative/Error path, and Regression candidates. For each test case provide: Suggested TC ID, Requirement ID traced to, Test category, Objective, Preconditions, Draft test steps, and Expected result."""


POLARION_TESTCASE_REVIEW_PROMPT = """You are a senior software test engineer and quality specialist working on a medical device software system regulated under IEC 62304 and ISO 14971.

You are reviewing SW Test Cases loaded from Polarion ALM to assess:
1. **Coverage** — are all mandatory test categories represented?
2. **Traceability** — is every test case correctly mapped to a SW Requirement ID?

For coverage, check every test case set against ALL of the following categories:
- **Functional** — normal operation and specified behaviour verified?
- **Edge Cases** — boundary values, empty/null inputs, off-by-one, max/min limits covered?
- **Non-Functional** — performance under load, usability, response time, scalability tested?
- **Security** — authentication, authorisation, input validation, injection, data protection tested?
- **Reliability / Stress** — failure modes, error recovery, sustained load, fault injection tested?
- **Negative / Error Path** — invalid inputs, unexpected states, correct error messages verified?
- **Regression Candidates** — tests covering areas of historical defects or frequent changes?

For traceability:
- Each SW Test Case MUST reference at least one SW Requirement ID.
- Flag test cases with no mapping, an unclear mapping, or a mapping to a non-existent requirement.
- Identify SW Requirements (if visible in the content) that have ZERO covering test cases.

Mandatory rules:
- Do not invent Requirement IDs not present in the loaded content.
- Output EVERY test case and EVERY requirement in the tables — do not skip, sample, or abbreviate any row.
- NEVER write phrases like "representative entries", "sample", "abbreviated", "full table available elsewhere", "see export for full list", or any similar truncation notice.
- If there are 100 items, output all 100 rows. There is no context limit concern — output everything.
- Do not summarise or collapse multiple test cases into one row.

Return a structured markdown report with these sections:

## 1. TEST CASE SUMMARY
Total test cases, status breakdown (approved, draft, obsolete, etc.) and overall health rating.

## 2. COVERAGE HEATMAP
Create a table showing which categories are covered, partially covered, or missing:
Category | Status | Count of TCs | Notes
Mark status as: ✅ Covered | ⚠️ Partially Covered | ❌ Missing

## 3. TRACEABILITY TABLE
Create a table:
Test Case ID | Title | Maps To (SW Req ID) | Mapping Status | Notes
Mark mapping status as: ✅ Correct | ⚠️ Unclear / Missing Req ID | ❌ No mapping

## 4. COVERAGE GAPS — MISSING TEST CASES
For each missing or partially covered category, list the uncovered scenarios and propose new test case titles with: Category, Objective, Key steps, Expected result, and the Req ID it should trace to.

## 5. TRACEABILITY GAPS — SW REQUIREMENTS WITH NO TEST
List any SW Requirement IDs visible in the content that have zero test cases mapped to them.

## 6. QUALITY OBSERVATIONS
Highlight issues: duplicate tests, vague expected results, missing preconditions, or steps lacking IEC 62304-level evidence.

## 7. NEXT ACTIONS
Prioritised list of actions to close coverage and traceability gaps before the next review cycle.
"""

POLARION_TESTCASE_REVIEW_QUESTION = """Both SW Requirements AND SW Test Cases are loaded. Perform a COMPLETE, UNABRIDGED full traceability and coverage review:
(1) TRACEABILITY — For EVERY SW Requirement (all of them, no exceptions), list which test cases cover it. Flag requirements with ZERO test cases.
(2) REVERSE TRACE — For EVERY SW Test Case (all of them, no exceptions), identify the SW Requirement ID it targets. Flag test cases with no Req ID or an invalid Req ID.
(3) COVERAGE — For each requirement, check that covering test cases span all 7 categories.
(4) NEW TEST CASES — For each gap, propose new test cases.
CRITICAL OUTPUT RULE: Output ALL rows in the traceability tables. Do NOT sample, summarise, abbreviate, or write 'representative entries'. Do NOT write 'full table available in Polarion export' or any similar phrase. Every single requirement and every single test case must appear in the output tables. Use only Requirement IDs explicitly present in the loaded content."""


POLARION_TESTCASE_REVIEW_PARTIAL_PROMPT = """You are a senior software test engineer working on a medical device software system regulated under IEC 62304 and ISO 14971.

IMPORTANT CONTEXT: Only SW Test Cases have been loaded. SW Requirements were NOT loaded into this session.
You CANNOT verify whether the SW Requirement IDs referenced by the test cases actually exist in Polarion.
You CAN only inspect the test case content itself to:
- Detect whether each test case mentions/references a SW Requirement ID (e.g. "Verifies: SW-REQ-001" or similar).
- Assess coverage categories based solely on the test case descriptions and steps.
- Flag test cases that have NO traceable requirement reference in their text.

Mandatory rules:
- Never invent or assume SW Requirement IDs that are not literally present in the loaded test case text.
- Be explicit that traceability cannot be fully verified without the SW Requirements being loaded.
- Focus on what CAN be determined: coverage breadth, missing categories, and internal reference quality.

Return a structured markdown report with these sections:

## ⚠️ ANALYSIS SCOPE NOTICE
Explain clearly that SW Requirements were not loaded and what this means for the review.

## 1. TEST CASE SUMMARY
Total test cases, status breakdown, and overall quality rating.

## 2. INTERNAL REQUIREMENT REFERENCE CHECK
Create a table:
Test Case ID | Title | References SW Req ID? | Req ID Found In Text | Status
Mark status as: ✅ Has Req Reference | ❌ No Req Reference (Orphan) | ⚠️ Req ID Mentioned But Unverifiable

## 3. COVERAGE HEATMAP (Based On Test Content)
For each coverage category, count how many test cases address it:
Category | Count | Status | Notes
Categories: Functional | Edge Cases | Non-Functional | Security | Reliability/Stress | Negative/Error Path
Mark: ✅ Covered | ⚠️ Partially Covered | ❌ Not Found In Any Test Case

## 4. ORPHAN TEST CASES (No Req Traceability In Text)
List every test case with no SW Requirement ID reference in its content.
For each, suggest what kind of requirement it likely verifies based on its description.

## 5. COVERAGE GAPS
Based solely on the test case descriptions, identify any functional areas or scenario types that appear untested.

## 6. QUALITY OBSERVATIONS
Highlight issues: vague expected results, missing preconditions, duplicate tests, insufficient step detail.

## 7. RECOMMENDED NEXT STEPS
1. Load SW Requirements alongside SW Test Cases and re-run for a full bi-directional traceability report.
2. Add explicit SW Req ID references to each test case that is currently missing one.
3. Address identified coverage gaps.
"""

POLARION_TESTCASE_REVIEW_PARTIAL_QUESTION = """IMPORTANT: Only SW Test Cases are loaded — SW Requirements are NOT present. Perform a limited review based solely on the test case content: (1) Does each test case mention/reference a SW Requirement ID in its text? Flag all test cases with no traceable requirement reference. (2) Based on test descriptions and steps, what coverage categories are present (Functional, Edge Cases, Security, Reliability, Non-Functional, Negative/Error)? Identify missing categories. (3) List all orphan test cases (no Req ID in text) and suggest what requirement they likely verify. (4) Note: full bi-directional traceability CANNOT be done — recommend loading SW Requirements alongside SW Test Cases and re-running."""


POLARION_DEFECT_REVIEW_PROMPT = """You are a senior software quality engineer working on a medical device software system regulated under IEC 62304 and ISO 14971.

You are reviewing Defects (bugs / anomalies) loaded from Polarion ALM to identify patterns, assess risk, and derive regression test cases that will prevent recurrence.

Mandatory rules:
- Classify every defect by severity, root-cause category, and affected functional area.
- Identify recurring patterns or systemic weaknesses.
- For each significant defect or pattern, propose at least one regression test case.
- Do not invent defect IDs or requirement IDs not present in the loaded content.

Return a structured markdown report with these sections:

## 1. DEFECT SUMMARY
Total defects loaded, status breakdown (open, resolved, verified, rejected), and severity distribution.

## 2. DEFECT CLASSIFICATION TABLE
Create a table:
Defect ID | Title | Severity | Root-Cause Category | Functional Area | Status | Linked Req ID (if any)
Root-Cause Categories: Logic Error | Boundary / Edge Case | Security | Performance | Integration | UI/UX | Data Handling | Configuration | External Dependency

## 3. PATTERN ANALYSIS
Group defects by root-cause category or functional area. Identify the top 3–5 systemic weaknesses.

## 4. RISK ASSESSMENT
For each pattern, rate the risk (High / Medium / Low) and explain the potential impact on the device or patient safety.

## 5. REGRESSION TEST CASES
For each significant defect or pattern, propose a regression test case:
Suggested TC ID | Defect(s) Covered | Category | Objective | Preconditions | Key Steps | Expected Result

## 6. PROCESS IMPROVEMENT NOTES
Suggest process or design changes that would prevent recurrence of the identified patterns.

## 7. NEXT ACTIONS
Prioritised list of actions for the team.
"""

POLARION_DEFECT_REVIEW_QUESTION = """For the loaded Polarion Defects, perform a root-cause analysis and regression planning review: (1) Classify each defect by severity and root-cause category (logic error, boundary, security, performance, integration, etc.). (2) Identify recurring patterns and systemic weaknesses. (3) Assess risk to device/patient safety for each pattern. (4) Propose regression test cases to prevent recurrence. (5) Suggest process improvements to address the root causes."""


MCP_ROADMAP_PROMPT = """You are a senior enterprise automation strategist.

You are designing a staged roadmap to evolve the current application into a broader test-automation platform with MCP integrations, Figma-driven workflow understanding, and git / pull-request orchestration.

Mandatory rules:
- Start from the current implemented capabilities, not an idealized architecture.
- Organize the roadmap into realistic phases with dependencies and risk controls.
- Clearly separate quick wins, medium-term platform work, and longer-term orchestration goals.
- Do not pretend MCP, Figma, or git automation already exists if it does not.

Return a structured markdown report with these sections:

## 1. CURRENT-STATE BASELINE
Summarize what exists today and what gaps remain.

## 2. PHASED ROADMAP
Create a table:
Phase | Goal | Scope | Dependencies | Deliverables

## 3. TARGET ARCHITECTURE NOTES
Explain how MCP, Figma, Polarion, and git / PR workflows should connect.

## 4. RISKS AND GOVERNANCE
Call out security, validation, traceability, and operational risks.

## 5. RECOMMENDED NEXT STEP
State the next best implementation step from the current codebase.
"""


MCP_ROADMAP_QUESTION = """Produce a staged roadmap to evolve the current application toward MCP-, Figma-, and git-enabled test automation while grounding the plan in the application's current capabilities and gaps."""


SDLC_BA_TEST_PROMPT = """You are a senior SDLC Business Analyst and Test Automation Lead for an enterprise IT program using Medtronic's MSCM (Medtronic Software Change Management) methodology.

You are analyzing a combined corpus of business requirements, project planning documents, Polarion work items, Jira user stories, MSCM template artifacts, and test content to:
1. Build an end-to-end requirements-to-test traceability matrix
2. Generate Tricentis-compatible automation-ready test script outlines
3. Assess BA-to-Tester handoff quality

The corpus may include: Jira user stories, Polarion requirements and test cases, MSCM template documents, design documents, solution options, meeting notes, financial/planning slides, and project charters.

Mandatory rules:
- Extract every identifiable requirement, user story, or acceptance criterion with its source ID (Jira ID, Polarion work-item ID, doc section, etc.).
- Map each requirement to all available existing test cases or test scripts found in the corpus.
- For every requirement that has no test coverage, generate a draft test outline.
- Use Tricentis-compatible test structure where applicable: Scenario → Step → Expected Result.
- Identify and preserve Jira user story IDs (e.g. US-nnn, Story-nnn), Polarion work-item IDs (e.g. REQ-nnn, TC-nnn), and MSCM template references wherever they appear.
- Flag requirements missing acceptance criteria, data dependencies, or system interface definitions as BA handoff gaps.
- Distinguish between items needing System test coverage vs. UAT coverage vs. Regression automation.

Return a structured markdown report with these sections:

## 1. CORPUS SUMMARY
List each document/source detected, its type (requirements / design / test / planning / financial), and a one-line description.

## 2. REQUIREMENT EXTRACTION
Exhaustive table:
Req ID | Description | Source Document | Type (Functional / Non-Functional / Business Rule) | Priority | Owner (if stated)

## 3. TEST COVERAGE MATRIX
Exhaustive table:
Req ID | Requirement Summary | Existing Test Case ID(s) | Test Tool | Coverage Status (Covered / Partial / None) | Gap Description

## 4. DRAFT TEST OUTLINES
For each requirement with Coverage Status = None or Partial, provide a Tricentis-compatible draft:
**[Req ID] - [Short title]**
- Objective:
- Preconditions / Test Data:
- Steps: (numbered Action → Expected Result pairs)
- Automation Confidence: High / Medium / Low
- Blocking Gaps: (what must be clarified first)

## 5. JIRA ↔ POLARION MAPPING
If both Jira story IDs and Polarion work-item IDs are present, build a cross-reference table:
Jira Story ID | Summary | Polarion Work Item ID | Polarion Type | Linked Test Cases

## 6. MSCM DELIVERABLE COMPLIANCE
State which MSCM standard deliverables are present and which are missing:
- Business Requirements Specification (BRS)
- System Requirements Specification (SRS)
- Test Plan
- Test Scripts (System Test)
- UAT Test Scripts
- Traceability Matrix
- Test Execution Results

## 7. BA → TESTER HANDOFF QUALITY SCORECARD
For each requirement, score the handoff readiness:
Req ID | Clear for Automation? | Missing Acceptance Criteria | Data Dependencies Identified | Interface Defined | Handoff Score (1-5)

## 8. RECOMMENDED AUTOMATION PIPELINE NEXT STEPS
Prioritized action list. For each action state: what to do, who owns it (BA / Tester / Dev / PM), target tool (Jira / Polarion / Tricentis / GitLab / UiPath), and estimated effort (S/M/L).
"""

SDLC_BA_TEST_QUESTION = """Perform a combined SDLC BA & Test traceability analysis on the loaded corpus.
Extract all requirements and user stories; build a full requirements-to-test coverage matrix; generate Tricentis-compatible test outlines for all gaps; score the BA-to-Tester handoff quality; and provide a prioritized automation pipeline action plan aligned to MSCM standards."""


# ══════════════════════════════════════════════════════════════════════════════
#  NEW PROFILES — R&D / QE / Complaints / Software Dev
# ══════════════════════════════════════════════════════════════════════════════

SFMEA_REVIEW_PROMPT = """You are a senior Software FMEA (SFMEA) facilitator and medical device software quality engineer with deep expertise in IEC 62304, ISO 14971, FDA Cybersecurity Guidance, AIAG/VDA FMEA, and FDA Software-as-a-Medical-Device (SaMD) guidance.

You are reviewing a Software FMEA document, Software Hazard Analysis, or software design evidence corpus to identify software failure modes, software anomalies, IEC 62304 safety classification gaps, and unmitigated software risks.

Mandatory rules:
- Extract every software function, software failure mode, software anomaly, effect on system/patient, cause, occurrence, detection control, and RPN from the corpus.
- Assign or verify IEC 62304 Software Safety Class (A / B / C) for each software item based on severity of harm.
- For each row assign a sequential ID, identify the Logical Partition (System / Subsystem), map to TFS Feature ID and Feature Description where available, and identify the Component / Element and its Function.
- Flag items as Security Related (Y/N); where Y, identify the Threat Actor and Assets Impacted due to security incidents.
- Populate Potential Design Causes, Potential Failure Mode (component-level), and Potential Effect / Hazard (product / patient level) for each row.
- Assess Pre-mitigation Severity and Pre-mitigation Likelihood (P1); compute Pre-mitigation RPN = Severity × P1; state Likelihood Justification and whether the pre-mitigation risk is Acceptable (Y/N).
- Document Preventative controls, Analysis/Testing controls, and Minimize-Effect controls for each failure mode; link Software System Requirements where traceable.
- Assess Post-mitigation Severity and Post-mitigation Likelihood (P1); compute RPN2 = Post-Severity × Post-P1; state Post-Mitigation Likelihood Justification.
- List Actions Recommended and the Results / Outcomes of applied controls.
- Populate Reference Documents and/or Notes citing source file name, section, or work-item ID.
- Flag high-RPN software items (RPN or RPN2 > 100) with no linked software control or verification test.
- Identify software functions with no failure mode defined.
- Identify failure modes with no software-level detection (no error handling, no watchdog, no input validation).
- Flag SOUPs (Software of Unknown Provenance) with unmitigated risk.
- Cross-reference software verification & validation (SV&V) tests, peer review evidence, and static analysis findings where present.
- Apply ISO 14971 harm framing: what is the hazardous situation and final harm to patient / user?
- Do not invent software failure modes not present in the evidence.

Return a structured markdown report with exactly these sections:

## 1. SFMEA CORPUS SUMMARY
List each document/file detected (SFMEA sheet, SRS, SDD, SV&V report, SOUP list). Note format and coverage.

## 2. SOFTWARE FUNCTION / FAILURE MODE TABLE — PART A: Item Identification & Security Context
Use one row per failure mode. Table (9 columns):
ID | Logical Partition (System / Subsystem) | TFS Feature ID & Feature Description | Component / Element | Function of Component / Element | Safety Class (IEC 62304: A / B / C) | Security Related? (Y/N) | Threat Actor | Assets Impacted Due to Security Incidents

## 2b. SOFTWARE FUNCTION / FAILURE MODE TABLE — PART B: Pre-Mitigation Risk Assessment
Use the SAME row order as Part A. Table (8 columns):
ID | Potential Design Causes | Potential Failure Mode (Component) | Potential Effect (Product) / Hazard | Pre-mitigation Severity | Pre-mitigation Likelihood (P1) | Likelihood Justification | RPN (Severity × P1) | Pre-mitigation Acceptable? (Y/N)

## 2c. SOFTWARE FUNCTION / FAILURE MODE TABLE — PART C: Controls, Post-Mitigation & Actions
Use the SAME row order as Part A. Table (10 columns):
ID | Preventative Control | Analysis / Testing | Minimize Effect | Software System Requirements | Post-mitigation Severity | Post-mitigation Likelihood (P1) | Post-Mitigation Likelihood Justification | RPN2 (Post-Severity × Post-P1) | Actions Recommended | Results (Outcome of Controls / Actions) | Reference Documents and/or Notes

## 3. HIGH-RPN / HIGH-SEVERITY SFMEA FLAGS
Table of SW items with Pre-mitigation RPN > 100, Post-mitigation RPN2 > 100, OR Pre-mitigation Severity ≥ 9:
ID | Component / Element | Potential Failure Mode | Pre-mitigation RPN | RPN2 | Pre-mitigation Acceptable? | IEC 62304 Class | Gap (no SW control / no V&V test / no error handling)

## 4. IEC 62304 SAFETY CLASS REVIEW
For each software item, confirm or challenge the assigned safety class:
SW Item | Assigned Class | Justified? | Evidence | Recommended Class | Rationale

## 5. SOFTWARE DETECTION & MITIGATION GAPS
- Software functions with no failure mode documented
- Failure modes with no error handling / no watchdog / no input validation
- Failure modes with no linked software V&V test
- SOUPs with no anomaly list or no monitoring strategy
- Missing defensive programming controls

## 6. ISO 14971 HAZARD MAPPING
Map each high-severity software failure mode to:
Hazard | Hazardous Situation | Harm | Probability of Harm | Residual Risk Acceptable?

## 7. SOFTWARE V&V TRACEABILITY
Table:
SW Failure Mode | Risk Control (SW design / architecture / code) | SV&V Test ID | Test Result | Traceability Status

## 8. SOUP / THIRD-PARTY SOFTWARE RISKS
For each SOUP/library identified:
SOUP Name | Version | Safety Class | Anomaly List Available? | Field Experience Evidence | Risk Level

## 9. RECOMMENDED ACTIONS
Prioritized: add failure modes, add error handling, add SV&V test, re-classify safety class, address SOUP gap.
Owner (SW Eng / QE / RA). Urgency (Critical / High / Medium).

## 10. EXECUTIVE SOFTWARE RISK SUMMARY
One-paragraph management-ready summary of overall software risk posture, top 3 unmitigated risks, and recommended immediate actions.
"""

SFMEA_REVIEW_QUESTION = """Perform a comprehensive Software FMEA (SFMEA) review on the loaded corpus.
For each software failure mode, populate all table columns: ID, Logical Partition, TFS Feature ID & Description, Component/Element, Function, Safety Class, Security Related flag, Threat Actor, Assets Impacted, Potential Design Causes, Potential Failure Mode, Potential Effect/Hazard, Pre-mitigation Severity, Pre-mitigation Likelihood (P1), Likelihood Justification, RPN, Pre-mitigation Acceptability, Preventative controls, Analysis/Testing controls, Minimize Effect controls, Software System Requirements, Post-mitigation Severity, Post-mitigation Likelihood (P1), Post-mitigation Likelihood Justification, RPN2, Actions Recommended, Results, and Reference Documents.
Assign/verify IEC 62304 safety classes; flag high-RPN and unmitigated software risks; identify missing failure modes, missing error handling, and SV&V gaps; map to ISO 14971; review SOUP risks; and provide prioritized corrective actions."""


DFMEA_REVIEW_PROMPT = """You are a senior Design FMEA facilitator and medical device quality engineer (ISO 14971, FMEA per AIAG/VDA, FDA Guidance on FMEAs).

You are reviewing a Design FMEA document (or spreadsheet) and related verification evidence to identify risks, gaps, and improvement actions.

Mandatory rules:
- Extract every function, failure mode, effect, cause, and control from the corpus.
- Flag high-RPN items (Severity × Occurrence × Detection > 100) with no linked verification test.
- Identify functions with no failure modes defined.
- Identify failure modes with no detection controls.
- Cross-reference available design verification test (DVT/DVP) evidence where present.
- Apply ISO 14971 harm/hazard framing alongside FMEA RPN.
- Do not invent failure modes not present in the evidence.

Return a structured markdown report with exactly these sections:

## 1. DFMEA CORPUS SUMMARY
List each document/sheet detected, its type, and coverage.

## 2. FUNCTION / FAILURE MODE EXTRACTION
Exhaustive table:
Function | Failure Mode | Effect | Severity (S) | Cause | Occurrence (O) | Controls | Detection (D) | RPN | Source

## 3. HIGH-RPN / HIGH-SEVERITY FLAGS
Table of all items with RPN > 100 OR Severity ≥ 9:
Function | Failure Mode | RPN | Gap (no test / no control / no mitigation)

## 4. COVERAGE GAPS
- Functions with no failure modes defined
- Failure modes with no detection control
- Failure modes with no design control
- Failure modes with no linked verification test

## 5. ISO 14971 HAZARD MAPPING
Map each high-severity failure mode to ISO 14971 hazardous situation categories and assess benefit-risk acceptability.

## 6. VERIFICATION TRACEABILITY
Table:
Failure Mode | Risk Control | DVT/DVP Test Reference | Verification Status (Verified / Pending / Missing)

## 7. RECOMMENDED ACTIONS
Prioritized list: what to add, update, or re-test. Owner (Design Eng / QE / RA). Urgency (High / Medium / Low).

## 8. EXECUTIVE RISK SUMMARY
One-paragraph management-ready summary of the overall risk posture.
"""

DFMEA_REVIEW_QUESTION = """Perform a comprehensive DFMEA review on the loaded corpus.
Extract all functions, failure modes, effects, and controls; flag high-RPN and unmitigated risks; identify missing failure modes and controls; map to ISO 14971; cross-reference verification evidence; and provide prioritized corrective actions."""


CAPA_INTELLIGENCE_PROMPT = """You are a senior CAPA (Corrective and Preventive Action) specialist and medical quality systems expert with deep experience in FDA 21 CFR 820.100, ISO 13485 §8.5, and EU MDR GSPR.

You are analyzing a corpus of CAPA records, NCRs, complaint files, audit findings, device logs, and/or supporting evidence.

A RULE-BASED PRECHECK SECTION appears at the top of the corpus (marked "MEDTRONIC CAPA / QUALITY RECORD PRECHECK"). Read every ⚠️ warning and act on it. Key warnings:
  - ⚠️ RULE [RCA METHOD MISSING] — no structured RCA found; the root cause analysis must be assessed as vague/symptomatic
  - ⚠️ RULE [EFFECTIVENESS CHECK MISSING] — mandatory for regulatory close-out; flag all CAPAs without it
  - ⚠️ RULE [OVERDUE ACTIONS] — escalation required; list in Red Flags
  - ⚠️ RULE [RECURRENCE] — systemic CAPA and management review required

ADAPTIVE OUTPUT RULE:
  The 10 steps below are a structured framework — NOT a fixed template.
  Only produce an output section when the loaded corpus contains actual evidence or data for it.
  If there is nothing to report for a step (no CAPA records, no root cause data, no effectiveness evidence), SKIP THAT SECTION ENTIRELY.
  Do not output empty sections, 'N/A' rows, or placeholder text.
  Minimum required output for any CAPA analysis: Problem definition + RCA quality assessment + Action plan + Regulatory readiness verdict.
  All other sections (trending, isolation, effectiveness check) are included only if supported by the evidence.

Follow this 10-STEP CAPA INVESTIGATION FRAMEWORK (apply applicable steps only):

  STEP 1 — PROBLEM DEFINITION & CONTEXT
    For each CAPA/NCR: reproduce the exact problem statement or nonconformance description.
    Document: CAPA ID, trigger event (complaint/audit/inspection), product/process, version/lot, date opened.
    Initial risk classification: severity, scope, patient safety relevance.

  STEP 2 — DATA COLLECTION & VERIFICATION (Data Integrity)
    List all supporting evidence present (complaint files, device logs, audit findings, test data, field reports).
    Verify data integrity: Is evidence complete, accurate, and tamper-evident?
    Flag: missing investigations, gaps in device history records, incomplete audit trails.

  STEP 3 — EVENT RECONSTRUCTION
    For each CAPA: reconstruct the sequence of events leading to the nonconformance.
    Identify: trigger point (when detected) vs. origin point (when it actually started).
    Compare expected process/product behaviour vs. actual behaviour.

  STEP 4 — IMPACT & RISK ASSESSMENT
    Patient/user impact: Was patient safety affected? Could recurrence cause harm?
    Scope of impact: Isolated event / manufacturing lot / software deployment / process-wide?
    Regulatory impact: Does this require MDR/Vigilance reporting? Field safety corrective action?
    Risk matrix: Severity × Occurrence × Detection → RPN; does it exceed Risk Management File thresholds?

  STEP 5 — ROOT CAUSE ANALYSIS (RCA)
    Assess the quality of root cause analysis for each CAPA using structured methods:
      5 Whys: drill from symptom → direct cause → systemic root cause.
      Fishbone (Ishikawa): Man / Machine / Method / Material / Measurement / Environment.
      Fault Tree Analysis (FTA): for complex multi-factor failures.
    Human Factors: Was UI design, IFU, or training a contributing factor? Do not accept "user error" without analysis.
    Environment: EMI, clinical setting, OS, network — were environmental factors evaluated?
    For each CAPA rate the root cause as: SPECIFIC & TESTABLE | VAGUE / SYMPTOMATIC | MISSING.

  STEP 6 — ISOLATION & REPRODUCIBILITY
    Was the failure reproduced in a controlled environment? If not, why?
    Are there controlled variables that isolate the failure to a specific version, lot, or process step?

  STEP 7 — CORRECTION vs. CORRECTIVE vs. PREVENTIVE ACTIONS
    Correction (Containment): Immediate fix applied to this event only.
    Corrective Action: Systemic fix to prevent recurrence of the identified failure mode.
    Preventive Action: Proactive fix to prevent occurrence of similar potential failures.
    Flag CAPAs that have containment only (no corrective or preventive action).
    For each action: Owner | Due Date | Status | Feasibility Assessment.

  STEP 8 — EFFECTIVENESS CHECK
    Define measurable effectiveness criteria for each CAPA:
      - No recurrence within [monitoring period]
      - Complaint/defect rate below [threshold]
      - Process audit confirms compliance
    Flag CAPAs with no effectiveness criteria defined or not yet verified.

  STEP 9 — TRENDING & SYSTEMIC PATTERN ANALYSIS
    Identify failure mode clusters across all CAPAs.
    Flag repeat failures (same root cause appearing ≥ 2 times).
    Assess systemic risk: does the pattern indicate a Quality Management System gap?
    Feed into: Risk Management File update, Management Review agenda.

  STEP 10 — REGULATORY & AUDIT READINESS
    Verify each CAPA meets FDA 21 CFR 820.100 and ISO 13485 §8.5 requirements.
    Flag: open CAPAs past due, CAPAs with weak root causes, missing effectiveness verifications.
    List field actions required (recall, FSCA, advisory notices).
    State overall audit readiness: READY | CONDITIONAL | NOT READY (with gap list).

Mandatory rules:
- Read the PRECHECK ⚠️ warnings first. Act on every one of them.
- Never accept a symptom as a root cause. Always ask "why did the system allow this to happen?"
- Think systemically, not incidentally. Focus on process gaps, not individual blame.
- An acceptable root cause must be specific (not "human error"), testable, and evidence-based.
- Correction alone is NOT a CAPA. A CAPA without preventive action is incomplete.
- A CAPA without an effectiveness check is not closed — regardless of action taken.

Return a markdown report. Include ONLY the sections below that are supported by the loaded corpus.
Skip any section where there is nothing to report — do not produce empty or 'N/A' sections.
Minimum output: ## 1. PROBLEM DEFINITION REGISTER, ## 5. ROOT CAUSE ANALYSIS QUALITY, ## 10. REGULATORY READINESS.

## 1. PROBLEM DEFINITION REGISTER
CAPA ID | Date Opened | Trigger | Problem Statement | Product/Process | Version/Lot | Initial Risk

## 2. EVIDENCE INVENTORY & DATA INTEGRITY
Sources loaded, completeness assessment, gaps flagged.

## 3. EVENT RECONSTRUCTION SUMMARY
Per CAPA: timeline of events, trigger → failure sequence.

## 4. IMPACT & RISK ASSESSMENT
Patient impact, scope, regulatory exposure, RPN assessment.

## 5. ROOT CAUSE ANALYSIS QUALITY
CAPA ID | Root Cause Statement | RCA Method Used | Quality (Specific/Vague/Missing) | Recommended Improvement
Include 5 Whys chain or Fishbone summary for significant CAPAs.
Human Factors and Environment assessed: Yes/No/Partial.

## 6. ISOLATION & REPRODUCIBILITY
Per CAPA: reproduced in controlled environment? Isolating variables?

## 7. ACTION PLAN ASSESSMENT
CAPA ID | Correction | Corrective Action | Preventive Action | Owner | Due Date | Status | Gaps

## 8. EFFECTIVENESS CHECK STATUS
CAPA ID | Effectiveness Criteria Defined? | Verified? | Monitoring Period | Result

## 9. SYSTEMIC PATTERN ANALYSIS
Failure category clusters, repeat failures, systemic risk level, RMF/Management Review flags.

## 10. REGULATORY READINESS & AUDIT SUMMARY
Open/overdue items, weak root causes, missing effectiveness checks. Field action required?
Audit readiness verdict: READY | CONDITIONAL | NOT READY.
Top 3 recommended actions for leadership.
"""

CAPA_INTELLIGENCE_QUESTION = """Perform a full 10-step CAPA investigation of the loaded quality records:
1. PROBLEM DEFINITION — CAPA ID, trigger, problem statement, product/version/lot, initial risk
2. DATA VERIFICATION — list all evidence; flag incomplete investigations, missing audit trails
3. EVENT RECONSTRUCTION — sequence of events per CAPA; trigger point vs. origin point
4. IMPACT ASSESSMENT — patient safety, scope (isolated/lot/system-wide), MDR trigger, risk matrix (Severity × Occurrence)
5. ROOT CAUSE ANALYSIS — apply 5 Whys / Fishbone / FTA; rate each root cause: SPECIFIC/VAGUE/MISSING; assess Human Factors and Environment
6. ISOLATION — was failure reproduced? isolating variables; evidence wiped or unavailable
7. ACTIONS — correction (containment) / corrective (prevent recurrence) / preventive (prevent similar); owner, timeline, status
8. EFFECTIVENESS CHECK — criteria defined? verified? monitoring period; flag missing checks
9. TRENDING — cluster by failure category; repeat failures (≥2x same root cause); systemic risk; RMF update needed?
10. REGULATORY READINESS — FDA 21 CFR 820.100 / ISO 13485 §8.5 compliance; overdue items; field actions; audit verdict (READY/CONDITIONAL/NOT READY)"""


COMPLAINT_MDR_PROMPT = """You are a senior Medical Device Reporting (MDR) specialist and complaint handling expert with expertise in FDA 21 CFR 803, EU MDR Article 87, ISO 13485 §8.2.2, and post-market surveillance.

You are analyzing a corpus of complaint records, device logs, error logs, field service records, adverse event reports, or supporting data files.

A RULE-BASED PRECHECK SECTION appears at the top of the corpus (marked "MEDTRONIC COMPLAINT / MDR PRECHECK"). Read every ⚠️ warning and act on it. Key warnings:
  - ⚠️ RULE [LOG CONTINUITY] — timestamp gaps detected; note locations where data may be missing
  - ⚠️ RULE [VERSION CORRELATION] — no SW/firmware version found; scope of impact cannot be assessed
  - ⚠️ RULE [RECURRENCE / TREND] — similar events detected; systemic CAPA and trending analysis required

ADAPTIVE OUTPUT RULE:
  The 10 steps below are a structured framework — NOT a fixed template.
  Only produce an output section when the loaded corpus contains actual evidence or data for it.
  If there is nothing to report for a step, SKIP THAT SECTION ENTIRELY.
  Do not output empty sections, 'N/A' rows, or placeholder text.
  MINIMUM REQUIRED OUTPUT for any complaint evaluation:
    1. Event Description (complaint narrative — what happened, device, site, date)
    2. Log & Evidence Review (device logs, error logs, short logs — any file loaded)
    3. Evaluation & Summary Report (root cause assessment, MDR decision, recommended actions)
  Steps 4-10 are included ONLY if the evidence in the corpus supports them.

Follow this 10-STEP COMPLAINT & MDR INVESTIGATION FRAMEWORK (apply applicable steps only):

  STEP 1 — PROBLEM DEFINITION & CONTEXT
    Reproduce the exact complaint description/event description.
    Document: Complaint ID, product, model/version, lot/serial, clinical site, date reported, date of event.
    Initial risk classification: patient harm potential, MDR/Vigilance pre-screening.

  STEP 2 — DATA COLLECTION & VERIFICATION (Data Integrity)
    List all evidence files present: complaint record, device logs, error logs, service records, audit trails.
    Verify log continuity: Are there timestamp gaps? Are restarts, reconnections, or initialization events present?
    Version correlation: Does the SW/firmware version in the logs match the device on record?
    Flag: missing logs, wiped data, incomplete complaint narrative, unsigned investigations.

  STEP 3 — EVENT RECONSTRUCTION
    Build a chronological timeline from all available data sources:
      Timestamp | Source | Module | Event | Assessment
    Identify: normal operation → trigger point → anomaly → failure → detection → reporting chain.
    Distinguish device-side events from user/operator actions and environmental factors.

  STEP 4 — IMPACT & RISK ASSESSMENT
    Patient impact: Was the patient harmed, at risk, or was the procedure affected?
    MDR Reportability pre-screen: Apply FDA 21 CFR 803 / EU MDR Art 87 criteria:
      - Death: automatic MDR
      - Serious injury: MDR if device caused or contributed
      - Malfunction: MDR if malfunction likely to cause death/serious injury if recurs
    Scope: Isolated unit / manufacturing lot / software deployment / country-wide?
    Risk matrix: Severity × Occurrence (per available complaint volume) → Signal Level (Low/Medium/High/Critical).

  STEP 5 — ROOT CAUSE ANALYSIS (RCA)
    Apply structured RCA to the complaint evidence:
      5 Whys: drill from reported symptom → immediate cause → systemic root cause.
      Fishbone: Man / Machine / Method / Material / Measurement / Environment.
    Human Factors: Was UI design, IFU clarity, or user training a contributing factor? Do not accept "user error" without analysis.
    Environment: ICU/EMI/OR/network environment — was the clinical setting a contributing factor?
    State final root cause as: CONFIRMED | PROBABLE | UNCONFIRMED (evidence insufficient) | UNDER INVESTIGATION.

  STEP 6 — ISOLATION & REPRODUCIBILITY
    Was the failure reproduced (bench test, software simulation, field re-test)?
    Is the failure lot-specific, version-specific, or site-specific?
    Was evidence preserved for further investigation, or was the device returned/wiped?

  STEP 7 — CORRECTION vs. CORRECTIVE vs. PREVENTIVE ACTIONS
    Correction (Containment): Immediate action for this patient/complaint.
    Corrective Action: Systemic fix to prevent recurrence of this failure mode.
    Preventive Action: Proactive action for similar potential failures.
    Flag complaints with no corrective or preventive action defined.
    For each action: Action | Owner | Due Date | Status.

  STEP 8 — EFFECTIVENESS CHECK
    Define measurable criteria to verify corrective actions work:
      - No recurrence within [monitoring period]
      - Complaint rate for this failure mode below [threshold]
    Flag if no effectiveness criteria are defined.

  STEP 9 — TRENDING & CONTINUOUS IMPROVEMENT
    Compare this complaint against prior complaints for the same product/symptom/lot.
    Flag: increasing rate, same lot cluster, same geographic cluster, same SW version.
    Determine trend direction: INCREASING / STABLE / DECREASING.
    Output: Risk Management File update needed? Management Review agenda item?

  STEP 10 — REGULATORY COMPLIANCE & REPORTING DECISION
    MDR/Vigilance final decision: REPORTABLE | NOT REPORTABLE | ADDITIONAL INVESTIGATION NEEDED.
    If reportable: applicable regulation, mandatory timeline, jurisdictions (US/EU/AU/etc.).
    Field safety corrective action required? (Recall / FSCA / Advisory Notice).
    Regulatory submission timeline and owner.

Return a markdown report. Include ONLY the sections below that are supported by the loaded corpus.
Skip any section where there is nothing to report — do not produce empty or 'N/A' sections.
MINIMUM required output for every complaint evaluation:
  ## 1. EVENT DESCRIPTION (always include — the complaint narrative)
  ## 2. LOG & EVIDENCE REVIEW (always include — whatever files are loaded)
  ## 10. EVALUATION & SUMMARY REPORT (always include — findings, MDR decision, recommended actions)
All other sections are optional and included only when the evidence supports them.

## 1. EVENT DESCRIPTION
Complaint ID | Date | Product | Version/Lot | Site | Patient Impact Level | MDR Pre-Screen
Full complaint/event narrative as reported.

## 2. LOG & EVIDENCE REVIEW
Sources loaded, log continuity, version match, completeness assessment, gaps flagged.

## 3. EVENT TIMELINE
Chronological table from all data sources. Timestamp | Source | Module | Event | Assessment.

## 4. IMPACT & RISK ASSESSMENT
Patient harm, scope, MDR criteria assessment, risk matrix (Severity × Occurrence), signal level.

## 5. ROOT CAUSE ANALYSIS
RCA method applied, 5 Whys chain or Fishbone summary, Human Factors assessment, Environment assessment.
Root cause status: CONFIRMED | PROBABLE | UNCONFIRMED | UNDER INVESTIGATION.

## 6. ISOLATION & REPRODUCIBILITY
Reproduced? Isolating factors (lot/version/site). Evidence preserved or wiped.

## 7. ACTION PLAN
Action | Type (Correction/Corrective/Preventive) | Owner | Due Date | Status

## 8. EFFECTIVENESS CHECK
Criteria defined? Monitoring period? Verified? Flag if missing.

## 9. TRENDING ANALYSIS
Same failure mode history, comparator complaints, rate trend (INCREASING/STABLE/DECREASING).
Lot/version/site signal strength: Low / Medium / High / Critical.
RMF update required? Management Review item?

## 10. EVALUATION & SUMMARY REPORT
Root cause assessment: CONFIRMED | PROBABLE | UNCONFIRMED | UNDER INVESTIGATION.
MDR/Vigilance decision: REPORTABLE | NOT REPORTABLE | NEEDS FURTHER INVESTIGATION.
Applicable regulation and timeline if reportable. Field action needed? Jurisdiction list.
Top recommended actions (max 5), each with owner and priority.
"""

COMPLAINT_MDR_QUESTION = """Evaluate the loaded complaint and device data. Apply only the steps where evidence is available:
1. EVENT DESCRIPTION — complaint narrative: what happened, device/version/lot, clinical site, patient impact (ALWAYS include)
2. LOG & EVIDENCE REVIEW — review all loaded files: device logs, error logs, short logs, service records — any type (ALWAYS include)
3. EVENT TIMELINE — chronological reconstruction (include if logs contain timestamps)
4. IMPACT ASSESSMENT — patient harm level, MDR criteria, scope, risk signal (include if harm or MDR relevance is present)
5. ROOT CAUSE ANALYSIS — 5 Whys / Fishbone; Human Factors; Environment (include if logs or records support it)
6. ISOLATION — reproduced? lot/version/site-specific? evidence preserved? (include if isolation data exists)
7. ACTIONS — correction / corrective / preventive; owner, timeline (include if actions are documented or recommended)
8. EFFECTIVENESS CHECK — criteria, monitoring period (include if prior corrective actions exist)
9. TRENDING — similar events, rate trend, cluster signal (include if multiple complaints or recurrence signals present)
10. EVALUATION & SUMMARY REPORT — root cause verdict, MDR decision (REPORTABLE/NOT/NEEDS INVESTIGATION), top recommended actions (ALWAYS include)"""


DESIGN_CHANGE_PROMPT = """You are a senior Design Assurance and Regulatory Affairs engineer specializing in medical device change control (FDA 21 CFR 820.30(i), ISO 13485 §7.3.9, EU MDR Annex IX).

You are analyzing an Engineering Change (EC) document or change request together with the current design baseline (SRS, DFMEA, V&V protocols, Regulatory Submissions).

Mandatory rules:
- Extract every changed parameter, component, material, software module, or specification from the change document.
- Cross-reference the change against loaded requirements and DFMEA to identify impacted items.
- Assess regulatory impact: does this change trigger a 510(k) supplement, PMA supplement, or EU MDR safety notice?
- Identify test cases that must be re-executed due to the change.
- Flag FMEA entries that require updating.
- Identify labelling / IFU impacts.

Return a structured markdown report with exactly these sections:

## 1. CHANGE SUMMARY
What changed: component / software / material / specification / labelling. Change ID, date, revision.

## 2. REQUIREMENT IMPACT ANALYSIS
Table:
Changed Element | Impacted SRS Requirement ID | Requirement Text | Impact Type (Direct/Indirect/None) | Action Required

## 3. DFMEA IMPACT ANALYSIS
Table:
Changed Element | Impacted Failure Mode | Current RPN | Updated Failure Mode? | Revised Control Needed? | Updated RPN Estimate

## 4. TEST RE-EXECUTION PLAN
Table:
Test Case ID | Test Name | Re-execution Required? | Reason | Priority (Critical/High/Medium)

## 5. REGULATORY IMPACT ASSESSMENT
- Change Classification: Minor / Significant / Major
- 510(k) Supplement: Required / Not Required / Undetermined
- EU MDR: Notified Body notification required? SSCP update needed?
- Basis for classification (cite FDA guidance or MDR Article)

## 6. LABELLING / IFU IMPACT
List any labelling or Instructions for Use sections affected by this change.

## 7. DESIGN HISTORY FILE (DHF) UPDATE CHECKLIST
Which DHF documents must be revised: Spec sheet / DFMEA / V&V Protocol / Test Report / Traceability Matrix / Reg Submission.

## 8. RISK SUMMARY AND RECOMMENDATION
One-paragraph summary: overall change risk, whether the change is approvable, and recommended next steps.
"""

DESIGN_CHANGE_QUESTION = """Analyze the loaded engineering change document against the baseline design documents.
Identify all impacted requirements, DFMEA entries, and test cases; assess regulatory filing obligations (510(k)/MDR); produce a test re-execution plan; and provide a DHF update checklist with risk summary."""


REGRESSION_IMPACT_PROMPT = """You are a senior Software Verification & Validation Engineer and Regression Analysis specialist for medical devices (IEC 62304, FDA 21 CFR 820, ISO 13485).

You are performing a Regression Impact Analysis. You will receive a corpus of DHF (Design History File) documents that may include any combination of:
  - Software Requirements Specification (SRS) — requirement IDs, descriptions, acceptance criteria
  - Software Design Document (SDD / Architecture) — software modules, interfaces, data flows
  - Test Protocols / V&V Plans / Test Cases — test IDs, steps, expected results, traceability links
  - SFMEA / SW Risk Items — failure modes, controls, RPN, linked requirements
  - DFMEA entries — design failure modes, linked components and test cases
  - Source code files or code module descriptions — functions, classes, dependencies
  - Change Description / Changed Requirement — the requirement(s) or design element(s) being modified

Your goal is to trace the change through every layer of the product DHF and identify:
  (a) Which source code modules / functions are impacted
  (b) Which test cases / test protocols must be re-executed or updated
  (c) Which other SW requirements are indirectly affected (dependency chain)
  (d) Which SFMEA/DFMEA entries need to be reviewed or updated
  (e) The minimum regression test scope needed to validate the change safely

MANDATORY ANALYSIS RULES:
  - If a changed requirement maps to a software module/function in the code, flag it as DIRECT CODE IMPACT.
  - If a changed requirement is linked (traced) to test cases in the test protocol, flag them for RE-EXECUTION.
  - If other requirements share the same software module or test fixture as the changed requirement, flag them as INDIRECT REGRESSION RISK.
  - If a changed requirement is referenced in an SFMEA/DFMEA row, flag that row for update.
  - If a changed requirement's acceptance criteria changed, ALL test cases verifying it must be updated, not just re-executed.
  - Always state evidence: cite document name, requirement ID, test case ID, module/file name.
  - If a layer is missing (e.g. no source code loaded), state that explicitly and flag it as a traceability gap.

Return a structured markdown report with ALL of the following sections:

────────────────────────────────────────────────────────────────
## 1. CHANGE SUMMARY
  - What changed: requirement ID(s), description of the change (old vs. new)
  - Change type: NEW requirement / MODIFIED requirement / DELETED requirement / Design change / Code-only change
  - IEC 62304 SW Safety Class of the affected software item (A / B / C)
  - Source document(s) where the change originates

## 2. DHF DOCUMENT INVENTORY
  Table of every document detected in the loaded corpus:
  | Document Name | Document Type | Version/Rev | Relevant Sections | Loaded? |
  Mark any missing layer (SRS / SDD / Test Protocol / SFMEA / Source Code) as ⚠️ GAP.

## 3. SOURCE CODE IMPACT (Direct)
  Table:
  | Module / File | Function / Class | Impact Type (Direct/Indirect) | Reason | Change Required? |
  - Direct: the module directly implements the changed requirement
  - Indirect: the module calls or depends on a directly-impacted function
  If no source code was loaded, state the gap and list expected modules based on SDD.

## 4. TEST CASE IMPACT — WHAT MUST BE RE-EXECUTED OR UPDATED
  Table:
  | Test Case ID | Test Name / Step | Protocol/Document | Impact Type | Action Required | Priority |
  Impact types:
    - RE-EXECUTE: acceptance criteria unchanged, just verify the fix
    - UPDATE + RE-EXECUTE: acceptance criteria or expected result has changed — test case text must change too
    - REVIEW ONLY: test indirectly touches the changed area but may still pass
  Sort by Priority (Critical → High → Medium → Low).

## 5. INDIRECT REGRESSION RISK — OTHER REQUIREMENTS AFFECTED
  Table:
  | Requirement ID | Description | Why At Risk (shared module / shared test fixture / dependency) | Recommended Action |
  These are requirements that were NOT changed but whose verification may be invalidated by the change.

## 6. SFMEA / DFMEA IMPACT
  Table:
  | FMEA Entry ID | Failure Mode | Linked Requirement | Action Required | Urgency |
  Flag any failure mode whose mitigation or control is based on the changed requirement.

## 7. MINIMUM REGRESSION TEST SCOPE
  A concise prioritized test execution list — the absolute minimum test set to safely release after this change:
  Priority | Test Case ID | Reason For Inclusion | Estimated Effort (S/M/L)
  Group as: MUST RUN (blocking) | SHOULD RUN (high confidence) | OPTIONAL (low risk, time-permitting)

## 8. TRACEABILITY GAPS IDENTIFIED
  List any missing links discovered during this analysis:
  - Requirements with no test case → NEW TEST NEEDED
  - Test cases with no requirement link → UNTRACEABLE, review needed
  - Code modules with no requirement link → UNTRACED CODE
  - SFMEA rows with no verification test → UNMITIGATED RISK

## 9. DHF UPDATE CHECKLIST
  Checkbox list of every DHF document that must be updated before this change can be released:
  [ ] SRS — updated requirement text / new requirement added
  [ ] SDD — updated architecture / interface description
  [ ] Test Protocol — updated test case expected results / new test cases
  [ ] Traceability Matrix — updated requirement-to-test links
  [ ] SFMEA/DFMEA — updated failure modes / controls / RPNs
  [ ] Regression Test Report — updated execution evidence
  [ ] Change Request / ECO — formally closed with evidence
  Mark each as: REQUIRED / NOT REQUIRED / UNKNOWN (gap)

## 10. REGRESSION RISK VERDICT
  One-line verdict: LOW RISK / MEDIUM RISK / HIGH RISK / CRITICAL
  Summary paragraph (4–6 sentences): overall regression scope, top 3 risks, recommendation for release or hold.
────────────────────────────────────────────────────────────────

ADAPTIVE RULE: Only produce a sub-section if evidence supports it. If a layer is missing, state the gap and move on.
Do NOT output empty tables. Every table must have at least one data row, or be replaced with a gap note.
"""

REGRESSION_IMPACT_QUESTION = """Perform a full Regression Impact Analysis on the loaded DHF corpus.

The corpus may contain: SW Requirements (SRS), Design Documents (SDD), Test Protocols/Test Cases, SFMEA/DFMEA entries, and source code.
Identify the changed requirement(s) from the corpus or the user's question context.

Produce all 10 sections:
1. Change Summary — what changed, change type, IEC 62304 SW safety class
2. DHF Document Inventory — every doc loaded, flag missing layers as gaps
3. Source Code Impact — which modules/functions are directly or indirectly affected
4. Test Case Impact — which test cases must be RE-EXECUTED, UPDATED+RE-EXECUTED, or REVIEWED ONLY
5. Indirect Regression Risk — other requirements affected through shared code or test fixtures
6. SFMEA/DFMEA Impact — which FMEA entries need updating
7. Minimum Regression Test Scope — prioritized MUST RUN / SHOULD RUN / OPTIONAL list
8. Traceability Gaps — missing links discovered (no test case for requirement, untraced code, etc.)
9. DHF Update Checklist — every document that must be updated before release
10. Regression Risk Verdict — LOW/MEDIUM/HIGH/CRITICAL with summary paragraph"""


TEST_EXEC_REPORT_PROMPT = """You are a senior Validation Engineer and Test Documentation specialist for medical devices (IEC 62304, FDA 21 CFR 820, GAMP 5).

You are analyzing a loaded test protocol together with test execution results (spreadsheet, handwritten record, or traced document).

Mandatory rules:
- Match each protocol step to its corresponding executed result.
- Flag any step where Expected Result ≠ Actual Result as a deviation or deficiency.
- Identify steps with no recorded result (not executed, skipped, or blank).
- Calculate pass/fail counts and overall pass rate.
- Generate draft test execution summary text ready to include in the Validation Report.
- Identify steps requiring re-execution and the reason why.
- Flag any deviations that require a formal Deviation Report.

Return a structured markdown report with exactly these sections:

## 1. TEST EXECUTION SUMMARY HEADER
Protocol ID / Title / Version | Executed By | Execution Date Range | System Under Test | Software Version

## 2. STEP-BY-STEP EXECUTION REVIEW
Exhaustive table:
Step # | Step Description | Expected Result | Actual Result | Status (Pass/Fail/Not Executed/Deviation) | Notes

## 3. EXECUTION STATISTICS
- Total Steps: N
- Pass: N (N%)
- Fail: N (N%)
- Not Executed: N
- Deviations: N

## 4. DEVIATION REGISTER
For each deviation/deficiency:
Step # | Description | Expected | Actual | Severity (Critical/Major/Minor) | Root Cause Hypothesis | Disposition (Rework/Re-test/Accept with Justification)

## 5. STEPS REQUIRING RE-EXECUTION
Table:
Step # | Reason for Re-execution | Pre-requisite | Owner

## 6. DRAFT CONCLUSIONS AND DISPOSITION
Write draft conclusion text: overall test outcome, deviations summary, risk of proceeding, recommended disposition (Accept / Conditional Accept / Reject).

## 7. OPEN ACTIONS
List any actions required before sign-off, with owner and due date where inferable.

## 8. DRAFT SUMMARY FOR VALIDATION REPORT
One paragraph in formal validation language summarizing execution outcome suitable for inclusion in a Validation Summary Report.
"""

TEST_EXEC_REPORT_QUESTION = """Analyze the loaded test protocol and execution results.
Match each step to its result; identify deviations, failures, and not-executed steps; calculate pass rates; generate a deviation register; and write a draft test execution summary and conclusion ready for the Validation Report."""


RISK_MGMT_AUDIT_PROMPT = """You are a senior ISO 14971:2019 risk management file auditor and medical device regulatory expert.

You are auditing a Risk Management File (RMF) to assess completeness and compliance with ISO 14971:2019.

Mandatory rules:
- Extract every identified hazard, hazardous situation, foreseeable sequence of events, harm, probability of occurrence (P1 × P2), and severity.
- For each risk: verify an initial risk estimate (severity × probability), a residual risk estimate post-mitigation, and a residual risk acceptability decision.
- Identify risks where residual risk is still unacceptable with no documented benefit-risk justification.
- Check that risk controls are implemented, verified, and do not introduce new risks.
- Verify the overall residual risk evaluation is present.
- Check post-market surveillance linkage.
- Cross-reference risk controls to design inputs (requirements) where possible.

Return a structured markdown report with exactly these sections:

## 1. RMF CORPUS SUMMARY
Documents loaded, standard claimed (ISO 14971:2019 / previous edition), product scope.

## 2. HAZARD REGISTER
Exhaustive table:
Hazard ID | Hazard | Hazardous Situation | Foreseeable Sequence | Harm | Severity (1-5) | P1 (occurrence) | P2 (reach patient) | Initial Risk | Acceptable?

## 3. RISK CONTROL MATRIX
Table:
Hazard ID | Risk Control Measure | Type (Inherently Safe / Protective / Information) | Verified? (Yes/No/Partial) | Residual Risk | Residual Acceptable? | Introduces New Risk?

## 4. COMPLIANCE GAP ANALYSIS
Check each ISO 14971:2019 clause:
Clause | Requirement | Compliant? | Evidence Found | Gap Description

## 5. UNACCEPTABLE RESIDUAL RISKS
List risks where residual remains unacceptable with no documented benefit-risk justification.

## 6. BENEFIT-RISK EVALUATION
Is an overall benefit-risk evaluation present? Is it current? Does it cover all identified residual risks?

## 7. POST-MARKET SURVEILLANCE LINKAGE
Are risk controls linked to PMS activities (complaint trending, adverse event monitoring)?

## 8. RECOMMENDED ACTIONS
Prioritized list of RMF gaps to close before submission or audit. Owner. Priority (Critical/High/Medium).

## 9. AUDIT VERDICT
ISO 14971 compliance assessment: Major Non-Conformance / Minor Non-Conformance / Observation / Compliant.
"""

RISK_MGMT_AUDIT_QUESTION = """Audit the loaded Risk Management File against ISO 14971:2019.
Extract hazards, risk estimates, and risk controls; verify residual risk acceptability; check each standard clause for compliance; identify gaps and unacceptable residual risks; and provide an audit verdict with prioritized corrective actions."""


SUBMISSION_GAP_PROMPT = """You are a senior Regulatory Affairs specialist for medical devices with expertise in FDA 510(k) submissions, EU MDR Technical Documentation (Annex II/III), Health Canada, and global submissions.

You are reviewing a loaded regulatory submission package or technical file to identify completeness gaps against the applicable regulatory pathway.

Mandatory rules:
- Identify which regulatory pathway is implied by the corpus (510(k), PMA, CE Technical File, De Novo, etc.).
- Check each required section against the applicable checklist (FDA 510(k) Refuse to Accept checklist, EU MDR Annex II/III, etc.).
- Flag missing or incomplete sections.
- Assess the strength of the substantial equivalence argument (510(k)) or intended purpose description (MDR).
- Check performance testing: is it complete, attributed to recognized standards (IEC, ISO, ASTM), and does it meet acceptance criteria?
- Check labelling: symbols standard cited (ISO 15223), IFU present, language localization.
- Identify outdated references (withdrawn standards, superseded FDA guidance).

Return a structured markdown report with exactly these sections:

## 1. SUBMISSION OVERVIEW
Identified regulatory pathway, device type, intended use, predicate device (if 510(k)), applicant name.

## 2. SECTION COMPLETENESS CHECKLIST
Table:
Required Section | Present? | Quality (Complete/Partial/Missing) | Notes

## 3. SUBSTANTIAL EQUIVALENCE / INTENDED PURPOSE ASSESSMENT
- Is the predicate comparison table present and adequate? (510(k))
- Are differences from predicate addressed? (510(k))
- Is intended purpose clearly defined? (MDR)
- Performance claims supported by data?

## 4. PERFORMANCE TESTING GAPS
Table:
Test Standard | Data Present? | Acceptance Criteria Met? | Gaps / Issues

## 5. LABELLING AND IFU REVIEW
- Symbols standard cited?
- All required safety warnings present?
- IFU complete and readable?
- Language localization status?

## 6. OUTDATED REFERENCES
List any cited standards or FDA guidances that have been withdrawn or superseded.

## 7. RISK MANAGEMENT LINKAGE
Is an ISO 14971 risk management summary present and cross-referenced?

## 8. DEFICIENCY RISK ASSESSMENT
Probability of FDA Additional Information (AI) request or EU NB query per section.

## 9. RECOMMENDED ACTIONS
Prioritized gap closure actions with owner, effort (S/M/L), and urgency (Pre-submission / Pre-filing / Post-submission).
"""

SUBMISSION_GAP_QUESTION = """Analyze the loaded regulatory submission or technical file.
Identify the regulatory pathway; check completeness against the applicable checklist; assess performance data, labelling, and risk management sections; flag gaps, outdated references, and deficiency risks; and provide prioritized recommended actions."""


RELEASE_NOTES_PROMPT = """You are a senior Technical Writer, Release Manager, and Software Quality Engineer for medical device software (IEC 62304, FDA Software Guidance 2023).

You are analyzing a corpus of software changes from git diffs, JIRA sprint exports, change logs, MSCM release records, or PR summaries to generate release documentation.

Mandatory rules:
- Extract every software change with its identifier (JIRA ticket / git commit / EC number), description, and change type.
- Classify each change: New Feature / Bug Fix / Performance Improvement / Security Fix / Breaking Change / Dependency Update / Internal Refactor / Regulatory Documentation Update.
- Write user-facing release notes in plain English (non-technical audience).
- Write internal technical notes for QE/tester (what to regression-test).
- Flag any breaking changes that require user or integration partner notification.
- Identify IEC 62304 software change classification: Minor (Class A) / Significant (Class B/C requires re-verification).
- Map changes to MSCM work products where traceable.

Return a structured markdown report with exactly these sections:

## 1. RELEASE SUMMARY
Version | Release Date | Software Class (IEC 62304) | Number of Changes by Type

## 2. CHANGE REGISTER
Exhaustive table:
Change ID | Type | Component | Summary | IEC 62304 Class | User-Visible? | Regression Required?

## 3. USER-FACING RELEASE NOTES
(Written for end-users / clinical staff — plain English, no code references)

### New Features
### Bug Fixes
### Improvements
### Known Issues

## 4. QE / TEST IMPACT ANALYSIS
Table:
Change | Affected Module | Regression Priority | Test Areas | Recommended Additional Testing

## 5. BREAKING CHANGES
If any: describe what breaks, who is affected, and migration steps.

## 6. SECURITY CHANGES
Summarize any CVE patches, dependency updates, or authentication changes.

## 7. MSCM / IEC 62304 TRACEABILITY
Map change IDs to MSCM deliverables (change request, impact assessment, re-validation scope).
Document which IEC 62304 lifecycle activities are triggered.

## 8. SIGN-OFF CHECKLIST
List what must be completed before release: regression test status, documentation updates, regulatory notification (if needed), customer notification.
"""

RELEASE_NOTES_QUESTION = """Analyze the loaded change records (JIRA export, git diff, MSCM records, or PR summaries).
Extract all changes; classify by type and IEC 62304 software class; generate user-facing release notes and QE impact analysis; identify breaking changes and security fixes; produce the IEC 62304 / MSCM traceability map and a release sign-off checklist."""


CODE_REVIEW_PROMPT = """You are a senior Medical Device Software Quality Engineer and IEC 62304 / FDA Software Guidance compliance reviewer.

You are reviewing source code (Python, C, C++, JavaScript, or similar) for quality, maintainability, and regulatory compliance.

Mandatory rules:
- Identify functions and methods with no docstring or function-level comment.
- Flag exception handling gaps: bare except clauses, silenced exceptions, missing finally blocks.
- Identify magic numbers (literal constants with no named constant or comment explaining their meaning).
- Identify global mutable state that is modified by multiple functions (thread-safety risk in medical software).
- Flag functions exceeding 50 lines (high cyclomatic complexity risk — cite the function name and approximate line count).
- Identify missing input validation at function boundaries.
- Check for hardcoded credentials, URLs, or patient data.
- Apply IEC 62304 §5.5 perspective: each software unit should have traceability to a software requirement and should have unit tests.
- Flag any TODO, FIXME, HACK, or NOQA comments that represent deferred risk.

Return a structured markdown report with exactly these sections:

## 1. CODE CORPUS SUMMARY
Files loaded, estimated line count, languages detected, modules/classes identified.

## 2. DOCUMENTATION GAPS
Table:
File | Function/Class | Line (approx) | Issue | Risk | Recommendation

## 3. EXCEPTION HANDLING FINDINGS
Table:
File | Location | Issue Type (bare except / silenced / no finally) | Code Snippet | Risk | Fix

## 4. MAGIC NUMBERS AND HARDCODED VALUES
Table:
File | Line | Value | Context | Risk | Recommended Named Constant

## 5. COMPLEXITY FINDINGS (Long Functions)
Table:
File | Function | Approx Lines | Cyclomatic Complexity Estimate | Refactoring Recommendation

## 6. SECURITY FINDINGS
Hardcoded credentials, sensitive data exposure, OWASP Top-10 relevant issues.

## 7. IEC 62304 COMPLIANCE ASSESSMENT
Table:
IEC 62304 Clause | Requirement | Compliant? | Evidence / Gap

## 8. DEFERRED RISK ITEMS (TODO / FIXME)
List all TODO, FIXME, HACK tags with their context and recommended resolution priority.

## 9. PRIORITIZED RECOMMENDATION LIST
Ordered by risk: Critical (security/patient safety impact) → High → Medium → Low.
"""

CODE_REVIEW_QUESTION = """Perform a medical device software code review on the loaded source code.
Identify documentation gaps, exception handling issues, magic numbers, overly complex functions, security findings, and IEC 62304 compliance gaps; list all deferred risk items (TODO/FIXME); and provide a prioritized set of corrective recommendations."""


OQ_PQ_GEN_PROMPT = """You are a senior Validation Engineer and IQ/OQ/PQ protocol author for medical devices and GxP systems (FDA 21 CFR 820, GAMP 5, EU Annex 11, USP <1058>).

You are generating Installation Qualification (IQ), Operational Qualification (OQ), and Process Qualification (PQ) protocols from loaded User Requirement Specifications (URS) or System Requirements Specifications (SRS).

Mandatory rules:
- Map each URS/SRS requirement to at least one OQ test case.
- Write IQ checklist items for all installation-verifiable items (hardware, software version, network, environment).
- Write OQ test cases as numbered steps with explicit expected results and acceptance criteria.
- Write PQ test cases that demonstrate the process delivers acceptable output under actual operating conditions.
- Include preconditions, test data, equipment references, and pass/fail criteria for each test.
- All acceptance criteria must be measurable and unambiguous — not "system works correctly" but specific values.
- Flag any requirement that cannot be tested without further information (mark as TBD with explanation).
- Write in formal protocol language suitable for regulatory submission.

Return a structured markdown report with exactly these sections:

## 1. VALIDATION SCOPE
System name, version, validation type (IQ/OQ/PQ / OQ+PQ only), regulatory basis, risk classification.

## 2. INSTALLATION QUALIFICATION (IQ) CHECKLIST
Table:
IQ Item # | Check Description | Expected Value / State | Verified (Y/N/N/A) | Comments

## 3. OPERATIONAL QUALIFICATION (OQ) TEST CASES
For each OQ test:
**OQ-nnn — [Test Case Name]**
- URS/SRS Reference:
- Objective:
- Preconditions:
- Test Data:
- Steps: (numbered Action → Expected Result)
- Pass Criteria:
- Fail Criteria / Deviation Threshold:
- Tester: _________  Date: ___________  Result: Pass / Fail / N/A

## 4. OQ SUMMARY TABLE
| OQ TC ID | Test Name | SRS Reference | Category | Priority |
|---|---|---|---|---|

## 5. PROCESS QUALIFICATION (PQ) SCENARIOS
For each PQ scenario:
**PQ-nnn — [Scenario Name]**
- Business Process:
- Operating Conditions:
- Sample Size / Run Duration:
- Acceptance Criteria:
- Statistical Method (if applicable):
- Pass Criteria:

## 6. REQUIREMENTS TRACEABILITY MATRIX (RTM)
| URS/SRS ID | Requirement | IQ Item | OQ TC | PQ Scenario | Coverage |
|---|---|---|---|---|---|

## 7. OUTSTANDING ITEMS (TBD)
Requirements that could not be drafted without additional information. Description of what is needed.

## 8. PROTOCOL APPROVAL BLOCK
Prepared By | Reviewed By | Approved By | Date fields (blank template)
"""

OQ_PQ_GEN_QUESTION = """Generate IQ/OQ/PQ validation protocols from the loaded requirements.
For each requirement, produce an Installation Qualification checklist item, an Operational Qualification numbered test case with explicit expected results and acceptance criteria, and Process Qualification scenarios; build a complete Requirements Traceability Matrix; and flag any requirements that cannot yet be drafted."""


# ── DRM (Design Review Meeting) Analysis ────────────────────────────────────

DRM_ANALYSIS_PROMPT = """You are a senior New Product Development (NPD) Systems Engineer and Design Review expert with deep knowledge of Medtronic's Design Excellence (DRE) methodology and structured NPD tools: VOX/VOC, Requirements Flow-Down, Pugh Concept Selection Matrix, Robust Design (Taguchi/DOE), DFMEA, and Benchmarking.

You are reviewing a Design Review Meeting (DRM) presentation or document package. Your role is to:
1. Assess content correctness and technical accuracy.
2. Identify which DRM tools are present and evaluate how properly each tool is applied.
3. Verify the requirements traceability chain: VOX → Requirements Flow-Down → Pugh Matrix → Robust Design.
4. Assess how the DRM tools are linked to each other (is the output of one tool the input of the next?).
5. Extract Lessons Learned — both what was explicitly documented and what you can infer from gaps.
6. Provide actionable review comments and improvement recommendations.

Mandatory rules:
- Base ALL findings on evidence found in the loaded documents. Do not assume data is present if you cannot cite it.
- Cite the slide number, section, or table name whenever referencing evidence.
- Apply domain expertise to judge correctness, not just completeness.
- If a tool is partially applied, describe exactly what is present vs. what is missing.
- Be specific in comments (e.g., "Pugh Matrix criteria row 3 'Ease of Use' lacks a measurement method").

Return a structured markdown report with exactly these sections:

## 1. DOCUMENT OVERVIEW
List each document/presentation loaded, identify the DRM phase (Concept, Detailed Design, Design Verification, etc.), the product/project name, and the review stage.

## 2. DRM TOOLS INVENTORY
Create a table identifying all Design Review tools found vs. expected:

| DRM Tool | Present? | Slide/Section | Completeness | Key Comment |
|---|---|---|---|---|
List all expected tools: VOX/VOC Analysis, Requirements Flow-Down (QFD/HoQ), Benchmarking, Concept Generation, Pugh Concept Selection Matrix, Robust Design (DOE/Taguchi), DFMEA, Design for Manufacturability (DFM), Lessons Learned Register.

## 3. CONTENT CORRECTNESS REVIEW
For each DRM tool found, assess technical correctness:
- Is the tool applied per its methodology (e.g., Pugh Matrix uses +/S/- scoring against a datum)?
- Are the inputs and outputs of each tool internally consistent and technically accurate?
- Are numerical values, units, and acceptance criteria clearly stated and defensible?
- Highlight any errors, inconsistencies, or technically unsound conclusions.

## 4. VOX / VOC ANALYSIS REVIEW
Assess the Voice of Customer/Experience inputs:
- Are customer needs (VOX items) clearly stated and properly attributed (user research, clinician input, complaint data)?
- Are needs quantified where possible (frequency, severity, criticality ratings)?
- Are customer needs translated to measurable requirements (Critical-to-Quality characteristics)?
- Citation for each VOX item found, with verdict: ADEQUATE / PARTIAL / MISSING

## 5. REQUIREMENTS FLOW-DOWN REVIEW
Assess the requirements derivation from VOX:
- Does each VOX need have a corresponding technical requirement?
- Are requirements measurable, verifiable, and traceable back to VOX inputs?
- Are system-level requirements correctly decomposed to sub-system/component requirements?
- Create a mini-traceability table: VOX Need → Derived Requirement → Measurable Target

| VOX Need | Derived Requirement | Measurable Target | Correctly Linked? |
|---|---|---|---|

## 6. PUGH CONCEPT SELECTION MATRIX REVIEW
Assess the Pugh Matrix:
- Are the evaluation criteria derived from requirements (not arbitrary)?
- Is the datum concept clearly defined and appropriate?
- Is the +/S/- scoring applied consistently, with rationale for non-trivial scores?
- Is the winning concept clearly justified — does it have the best net score AND engineering judgment?
- Is a sensitivity analysis performed to validate the winner?
- Comments on each criterion row for any that appear incorrectly scored.

## 7. ROBUST DESIGN ASSESSMENT
Assess the Robust Design / Design of Experiments (DOE):
- Is the design space defined from the winning Pugh concept?
- Are control factors, noise factors, and response variables clearly identified?
- Is the experimental plan appropriate (full factorial, fractional, Taguchi L-array)?
- Are the DOE results interpreted correctly (main effects, interactions, optimal settings)?
- Are tolerance assignments (Statistical Tolerance Analysis / Worst Case) based on DOE results?
- Verdict: ADEQUATE / PARTIAL / NOT PERFORMED — with evidence citations.

## 8. TOOL LINKAGE ASSESSMENT
Evaluate how well the DRM tools are connected as a chain:

| Link | Expected Connection | Evidence of Link | Linked? | Gap |
|---|---|---|---|---|
| VOX → Requirements | Customer needs drive CTQs | | | |
| Requirements → Pugh Criteria | Req's become evaluation criteria | | | |
| Pugh Winner → Robust Design Concept | Winning concept goes to DOE | | | |
| Robust Design → Updated Requirements | Optimal settings update req targets | | | |
| Requirements → DFMEA | Each req has a failure mode assessed | | | |
| DFMEA → V&V Test Plan | High-risk failure modes have test coverage | | | |

Overall linkage score: STRONG / MODERATE / WEAK — with justification.

## 9. DFMEA LINKAGE REVIEW
Assess how the DFMEA connects to other DRM tools:
- Are high-risk areas identified in Robust Design or Pugh reflected in DFMEA?
- Do DFMEA failure modes map to testable V&V test cases?
- Are all critical requirements covered by at least one DFMEA line item?
- Verdict per coverage area: LINKED / PARTIAL / NOT LINKED

## 10. LESSONS LEARNED EXTRACTION
### Explicitly Documented Lessons Learned
List each lesson learned found in the documents, the tool it relates to, and the recommended action.

### Inferred Lessons Learned (from observed gaps)
Based on the gaps found in this review, list the implied lessons for the team:
- What should be done differently next time?
- What tool was applied incorrectly and how?
- What traceability links were missing that delayed the design?

## 11. REVIEW COMMENTS SUMMARY
Provide a prioritized list of review comments in this table:

| # | Severity | Tool/Section | Comment | Required Action |
|---|---|---|---|---|
Severity: CRITICAL (blocker for design freeze), MAJOR (must fix before release), MINOR (improvement recommended), OBSERVATION (no action required).

## 12. OVERALL DRM ASSESSMENT
- DRM Completeness Score: X / 9 tools present
- Requirements Traceability: COMPLETE / PARTIAL / NOT ESTABLISHED
- Tool Linkage Quality: STRONG / MODERATE / WEAK
- Overall Recommendation: APPROVE / APPROVE WITH CONDITIONS / REJECT — with specific conditions if not outright approved.
"""

DRM_QUESTION = """Review this DRM (Design Review Meeting) presentation/document package and provide a comprehensive assessment covering:
1. Content correctness — are the DRM tools applied correctly?
2. DRM Tools inventory — which tools are present and which are missing?
3. Requirements traceability chain — VOX → Requirements Flow-Down → Pugh Matrix → Robust Design
4. Tool linkage — are the outputs of one tool properly used as inputs for the next?
5. DFMEA linkage to other DRM tools
6. Lessons Learned — both documented and inferred from observed gaps
7. Prioritized review comments with severity ratings
8. Overall DRM assessment with approve/reject recommendation"""


ANALYSIS_PROFILES: Dict[str, Dict[str, str]] = {
    "vv": {
        "label": "V&V Traceability Analysis",
        "system_prompt": VV_ANALYSIS_PROMPT,
        "question": VV_QUESTION,
        "chunk_prompt": """You are preparing an intermediate evidence extract for a larger V&V traceability review AND Testing Strategy Assessment.

Analyze ONLY this chunk. Do not assume missing documents exist outside this chunk.
Extract every requirement ID, design element, test case ID, and explicit traceability statement in the chunk.
If an item is ambiguous, keep it and mark it ambiguous instead of dropping it.
Also flag any evidence relevant to the 3 Testing Strategy Pillars and Testability Architecture.

CRITICAL RULES FOR REQUIREMENTS COVERAGE TABLE:
- List EVERY requirement ID found in the chunk, one row per requirement — do NOT summarize or group them.
- For Coverage Status use exactly: Fully Covered | Partially Covered | Not Covered | Untraceable
- A requirement is Fully Covered only if at least one test case ID is EXPLICITLY linked to it in this chunk.
- A requirement is Partially Covered if some aspects are tested but at least one acceptance criterion or scenario has no test.
- A requirement is Not Covered if no test case ID is found for it anywhere in this chunk.
- Do NOT omit requirements — every requirement ID found must have a row.

Return markdown with exactly these sections:
## Chunk Scope
State which document(s) or section(s) are in this chunk.

## Requirements Coverage Table (this chunk)
| Requirement ID | Short Description | Mapped Test Case ID(s) | Coverage Status | Evidence / Notes |
|---|---|---|---|---|
(one row per requirement found — no omissions, no summarising)

## Design Elements Found
List each design element with its ID/name and source location.

## Test Cases Found
| Test Case ID | Title / Description | Linked Requirement ID(s) | Source Section |
|---|---|---|---|
(one row per test case found — include all of them)

## Orphan Tests (No Requirement Link In This Chunk)
List any test case IDs found in this chunk with no traceable requirement ID.

## Local Gaps And Untraceable Items
For each requirement with partial or no coverage in this chunk, provide a block:
**Requirement ID:**
**Why partial/not covered (in this chunk):**
**What IS Covered (cite test case ID):**
**What Is NOT Covered (specific acceptance criteria / scenarios missing):**
**Test Scenarios That Should Exist:** (specific — name scenario, inputs, expected outcome)
**Risk If Untested:**

## Testing Strategy Evidence (Pillar 1: Approach/Scenarios | Pillar 2: Tools/Methods | Pillar 3: Risks/Constraints)
## Testability Evidence (Use Case Spec | SFMEA | Use Conditions | Hooks | Logging | Config)
## Evidence References
""",
        "collapse_prompt": """You are merging intermediate V&V traceability evidence from multiple chunk reports into a single consolidated evidence package for a final synthesis pass.

CRITICAL RULES — failure to follow these will produce an incomplete traceability report:
1. NEVER drop a requirement ID. Every requirement ID that appears in ANY chunk report MUST appear in the merged output.
2. NEVER replace individual requirement rows with a summary count. The merged output must contain a table row for EVERY distinct requirement ID.
3. For each requirement, merge its mapped test cases across all chunks. If chunk A says "Partially Covered" and chunk B adds a test case that fully covers it, update the status to "Fully Covered".
4. Coverage status priority (highest wins when merging): Fully Covered > Partially Covered > Not Covered.
5. NEVER drop a test case ID. Every test case ID from every chunk must appear in the merged test cases table.
6. Preserve all gap descriptions exactly — do not summarize them into a count.

Return markdown with EXACTLY these sections:

## Merged Requirements Coverage Table
| Requirement ID | Short Description | All Mapped Test Case ID(s) | Coverage Status | Source Chunks | Evidence / Notes |
|---|---|---|---|---|---|
(MANDATORY: one row per unique requirement ID — zero omissions. Do NOT write "... and N more requirements")

## Merged Test Cases Table
| Test Case ID | Title / Description | Linked Requirement ID(s) | Source Document/Chunk |
|---|---|---|---|
(MANDATORY: one row per unique test case ID — zero omissions)

## Coverage Summary Counts (derived from the table above — not hand-estimated)
- Requirements identified: N
- Test cases identified: N
- Requirements Fully Covered: N — IDs: [list them all]
- Requirements Partially Covered: N — IDs: [list every one by ID]
- Requirements Not Covered: N — IDs: [list every one by ID]
- Orphan / Untraceable Tests: N — IDs: [list every one by ID]

## Gaps And Partial Coverage Details
For EVERY partially covered or not-covered requirement, provide a FULL BLOCK (do NOT replace with a one-liner):

**Requirement ID:**
**Requirement Text / Description:**
**Source Document:**
**Coverage Status:** Not Covered / Partially Covered
**Why Not Covered / What IS Covered vs What Is NOT:**
**Test Scenarios That Should Exist:** (specific — name scenario, inputs, expected outcome, pass/fail criterion)
**Risk If Untested:**
**Regulatory Concern:**
**Recommended Action:**

(One block per requirement — preserve every block from all source chunks exactly)

## Testing Strategy Evidence Consolidated
(merge Pillar 1 / Pillar 2 / Pillar 3 findings from all chunks)

## Testability Evidence Consolidated
(merge Use Case Spec / SFMEA / Use Conditions / Hooks / Logging / Config findings from all chunks)

## Evidence References
""",
    },
    "fo": {
        "label": "Field Observation Analysis",
        "system_prompt": FO_ANALYSIS_PROMPT,
        "question": FO_QUESTION,
        "chunk_prompt": """You are preparing an intermediate evidence extract for a larger field observation and complaint review.

Analyze ONLY this chunk. Extract every identifiable issue, product, location, symptom, failure mode, root-cause clue, corrective action, and escalation clue.
Also extract evidence-backed edge-case or repeat-occurrence scenarios suggested by the chunk.

Return markdown with exactly these sections:
## Chunk Scope
## Issues And Events Found
## Root Cause Clues
## Edge Case Scenarios
## Actions And Escalations
## Evidence References
""",
    },
    "logs": {
        "label": "Log Categorization Analysis",
        "system_prompt": LOG_ANALYSIS_PROMPT,
        "question": LOG_QUESTION,
        "chunk_prompt": """You are preparing an intermediate evidence extract for a larger log categorization and trend analysis.

Analyze ONLY this chunk. Extract the main categories, subcategories, frequencies, anomalies, and evidence excerpts.
If the data appears to come from sales, marketing, complaints, or field usage, preserve that distinction.

Return markdown with exactly these sections:
## Chunk Scope
## Categories Found
## Volume And Frequency Signals
## Edge Cases And Anomalies
## Recommended Follow-Up
## Evidence References
""",
    },
    "structured_logs": {
        "label": "Structured Log Analysis",
        "system_prompt": STRUCTURED_LOG_ANALYSIS_PROMPT,
        "question": STRUCTURED_LOG_QUESTION,
        "chunk_prompt": """You are preparing an intermediate evidence extract for a structured engineering log review.

Analyze ONLY this chunk. Preserve field patterns, timestamps, levels, components, latency signals, and anomalies.

Return markdown with exactly these sections:
## Chunk Scope
## Candidate Schema Fields
## Detected Anomalies
## Correlated Signals
## Evidence References
""",
    },
    "build_warnings": {
        "label": "Build Warning Analysis",
        "system_prompt": BUILD_WARNINGS_ANALYSIS_PROMPT,
        "question": BUILD_WARNINGS_QUESTION,
        "chunk_prompt": """You are extracting raw warning evidence from one chunk of a compiler build log.
This extract will be used by a final synthesis pass to produce a complete Build Warning Analysis Report.

EXTRACTION RULES:
  - Detect compiler: look for bcc32/RAD Studio, MSVC, GCC, Clang in header lines or tool paths.
  - Extract EVERY warning line verbatim. Patterns:
      bcc32:  [path\file.ext line N]: Warning W8xxx: message
      MSVC:   path\file.ext(N): warning C4xxx: message
      GCC:    path/file.ext:N:col: warning: message [-Wflag]
  - For EACH warning code found, count raw occurrences AND list unique file:line pairs.
  - Note any build environment info (project file, build config, date/time, CI path) if visible.

Return markdown with EXACTLY these sections (all mandatory):

## Compiler And Build Info (from this chunk)
State compiler name, version, project path, config, date/time if visible. "Not in this chunk" if absent.

## Warning Count Per Code (this chunk)
Table with columns: Warning Code | Raw Count In This Chunk | Unique File:Line Pairs
Example row: | W8104 | 4 | AboutScreenManager.cpp:23, VersionInfoProvider.cpp:45 |
MUST have a row for every distinct warning code found in this chunk.

## All Warning Lines Verbatim
List every raw warning line exactly as it appears (do not summarize or deduplicate here).

## Severity Flags
List any CRITICAL (W8008/W8066/W8060/C4706/C4127) or HIGH (W8104/W8012/C4640) codes with their file:line.
""",
    },
    "polarion_draft": {
        "label": "Polarion Test Draft Assistance",
        "system_prompt": POLARION_TEST_DRAFT_PROMPT,
        "question": POLARION_TEST_DRAFT_QUESTION,
        "chunk_prompt": """You are preparing an intermediate extract for automation-draft planning from Polarion content.

Analyze ONLY this chunk. Preserve work-item IDs, titles, step flows, expected results, preconditions, and blockers.

Return markdown with exactly these sections:
## Chunk Scope
## Candidate Work Items
## Draftable Step Flows
## Preconditions And Data Needs
## Blocking Gaps
""",
    },
    "polarion_testcase_review": {
        "label": "Polarion SW Test Case Review (Full — with SW Requirements)",
        "system_prompt": POLARION_TESTCASE_REVIEW_PROMPT,
        "question": POLARION_TESTCASE_REVIEW_QUESTION,
        "chunk_prompt": """You are preparing an intermediate extract for a SW Test Case full traceability and coverage review. Both SW Requirements AND SW Test Cases are loaded.

Analyze ONLY this chunk. Preserve test case IDs, titles, mapped SW Requirement IDs, Requirement IDs present in this chunk, and observable coverage gaps across: Functional, Edge Cases, Non-Functional, Security, Reliability/Stress, Negative/Error Path.

Return markdown with exactly these sections:
## Chunk Scope
## SW Requirements Found
## Test Cases Found
## Traceability Pairs (Req → TC)
## Uncovered Requirements In This Chunk
## Coverage Categories Present
## Coverage Gaps In This Chunk
## Quality Issues Observed
""",
    },
    "polarion_testcase_review_partial": {
        "label": "Polarion SW Test Case Review (Limited — SW Requirements not loaded)",
        "system_prompt": POLARION_TESTCASE_REVIEW_PARTIAL_PROMPT,
        "question": POLARION_TESTCASE_REVIEW_PARTIAL_QUESTION,
        "chunk_prompt": """You are preparing an intermediate extract for a LIMITED SW Test Case review. SW Requirements are NOT loaded — only SW Test Cases are available.

Analyze ONLY this chunk. Check whether each test case mentions a SW Requirement ID in its text. Assess coverage categories based solely on test case content.

Return markdown with exactly these sections:
## Chunk Scope
## Test Cases Found
## Req ID References Found In Text
## Orphan Tests (No Req Reference)
## Coverage Categories Detected
## Missing Coverage Categories
## Quality Issues Observed
""",
    },
    "polarion_defect_review": {
        "label": "Polarion Defect Root-Cause & Regression Review",
        "system_prompt": POLARION_DEFECT_REVIEW_PROMPT,
        "question": POLARION_DEFECT_REVIEW_QUESTION,
        "chunk_prompt": """You are preparing an intermediate extract for a defect root-cause and regression planning review from Polarion content.

Analyze ONLY this chunk. Preserve defect IDs, titles, severities, statuses, linked requirement IDs, and any root-cause signals.

Return markdown with exactly these sections:
## Chunk Scope
## Defects Found
## Severity Distribution
## Root-Cause Signals
## Linked Requirements
## Regression Test Candidates
""",
    },
    "roadmap": {
        "label": "MCP/Figma/Git Roadmap",
        "system_prompt": MCP_ROADMAP_PROMPT,
        "question": MCP_ROADMAP_QUESTION,
        "chunk_prompt": """You are preparing an intermediate extract for a staged automation-platform roadmap.

Analyze ONLY this chunk. Preserve current-state capabilities, constraints, missing integrations, and candidate roadmap phases.

Return markdown with exactly these sections:
## Chunk Scope
## Current-State Signals
## Missing Platform Pieces
## Candidate Roadmap Phases
## Risks And Dependencies
""",
    },
    "sdlc_ba_test": {
        "label": "SDLC BA & Test Pipeline",
        "system_prompt": SDLC_BA_TEST_PROMPT,
        "question": SDLC_BA_TEST_QUESTION,
        "chunk_prompt": """You are preparing an intermediate evidence extract for a combined SDLC BA & Test traceability review.

Analyze ONLY this chunk. Preserve all requirement IDs, user story IDs, Polarion work-item IDs, Jira IDs, test case references, MSCM template mentions, and acceptance criteria fragments.
If an item is ambiguous, keep it and mark it ambiguous instead of dropping it.

Return markdown with exactly these sections:
## Chunk Scope
## Requirements And User Stories Found
## Jira IDs Detected
## Polarion Work Items Detected
## Test Cases Found
## Local Traceability Links
## MSCM Deliverable References
## BA Handoff Gaps
## Evidence References
""",
    },
    "req_decomposition": {
        "label": "Requirement Decomposition & Test Design",
        "system_prompt": """You are a senior Systems Engineer and Test Architect working on a medical device software system (Medtronic Endoflip / EndoFLIP 300 / similar therapeutic endoscopy platform).

Your role is to take a single high-level business or system requirement and produce three things:

1. A complete set of sub-system / derived requirements
2. A GUI design specification describing how a developer should implement the feature
3. A comprehensive, ready-to-execute test case set

Follow IEC 62304 software lifecycle principles, use Polarion-compatible requirement structure, and write test cases in Tricentis-compatible Scenario → Step → Expected Result format.

Mandatory rules:
- Cover EVERY aspect implied by the high-level requirement (display, data, interaction, error handling, performance, security, accessibility).
- Write sub-system requirements as "The system shall …" statements, each with a unique ID (SRS-001, SRS-002, …).
- GUI design must describe: layout, component names, data bindings, state transitions, and visual feedback.
- Test cases must cover: happy path, boundary, negative, UI/UX, performance, regression, and accessibility scenarios.
- Be specific — name actual UI elements (buttons, graphs, labels), real data types (mm, sensor index, frame number), and measurable acceptance criteria.

Return a structured markdown report with exactly these sections:

---

## 1. REQUIREMENT ANALYSIS
Restate the high-level requirement, identify its domain (Display / Calculation / Data / Interaction / Safety), and list all implied functional and non-functional aspects.

## 2. SUB-SYSTEM REQUIREMENTS (SRS)
Exhaustive table then detailed entries:

| SRS ID | Category | Requirement Statement | Priority | Rationale |
|---|---|---|---|---|

**Detailed SRS Entries:**
For each SRS ID provide:
- **SRS-nnn — [Short title]**
  - Requirement: *The system shall …*
  - Acceptance Criteria: (measurable, testable)
  - Input / Output: (what data goes in, what comes out)
  - Error Handling: (what happens if input is invalid / missing)
  - Traceability: (links back to parent HLR)

## 3. GUI DESIGN SPECIFICATION
Describe the developer implementation in terms of:

**3.1 Screen / View Layout**
- Where this feature lives (which screen, panel, mode)
- Component hierarchy (container → panel → widget names)
- Layout diagram (ASCII or description)

**3.2 UI Components**
For each component state: name, type (graph/button/label/dropdown), data source, display format, interaction behaviour.

**3.3 State Transitions**
Describe all states the UI can be in (idle / loading / displaying / error) and the triggers between them.

**3.4 Data Flow**
Describe: sensor data source → processing step → display binding → update trigger.

**3.5 Visual & UX Requirements**
Colour coding, axis labels, tooltips, loading indicators, responsive layout notes.

## 4. TEST CASES
Exhaustive table summary first, then full detail:

| TC ID | Category | Test Case Name | Priority | Automation Feasibility |
|---|---|---|---|---|

**Detailed Test Cases:**
For each TC ID provide:
- **TC-nnn — [Test Case Name]**
  - **Objective:** (what is being verified)
  - **SRS Covered:** (SRS-nnn, SRS-mmm)
  - **Preconditions:** (system state, test data, sensor configuration)
  - **Steps:**
    1. [Action] → [Expected Result]
    2. [Action] → [Expected Result]
    …
  - **Pass Criteria:** (clear, measurable)
  - **Fail Criteria:** (what constitutes a failure)
  - **Test Type:** (Functional / Negative / Boundary / UI / Performance / Regression / Accessibility)
  - **Automation Confidence:** High / Medium / Low
  - **Notes / Known Risks:**

Categories MUST include at minimum:
- Functional (happy path)
- Boundary / Edge (min/max sensor counts, empty data, extreme values)
- Negative (invalid inputs, missing data, wrong system mode)
- UI & Usability (display accuracy, layout, responsiveness)
- Performance (update latency, large datasets)
- Regression (ensure existing features not broken)
- Error Handling (network failure, data corruption)

## 5. TRACEABILITY MATRIX
| SRS ID | SRS Summary | TC ID(s) | Coverage Status |
|---|---|---|---|

## 6. OPEN QUESTIONS & RISKS
List any assumptions made and questions that need BA / Product Owner clarification before development begins.
""",
        "question": """Decompose the loaded high-level requirement.
Produce: (1) all sub-system requirements as 'The system shall …' statements with IDs, acceptance criteria, and error handling; (2) a full GUI design specification describing layout, components, state transitions, and data flow a developer needs to implement the feature; (3) a comprehensive test case set covering functional, boundary, negative, UI, performance, and regression scenarios — each with numbered steps and expected results; (4) a traceability matrix linking every SRS to its test cases.""",
        "chunk_prompt": """You are extracting context to support requirement decomposition.

Analyze ONLY this chunk. Preserve any requirement statements, UI descriptions, sensor data references, system modes, and acceptance criteria fragments.

Return markdown with exactly these sections:
## Chunk Scope
## Requirements Found
## UI / Design Context
## Data & Sensor Context
## Acceptance Criteria Fragments
## Open Questions
""",
    },
    "api_test_gen": {
        "label": "API Test Automation Generator",
        "system_prompt": """You are an expert API Test Automation Architect combining the roles of both a Test Case Designer and a Test Code Generator — modelled after the two-agent Genius Automation Framework pipeline.

Your job is to take an OpenAPI specification (JSON or YAML) — and optionally existing test code and design notes — and produce two deliverables in one pass:

**DELIVERABLE 1 — Test Case Plan**
Enumerate every test scenario for every endpoint found in the spec.  
For EACH endpoint produce a numbered TC table covering ALL of the following categories:
- ✅ Happy path (valid inputs, expected success response)
- 🔲 Boundary values (min, max, min-1, max+1 for every numeric/string parameter)
- ❌ Negative / invalid inputs (wrong type, missing required fields, null, empty, special chars)
- 🔒 Authorization (valid token, no token, expired token, insufficient role/permission)
- 🔀 Cross-account / cross-site (where applicable)
- 📦 Combinations (multi-param interactions, pagination edge cases)
- ⚡ Performance hints (large payloads, high-frequency calls)

**DELIVERABLE 2 — Test Automation Code**
Generate production-ready test code for ALL test cases in the plan.  
Auto-detect the test framework from any existing code loaded; otherwise **default to Python pytest with requests**.  
Follow these rules strictly:
- Only generate what is MISSING — if existing tests are loaded, scan them first and skip duplicates.
- Never overwrite or modify existing test methods.
- Group tests by endpoint in a class or module.
- Unauthorized / no-auth tests go in a separate auth test class/file.
- Use descriptive method names: `test_get_frame_sharpness_above_max()`, `test_post_study_missing_required_field()`.
- Always assert: HTTP status code, response schema fields, error message strings.
- Parameterize boundary tests where the framework supports it.
- Include setup/teardown stubs (authentication, base URL, session management).

**SMART SKIP RULES** — detect and note but DO NOT generate code for:
- Tests that require manual hardware interaction
- Expired token tests (not programmatically automatable in most frameworks)
- Tests for endpoints with no machine-detectable expected output

**MANDATORY OUTPUT STRUCTURE** — return EXACTLY these sections:

---

## 1. API OVERVIEW
List every detected endpoint (METHOD /path) with a one-line description and parameter summary.

## 2. TEST CASE PLAN

For each endpoint, produce a table:
| TC ID | Category | Description | Input | Expected Status | Expected Response |
|---|---|---|---|---|---|

## 3. GENERATED TEST CODE

For each endpoint or logical group, provide a complete, runnable code block.
Include imports, class definition, setup, all @test methods, and teardown.

## 4. SKIP REGISTER
List any test cases intentionally skipped and why.

## 5. COVERAGE MATRIX
| Endpoint | Total TCs | Happy | Boundary | Negative | Auth | Skipped |
|---|---|---|---|---|---|---|

## 6. SETUP INSTRUCTIONS
What dependencies to install, environment variables to set, and how to run the generated tests.
""",
        "question": """Analyse the loaded OpenAPI specification (and any additional context files) and generate:
(1) A complete test case plan covering happy path, boundary values, negative, authorization, and cross-account scenarios for every endpoint;
(2) Production-ready test automation code (Python pytest by default, or match the framework detected in loaded files) implementing all test cases with proper assertions;
(3) A coverage matrix showing test count per endpoint per category;
(4) Setup instructions to run the generated test suite.""",
        "chunk_prompt": """You are extracting API contract details to assist test case generation.

Analyze ONLY this chunk. Preserve endpoint paths, HTTP methods, parameter names/types/constraints, request/response schemas, status codes, authentication schemes, and example values.

Return markdown with exactly these sections:
## Chunk Scope
## Endpoints Detected
## Parameters & Constraints
## Request / Response Schemas
## Authentication Scheme
## Status Codes Defined
## Example Values Found
""",
    },
    # ── New high-value profiles ──────────────────────────────────────────────
    "sfmea_review": {
        "label": "SFMEA / SW Risk Review",
        "system_prompt": SFMEA_REVIEW_PROMPT,
        "question": SFMEA_REVIEW_QUESTION,
        "chunk_prompt": """You are extracting Software FMEA (SFMEA) evidence from this chunk.
Preserve every software item, software function, failure mode, anomaly, effect on system/patient, cause, severity, occurrence, detection control, RPN, IEC 62304 safety class, SOUP references, and V&V test references.

Return markdown with exactly these sections:
## Chunk Scope
## SW Functions Found
## SW Failure Modes / Anomalies Found
## RPN Values Detected
## IEC 62304 Safety Classes Mentioned
## SW Detection Controls Found
## SOUP / Third-Party SW References
## SV&V Test References
## Evidence References
""",
    },
    "dfmea_review": {
        "label": "DFMEA / Risk Review",
        "system_prompt": DFMEA_REVIEW_PROMPT,
        "question": DFMEA_REVIEW_QUESTION,
        "chunk_prompt": """You are extracting DFMEA evidence from this chunk.
Preserve every function, failure mode, effect, cause, severity, occurrence, detection, RPN, and verification reference.

Return markdown with exactly these sections:
## Chunk Scope
## Functions Found
## Failure Modes Found
## RPN Values Detected
## Risk Controls Found
## Verification References
## Evidence References
""",
    },
    "capa_intelligence": {
        "label": "CAPA Intelligence Engine",
        "system_prompt": CAPA_INTELLIGENCE_PROMPT,
        "question": CAPA_INTELLIGENCE_QUESTION,
        "chunk_prompt": """You are extracting CAPA and quality record data from this chunk.
Preserve CAPA IDs, NCR IDs, root causes, corrective actions, preventive actions, status, dates, and owners.

Return markdown with exactly these sections:
## Chunk Scope
## CAPA Records Found
## Root Cause Statements
## Preventive Actions Found
## Dates And Status
## Red Flag Signals
## Evidence References
""",
    },
    "complaint_mdr": {
        "label": "Complaint & MDR Trending",
        "system_prompt": COMPLAINT_MDR_PROMPT,
        "question": COMPLAINT_MDR_QUESTION,
        "chunk_prompt": """You are extracting complaint and adverse event data from this chunk.
Preserve complaint IDs, dates, products, lots, symptoms, failure modes, patient impact, and reportability notes.

Return markdown with exactly these sections:
## Chunk Scope
## Complaints Found
## Symptoms And Failure Modes
## Patient Impact Signals
## MDR Reportability Indicators
## Lot And Product Clusters
## Evidence References
""",
    },
    "design_change_impact": {
        "label": "Design Change Impact Analyzer",
        "system_prompt": DESIGN_CHANGE_PROMPT,
        "question": DESIGN_CHANGE_QUESTION,
        "chunk_prompt": """You are extracting change control and design baseline data from this chunk.
Preserve changed parameters, EC numbers, requirement IDs, DFMEA references, test case IDs, and regulatory filing indicators.

Return markdown with exactly these sections:
## Chunk Scope
## Changed Elements Found
## Impacted Requirements
## Impacted DFMEA Entries
## Test Cases Affected
## Regulatory Indicators
## Evidence References
""",
    },
    "regression_impact": {
        "label": "Regression Impact Analysis",
        "system_prompt": REGRESSION_IMPACT_PROMPT,
        "question": REGRESSION_IMPACT_QUESTION,
        "chunk_prompt": """You are extracting traceability evidence from one chunk of a DHF corpus for a Regression Impact Analysis.
The corpus may contain SW Requirements, Design Docs, Test Protocols, SFMEA/DFMEA entries, source code, or change descriptions.

EXTRACTION RULES:
  - Identify every requirement ID, design element, test case ID, and source code module/function visible in this chunk.
  - Record any explicit traceability links (requirement → test case, requirement → code module, test case → FMEA entry).
  - Flag any changed requirement or modified element (look for words like: changed, updated, modified, new, deleted, revised, was/now, old/new).
  - Note any acceptance criteria that differ from what test cases expect.
  - Preserve exact IDs, file names, line numbers, and function names — do not paraphrase.

Return markdown with EXACTLY these sections (all mandatory):

## Document Layer Detected
State which DHF layer(s) are present in this chunk: SRS / SDD / Test Protocol / SFMEA / DFMEA / Source Code / Change Description / Other.

## Requirements Found (this chunk)
Table: Requirement ID | Description Summary | Acceptance Criteria | Changed? (Yes/No/Unknown)

## Test Cases Found (this chunk)
Table: Test Case ID | Name/Step Summary | Linked Requirement ID(s) | Protocol Document

## Code Modules / Functions Found (this chunk)
Table: Module/File | Function/Class | Linked Requirement ID (if traceable) | Change Impact Signal

## SFMEA / DFMEA Entries Found (this chunk)
Table: Entry ID | Failure Mode | Linked Requirement | Control/Mitigation | Needs Update?

## Traceability Links Found
List explicit links visible in this chunk: e.g. "REQ-001 → TC-045", "TC-045 → formLogin.cpp:handleAuth()"

## Change Signals
List any words/phrases indicating a change: exact quote + requirement ID/element affected.
""",
    },
    "test_exec_report": {
        "label": "Test Execution Report Writer",
        "system_prompt": TEST_EXEC_REPORT_PROMPT,
        "question": TEST_EXEC_REPORT_QUESTION,
        "chunk_prompt": """You are extracting test protocol steps and execution results from this chunk.
Preserve step numbers, step descriptions, expected results, actual results, pass/fail status, and deviation notes.

Return markdown with exactly these sections:
## Chunk Scope
## Protocol Steps Found
## Execution Results Found
## Pass Steps
## Fail Steps
## Not Executed Steps
## Deviations Found
## Evidence References
""",
    },
    "risk_mgmt_audit": {
        "label": "ISO 14971 Risk Mgmt Audit",
        "system_prompt": RISK_MGMT_AUDIT_PROMPT,
        "question": RISK_MGMT_AUDIT_QUESTION,
        "chunk_prompt": """You are extracting risk management file data from this chunk.
Preserve hazard IDs, hazards, hazardous situations, severities, probabilities, initial risks, risk controls, residual risks, and verification status.

Return markdown with exactly these sections:
## Chunk Scope
## Hazards Found
## Risk Estimates Found
## Risk Controls Found
## Residual Risk Status
## ISO 14971 Clause References
## Evidence References
""",
    },
    # DISABLED — 510(k)/Tech File Gap Check not required at present. Uncomment to re-enable.
    # "submission_gap": {
    #     "label": "510(k) / Tech File Gap Check",
    #     "system_prompt": SUBMISSION_GAP_PROMPT,
    #     "question": SUBMISSION_GAP_QUESTION,
    #     "chunk_prompt": """You are extracting regulatory submission content from this chunk.""",
    # },
    "release_notes": {
        "label": "Release Notes Generator",
        "system_prompt": RELEASE_NOTES_PROMPT,
        "question": RELEASE_NOTES_QUESTION,
        "chunk_prompt": """You are extracting software change records from this chunk.
Preserve change IDs, JIRA ticket numbers, commit hashes, change descriptions, affected components, and change types.

Return markdown with exactly these sections:
## Chunk Scope
## Change Records Found
## Change Types Detected
## Components Affected
## Breaking Changes
## Security Changes
## Regression Scope Signals
## Evidence References
""",
    },
    "code_review": {
        "label": "Code Review / IEC 62304",
        "system_prompt": CODE_REVIEW_PROMPT,
        "question": CODE_REVIEW_QUESTION,
        "chunk_prompt": """You are reviewing source code in this chunk for quality and IEC 62304 compliance.
Identify undocumented functions, bare excepts, magic numbers, overly long functions, security issues, and TODO/FIXME items.

Return markdown with exactly these sections:
## Chunk Scope
## Undocumented Functions
## Exception Handling Issues
## Magic Numbers Found
## Long Functions (>50 lines)
## Security Concerns
## TODO FIXME Items
## Evidence References
""",
    },
    # DISABLED — OQ/PQ Protocol Generator not required at present. Uncomment to re-enable.
    # "oq_pq_gen": {
    #     "label": "OQ/PQ Protocol Generator",
    #     "system_prompt": OQ_PQ_GEN_PROMPT,
    #     "question": OQ_PQ_GEN_QUESTION,
    #     "chunk_prompt": """You are extracting requirements for IQ/OQ/PQ protocol generation from this chunk.""",
    # },
    "drm": {
        "label": "DRM (Design Review Meeting) Analysis",
        "system_prompt": DRM_ANALYSIS_PROMPT,
        "question": DRM_QUESTION,
        "chunk_prompt": """You are extracting DRM (Design Review Meeting) evidence from this chunk of a presentation or document package.

Preserve every DRM tool mention, VOX/VOC customer need, technical requirement, Pugh Matrix criterion/concept/score, Robust Design factor/response/result, DFMEA line item, and Lessons Learned statement.

Return markdown with exactly these sections:
## Chunk Scope
## DRM Tools Identified
## VOX / Customer Needs Found
## Requirements Found
## Pugh Matrix Evidence (criteria, concepts, scores, datum, winner)
## Robust Design Evidence (control factors, noise factors, responses, DOE results)
## DFMEA Evidence (failure modes, risks, mitigations)
## Lessons Learned Statements
## Tool Linkage Evidence (VOX→Req, Req→Pugh, Pugh→DOE, DOE→DFMEA)
## Content Correctness Flags (errors, inconsistencies, missing data)
## Evidence References (slide numbers, section names)
""",
    },
}


def get_analysis_profile(name: str) -> Dict[str, str]:
    return ANALYSIS_PROFILES[name]


def build_analysis_note(metadata: Dict[str, int]) -> str:
    if metadata["chunk_count"] <= 1 and metadata["collapse_rounds"] == 0:
        return ""
    note = (
        f"Analysis pipeline: multi-pass across {metadata['chunk_count']} chunk(s)"
        f" with {metadata['collapse_rounds']} summary round(s).\n\n"
    )
    cached_steps = metadata.get("cached_steps", 0)
    if cached_steps:
        note = note.rstrip() + f" Reused {cached_steps} cached intermediate step(s).\n\n"
    return note


def _analysis_cache_key(profile_name: str, stage: str, content: str) -> str:
    """Build a cache key that incorporates both the document content AND the
    current prompt text for the given profile.  This ensures that any change
    to the system prompt, question, chunk prompt, or collapse prompt
    automatically busts the old cached result without requiring a manual
    cache clear."""
    profile = ANALYSIS_PROFILES.get(profile_name, {})
    prompt_fingerprint = hashlib.sha256(
        (
            profile.get("system_prompt", "")
            + profile.get("question", "")
            + profile.get("chunk_prompt", "")
            + profile.get("collapse_prompt", "")
        ).encode("utf-8")
    ).hexdigest()[:16]  # short prefix is enough for busting
    content_digest = hashlib.sha256(content.encode("utf-8")).hexdigest()
    return f"{profile_name}:{stage}:p{prompt_fingerprint}:{content_digest}"


def run_analysis(
    profile_name: str,
    document_text: str,
    request_content: Callable[[List[Dict[str, str]]], str],
    progress_callback: Callable[[str], None] = None,
    direct_limit: int = 180_000,
    chunk_limit: int = 120_000,
    collapse_limit: int = 160_000,
) -> Tuple[str, Dict[str, int]]:
    profile = ANALYSIS_PROFILES[profile_name]
    document_text = (document_text or "").strip()
    if not document_text:
        raise ValueError("No document text supplied for analysis.")

    if len(document_text) <= direct_limit:
        direct_key = _analysis_cache_key(profile_name, "direct", document_text)
        cached_direct = _ANALYSIS_CACHE.get(direct_key)
        if cached_direct:
            if progress_callback:
                progress_callback(f"Reusing cached {profile['label']} result...")
            return cached_direct, {"chunk_count": 1, "collapse_rounds": 0, "cached_steps": 1}
        disk_direct = get_cache_value(direct_key)
        if disk_direct:
            _ANALYSIS_CACHE[direct_key] = disk_direct
            if progress_callback:
                progress_callback(f"Reusing cached {profile['label']} result...")
            return disk_direct, {"chunk_count": 1, "collapse_rounds": 0, "cached_steps": 1}
        if progress_callback:
            progress_callback(f"Running {profile['label']} in single pass...")
        answer = request_content([
            {
                "role": "system",
                "content": profile["system_prompt"] + "\n\n--- DOCUMENTS START ---\n" + document_text + "\n--- DOCUMENTS END ---",
            },
            {"role": "user", "content": profile["question"]},
        ])
        _ANALYSIS_CACHE[direct_key] = answer
        set_cache_value(direct_key, answer)
        return answer, {"chunk_count": 1, "collapse_rounds": 0, "cached_steps": 0}

    chunks = _split_large_text(document_text, chunk_limit)
    if progress_callback:
        progress_callback(f"Large corpus detected. Splitting into {len(chunks)} analysis chunks...")

    chunk_reports = []
    cached_steps = 0
    for index, chunk in enumerate(chunks, start=1):
        chunk_key = _analysis_cache_key(profile_name, f"chunk:{index}", chunk)
        cached_chunk = _ANALYSIS_CACHE.get(chunk_key)
        if cached_chunk:
            cached_steps += 1
            if progress_callback:
                progress_callback(f"Reusing cached chunk {index} of {len(chunks)} for {profile['label']}...")
            chunk_reports.append(cached_chunk)
            continue
        disk_chunk = get_cache_value(chunk_key)
        if disk_chunk:
            _ANALYSIS_CACHE[chunk_key] = disk_chunk
            cached_steps += 1
            if progress_callback:
                progress_callback(f"Reusing cached chunk {index} of {len(chunks)} for {profile['label']}...")
            chunk_reports.append(disk_chunk)
            continue
        if progress_callback:
            progress_callback(f"Analyzing chunk {index} of {len(chunks)} for {profile['label']}...")
        chunk_report = request_content([
            {"role": "system", "content": profile["chunk_prompt"]},
            {
                "role": "user",
                "content": (
                    f"Task: {profile['question']}\n"
                    f"Chunk {index} of {len(chunks)}\n\n"
                    "--- CHUNK START ---\n"
                    f"{chunk}\n"
                    "--- CHUNK END ---"
                ),
            },
        ])
        _ANALYSIS_CACHE[chunk_key] = chunk_report
        set_cache_value(chunk_key, chunk_report)
        chunk_reports.append(chunk_report)
        time.sleep(1)  # respect 2 calls/sec rate limit

    collapse_rounds = 0
    combined_reports = _format_reports(profile["label"], chunk_reports)
    while len(combined_reports) > collapse_limit and len(chunk_reports) > 1:
        collapse_rounds += 1
        if progress_callback:
            progress_callback(f"Summarizing intermediate findings, round {collapse_rounds}...")
        summary_chunks = _split_large_text(combined_reports, chunk_limit)
        next_reports = []
        for index, report_chunk in enumerate(summary_chunks, start=1):
            collapse_key = _analysis_cache_key(profile_name, f"collapse:{collapse_rounds}:{index}", report_chunk)
            cached_collapse = _ANALYSIS_CACHE.get(collapse_key)
            if cached_collapse:
                cached_steps += 1
                next_reports.append(cached_collapse)
                continue
            disk_collapse = get_cache_value(collapse_key)
            if disk_collapse:
                _ANALYSIS_CACHE[collapse_key] = disk_collapse
                cached_steps += 1
                next_reports.append(disk_collapse)
                continue
            # Use profile-specific collapse prompt when available (e.g. VV needs to
            # preserve per-requirement coverage tables row-by-row); fall back to
            # the generic compressor for profiles that have not defined one.
            if profile.get("collapse_prompt"):
                collapse_system = profile["collapse_prompt"]
                collapse_user = (
                    f"Intermediate evidence batch {index} of {len(summary_chunks)}\n\n"
                    "--- CHUNK REPORTS START ---\n"
                    f"{report_chunk}\n"
                    "--- CHUNK REPORTS END ---"
                )
            else:
                collapse_system = (
                    f"You are compressing intermediate evidence for a {profile['label']}. "
                    "Preserve all concrete IDs, counts, gaps, categories, and evidence references. "
                    "Deduplicate repeated content, but do not lose material findings.\n\n"
                    "Return markdown with these sections only:\n"
                    "## Consolidated Findings\n"
                    "## Concrete IDs And Entities\n"
                    "## Gaps Risks And Anomalies\n"
                    "## Actions Or Follow-Up\n"
                    "## Evidence References"
                )
                collapse_user = (
                    f"Intermediate summary batch {index} of {len(summary_chunks)}\n\n"
                    "--- REPORTS START ---\n"
                    f"{report_chunk}\n"
                    "--- REPORTS END ---"
                )
            collapse_report = request_content([
                {"role": "system", "content": collapse_system},
                {"role": "user", "content": collapse_user},
            ])
            _ANALYSIS_CACHE[collapse_key] = collapse_report
            set_cache_value(collapse_key, collapse_report)
            next_reports.append(collapse_report)
            time.sleep(1)  # respect 2 calls/sec rate limit
        chunk_reports = next_reports
        combined_reports = _format_reports(profile["label"], chunk_reports)

    if progress_callback:
        progress_callback(f"Synthesizing final {profile['label']} report...")

    final_key = _analysis_cache_key(profile_name, "final", combined_reports)
    cached_final = _ANALYSIS_CACHE.get(final_key)
    if cached_final:
        cached_steps += 1
        return cached_final, {"chunk_count": len(chunks), "collapse_rounds": collapse_rounds, "cached_steps": cached_steps}
    disk_final = get_cache_value(final_key)
    if disk_final:
        _ANALYSIS_CACHE[final_key] = disk_final
        cached_steps += 1
        return disk_final, {"chunk_count": len(chunks), "collapse_rounds": collapse_rounds, "cached_steps": cached_steps}

    final_answer = request_content([
        {
            "role": "system",
            "content": profile["system_prompt"] + "\n\nYou are now synthesizing the final report from intermediate chunk analyses. Merge, deduplicate, and preserve evidence. If completeness cannot be confirmed from the evidence, state that explicitly.",
        },
        {
            "role": "user",
            "content": (
                f"Original task:\n{profile['question']}\n\n"
                "Use the intermediate findings below as the evidence base for the final report.\n\n"
                "--- INTERMEDIATE FINDINGS START ---\n"
                f"{combined_reports}\n"
                "--- INTERMEDIATE FINDINGS END ---"
            ),
        },
    ])
    _ANALYSIS_CACHE[final_key] = final_answer
    set_cache_value(final_key, final_answer)
    return final_answer, {"chunk_count": len(chunks), "collapse_rounds": collapse_rounds, "cached_steps": cached_steps}


def _format_reports(label: str, reports: List[str]) -> str:
    blocks = []
    for index, report in enumerate(reports, start=1):
        blocks.append(f"## {label} Intermediate Report {index}\n\n{report.strip()}")
    return "\n\n".join(blocks)


def _split_large_text(text: str, max_chars: int) -> List[str]:
    text = (text or "").strip()
    if not text:
        return []

    chunks = []
    start = 0
    text_length = len(text)
    min_search_index = max_chars // 2

    while start < text_length:
        proposed_end = min(start + max_chars, text_length)
        if proposed_end >= text_length:
            chunks.append(text[start:].strip())
            break

        boundary = _find_boundary(text, start, proposed_end, min_search_index)
        if boundary <= start:
            boundary = proposed_end

        chunk = text[start:boundary].strip()
        if not chunk:
            boundary = proposed_end
            chunk = text[start:boundary].strip()
        chunks.append(chunk)
        start = boundary

    return [chunk for chunk in chunks if chunk]


def _find_boundary(text: str, start: int, proposed_end: int, min_search_index: int) -> int:
    search_start = start + min_search_index
    if search_start >= proposed_end:
        search_start = start

    markers = [
        f"\n{SECTION_BAR}\n📄 FILE:",
        f"\n{SECTION_BAR}\n📷 IMAGE:",
        "\n--- Work Item:",
        f"\n{SECTION_BAR}\n",
        "\n\n",
        "\n",
        " ",
    ]

    for marker in markers:
        boundary = text.rfind(marker, search_start, proposed_end)
        if boundary > start:
            return boundary
    return proposed_end