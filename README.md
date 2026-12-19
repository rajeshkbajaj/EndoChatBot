# Medtronic Endoscopy ChatBot

## Run on Windows

1. Install Python 3.12 with the Windows Python Launcher (`py -3.12`).
2. Double-click `start_app.bat` from this project folder.

The launcher creates or repairs the project-local `.venv`, installs `requirements.txt` when it changes, checks dependencies, and starts Streamlit at `http://localhost:8503`. If that port is occupied, it tries ports 8504 through 8510 and prints the selected URL.

For Agile PLM attachment downloads, install Playwright's Chromium browser once after the project environment is created:

```powershell
.\.venv\Scripts\python.exe -m playwright install chromium
```

## Optional private-LAN access

For access by coworkers on an approved private network, set a strong `APP_PASSWORD` in `.env.local`, then run:

```powershell
.\start_app.bat -Network
```

Network mode refuses to start without `APP_PASSWORD` and binds to network interfaces. Plain HTTP permits typed chat but browsers disable microphone access on LAN IP addresses. For voice access, ask IT for a trusted TLS certificate and private key for an approved DNS name, then set these paths and hostname in `.env.local`:

```dotenv
APP_SSL_CERT_FILE=C:\\path\\to\\trusted-cert.pem
APP_SSL_KEY_FILE=C:\\path\\to\\private-key.pem
APP_PUBLIC_HOST=endoscopy-chatbot.corp.example
```

The launcher then starts HTTPS using that certificate. The certificate must be trusted by coworkers' devices and include `APP_PUBLIC_HOST` as a DNS name. Ask IT to allow the selected TCP port only from the approved private subnet. Do not port-forward the app or expose it directly to the public internet. The default launch remains local-only.

To verify the environment without starting the app:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\start_app.ps1 -CheckOnly
```

VS Code is configured to use `.venv\Scripts\python.exe`. Reopen the integrated terminal after the environment is repaired.

## Local files and data

Keep `.env` or `.env.local` in the project root for local configuration. `.env.local` takes precedence over `.env`. Do not commit either file.

`.cache` contains local databases, the offline speech model, and other runtime data. The launcher does not delete these files. GPT requests require the configured API credentials and network access.

`app.py` is the Streamlit application. `main.py` is a separate Python entry point.

## Document Q&A knowledge graph

Document Q&A and document-backed analysis profiles can use a locally cached knowledge graph in addition to the existing text retrieval. For a question, the app selects up to six relevant indexed passages, asks the configured GPT endpoint to extract explicit subject-predicate-object relationships, validates that every relationship includes an exact quotation from its passage, and stores accepted facts with their source and chunk IDs in `.cache/knowledge_graph.sqlite3`. Connected facts are supplied to GPT with their evidence so it can explain relationships across passages. Existing document Q&A remains the fallback if graph extraction fails or finds no facts.

The first question involving new passages can make up to three additional GPT requests for fact extraction: one for the initial passages and up to two bounded entity-expansion rounds. Later questions reuse extracted facts for the same document corpus and passages. Graph extraction is lazy, so uploading documents alone does not trigger GPT requests. Extracted facts and quotations are stored locally with the other runtime databases; protect `.cache` and do not commit it.

This is evidence-grounded graph retrieval, not a formally validated ontology or a complete general-purpose theorem prover. Graph matching starts with question terms and expands through entity-linked passages for up to two retrieval hops. The model must explain multi-step relationships rather than treating them as directly stated facts. Extraction can miss relationships, and answers still require review for high-impact decisions.

## Remember This Browser

On the login form, enter the access password once, select **Remember this browser for 7 days**, and click **Login**. Refreshes and later visits in the same browser profile can then authenticate with an expiring, revocable random token rather than requiring browser password-manager autofill. This does not insert or store the password in the page. Use only on a trusted personal computer, not a shared/public browser.

The option is available on localhost or HTTPS only; plain-HTTP LAN access remains session-only. Browser cookie restrictions, private browsing, clearing browser data, changing hostname/browser profile, token expiry, changing `APP_PASSWORD`, or deleting the auth database can require a new password login. If cookie storage is blocked, Nexus warns that the login is session-only.

**Sign out** revokes this browser's token, clears its cookie and clears the current Streamlit session, including unsaved contents. Saved document-review records are not deleted. Hashed tokens and password-binding metadata are retained in `.cache/browser_auth.sqlite3`; neither the plaintext access password nor raw tokens are stored there. Protect the filesystem and do not commit runtime databases.

The browser cookie contains a bearer token, uses SameSite=Strict and Secure on HTTPS, and is namespaced to the app's auth database. The current Streamlit component sets it using JavaScript, so it is not HttpOnly: trusted page scripts and browser extensions can access it. This is a convenience feature for approved local/private deployments, not enterprise SSO, an identity-verified reviewer account or a validated electronic signature. Production deployments with stronger authentication requirements should use an approved identity provider and server-issued HttpOnly sessions. Check it with `.venv\Scripts\python.exe -m unittest test_browser_auth -v`.

## Voice Chat

Click the microphone, allow browser microphone access, speak a question, then pause briefly. The transcribed question is submitted automatically, but GPT answers remain silent. Say "Read it" or click **Read response** to hear the latest answer. Say "Stop listening" to turn off the microphone. The "Send typed question" button is for typed input. The microphone's welcome greeting is unchanged.

Microphone access requires `localhost` or HTTPS. On another computer, use the approved HTTPS hostname and a certificate trusted by that computer; a plain HTTP LAN address supports typed chat only.

## Document review workflow

Choose **Document Review** in the main Workspace selector. Supported review types include Design Specification, UI Specification, Use-Case Specification, Peer-Review Meeting Minutes, Test Strategy, Test Plan, Test Protocol, Test Procedure, Test Report, and Non-Product Tool Validation Plan/Report.

1. Under **1. Document to review**, select the document type, enter its revision, and upload the deliverable being assessed (TXT, PDF, DOCX, XLSX, or CSV).
2. Under **2. Template sections and language checks**, review the fixed section list for the selected type. Technical document types include **Five-Pillar feature-quality checks** by default; clear the checkbox to turn them off. Meeting minutes do not use Five-Pillar checks. Custom checklist questions are not supported. **Language Review** and **Document Completeness** always run. Optional settings allow a checklist label and protected terminology.
	Under **3. Reference documents (optional)**, upload **Requirements / source evidence** such as requirements/SRS, use cases, SFMEA/risk inputs, design specifications or an approved template. These files provide evidence to compare against the review target; they are not the checklist. Leave empty for a document-only review, recognizing that external claims may remain Cannot Verify.
3. Inspect the extracted evidence, then select **Confirm checklist & inputs** and **Run review**. Changing evidence, revision, or checklist requires reconfirmation. Each model request is bounded to 160,000 serialized characters and eight findings. Larger documents and checklists are divided into bounded requests; validated findings and exact source citations are merged into one review. Batch-local absence is not treated as a document-wide missing section. The extraction ceiling is 20,000,000 serialized characters and one review is limited to 200 source batches; beyond those limits, split the document into logical reviews. No source content is silently truncated. Checklists remain limited to 100 points.
4. In **Findings & Resolution**, use the expanded **Follow-up summary** to review all Partially Covered, Not Found, and Cannot Verify findings with their rationales, evidence locations, and suggested updates. Confirm each draft against the full source. Inspect exact quotations, record an owner and comment, and save each reviewer decision under the reviewer's name. Covered findings require confirmation. N/A findings require explicit acceptance and justification. Other findings block sign-off even if a reviewer selects Confirm.
5. Correct the original document, upload the revised document/references, enter the new revision, confirm, and select **Re-review**. Revision comparisons identify resolved and remaining gaps. A changed checklist starts a fresh comparison. Every review resets reviewer confirmations and previous sign-off.
6. In **Human Approval**, enter the approver name and rationale and attest to having reviewed the evidence. Sign-off is available only when all current findings have acceptable saved decisions. This is a self-declared review record, not an authenticated electronic signature, validated quality-system approval, or release authorization.
7. Use **History & Export** for Word/Markdown reports and a complete JSON record. Use **Saved Reviews** to resume a review after restarting the app.

Use **Clear current review** to remove current uploads, extracted-text cache, checklist edits, findings, and reviewer fields from the workspace without deleting saved reviews. To remove persisted history and source text, expand **Saved Reviews**, select the record, check the deletion confirmation, and click **Delete saved review**. This deletes only the selected review, including its revisions and sign-off history, and clears the workspace if that review is open. Stale sessions cannot save a deleted record back under the same ID. Deletion is not secure erasure and does not remove separate interaction audit logs, exported reports, backups, or copies already open in other sessions.

Reviews, extracted document/reference text, checklists, quotations, revision history, reviewer comments, and sign-off records are retained in `.cache/document_reviews.sqlite3`. They are not encrypted by this feature and are not isolated by user; protect the app and filesystem, use approved data only, and apply your team's retention policy. The workflow does not publish or approve records in Polarion or SharePoint. Model requests use the existing configured GPT endpoint.

This is a text-evidence review. Embedded figures, layout, signatures, source completeness, and semantic correctness still require qualified human inspection. Missing external records are not proof of failure. Do not use this feature as the sole regulated release gate.

For structured sources, Nexus asks the model to cite a source ID and an existing paragraph/cell location instead of retyping a quotation. The application copies the exact nonempty source text at that location into the finding and report. Unknown locations, empty-cell coverage claims and quotations that conflict with their claimed location are rejected. Exact filenames are resolved only when they identify one supplied source uniquely; no fuzzy source selection is performed.

Evidence quotations are checked against supplied source text. Whitespace-only differences (line breaks, tabs or non-breaking spaces) are accepted, and the exact original source passage is retained with a normalization note. Changed words, numbers, punctuation, case, invented passages and paraphrases are not accepted as quotations. If a model response fails validation, Nexus makes at most one correction request with detailed validation feedback and the same confirmed inputs, then validates the entire response again. A second invalid result is not saved; earlier review history remains unchanged. Correction can add one GPT call and additional latency. It does not bypass evidence checks or guarantee semantic relevance/correctness.

After a repeated validation failure, open **Review validation details** in the setup tab to inspect the finding ID, requested source/location/quotation and rejection reason. **Download unsaved AI response details** includes both rejected draft responses, labeled unverified. These diagnostics can contain sensitive source excerpts; handle them like the uploaded evidence. Diagnostics are retained only in the current session, are not approved/saved review records, are shown only for the matching inputs, and are cleared on a new attempt or **Clear current review**. Exported diagnostic copies are not automatically deleted.

Every finding must contain a nonempty `rationale`, including Covered, Not Applicable, Cannot Verify and quality-layer summaries with no issues. Missing explanations are reported together with finding IDs, received field names and field types so the single correction attempt can address all affected results. Nexus does not invent explanations or silently treat unexplained results as approved coverage. If repeated validation fails, retain the diagnostic export before refreshing/restarting; the short error message alone does not contain the actual rejected response.

Review scope follows the selected document type. Design, UI, use-case, test strategy, test plan and test protocol reviews do not require peer-review meeting participants, meeting acknowledgements, meeting decisions, meeting action owners, closure dates or closure comments inside the technical document or as an attachment. Those records belong to Peer-Review Meeting Minutes, including its SUMMARY OF MAIN DECISIONS table (Action Identified By, ACTION ITEM with document section, Action Owner, Date Closed, and Resolution / Closure Comment). The model is instructed to mark meeting-record-only checklist points Not Applicable for technical documents and leave their suggested action empty. Actual document authorization fields explicitly required by an approved template/checklist and technical responsibilities such as planned test owners remain in scope. Switching document type does not carry over another type's saved or extracted checklist. Previously saved findings are retained; run Re-review to obtain a new assessment under these scope rules.

Focused checks: `.venv\Scripts\python.exe -m unittest test_document_review -v`. Tests use simulated model responses and do not call the GPT endpoint.

### Five-Pillar Feature Quality Checklist

For technical documents, the optional Five-Pillar criteria assess approach, scenarios, tools and methods, risks, constraints, requirements traceability, design for testability, scenario-to-pillar mapping, evidence strength and requirement testability. Apply each only where relevant to the selected document type. They do not replace template-section, language or completeness checks. The login and Active Directory examples in the source presentation are illustrative, not universal product requirements.

## CI Failure Intelligence

Open **Catalog Workflow: Test Failure Triage** and upload multiple run artifacts, or select already-loaded logs. Supported direct uploads include JUnit XML, VSTest TRX, and text/log files. The analyzer groups outcomes by stage, test, and normalized failure signature, then supplies source/test or line citations to the advisory report. Enter a pipeline stage when the reports do not contain one.

“Possible flaky” requires a test to pass and fail in distinct uploaded runs; repeatable failure requires failures in at least two uploaded runs. Confidence describes evidence strength from the number of runs, not a probability. This workflow does not connect to CI, rerun tests, change gates, mute tests, or merge code. Unsupported or oversized artifacts are reported/rejected rather than silently treated as complete evidence.

### Language and completeness layers

Every Document Review run includes **Language Review** and **Document Completeness**; technical document reviews also include Five-Pillar checks unless the checkbox is cleared. Enter approved product names, acronyms or domain terms in **Protected terminology / accepted abbreviations** when needed.

- Language Review checks for typos, spelling, grammar, sentence formation, unclear wording and inconsistent terminology. Suggestions must preserve technical meaning, identifiers, requirement strength, numeric values and units. No source document is changed automatically.
- Document Completeness inventories every actual blank structured cell, including optional cells, as informational; a blank alone does not mean the field is required or block sign-off. It also checks unresolved placeholders such as TBD or `<Enter text>`, missing required values and incomplete table rows/columns. Word table cells, Excel cells and CSV cells preserve empty values and locations. Findings that claim a value is mandatory must cite evidence establishing that requirement. Merged-cell continuations and cells containing N/A are not blank.

Quality findings appear alongside checklist findings in **Findings & Resolution**, with locations, original text, suggested corrections, rationale, required-field evidence and limitations. They are saved in revision history and included in Word/Markdown/JSON exports. Unresolved quality findings prevent sign-off, just like checklist gaps; correct the source and re-review.

Quality-layer summaries may use an empty summary-evidence list: a single quotation cannot prove the absence of language or completeness issues. Their rationale, limitations and issue lists remain mandatory. Every reported issue still requires validated original text/location, and required blank fields still need evidence that the value is mandatory. Any summary citations actually supplied are validated as usual. Checklist coverage findings continue to require target-document evidence.

Re-upload older Word/Excel sources to obtain structural locations; previous saved extracted text is not retroactively reconstructed. PDF/OCR sources use flattened text and cannot establish structural completeness: that layer must report **Cannot Verify**. Word text boxes, figures, layout, signatures, OCR accuracy and required-field applicability still need human inspection. A result with no identified issues is not a guarantee that every error has been found. Each model request is bounded to 160,000 serialized characters; larger sources are reviewed in batches and merged with source citations preserved. Extraction rejects documents above 20,000,000 serialized characters, over 20,000 extracted text/cell locations, or worksheets/CSVs exceeding 20,000 cells, rather than silently truncating them.

## Toolnexus proof of concept

In **Chat & Analysis**, select **Toolnexus POC** to try a separate agent path; **Automatic** remains the default and existing routing is unchanged. This mode requires an indexed, loaded document corpus and exposes only one read-only `search_loaded_documents` tool. It returns up to four matching source excerpts with source names and chunk IDs. Toolnexus built-in tools are disabled.

The POC uses the configured Medtronic GPT endpoint and existing API token/subscription-key settings. It is an experimental document-search path, not a replacement for Document Q&A, analysis profiles, or the document-review workflow. Focused offline checks: `.venv\Scripts\python.exe -m unittest test_toolnexus_poc -v`.
