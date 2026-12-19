import streamlit as st
import pandas as pd
from docx import Document
from pptx import Presentation
from PIL import Image
import PyPDF2
import openpyxl
import os
import hashlib
import base64
import json
import io
import requests
import urllib3
import threading
import tempfile
from pathlib import Path
from xml.sax.saxutils import escape as xml_escape
from lxml import etree as ET
from dotenv import load_dotenv
from analysis_engine import build_analysis_note, get_analysis_profile, run_analysis
from automation_extensions import (
    DRAWING_COMPARISON_QUESTION,
    IMAGE_VERIFICATION_QUESTION,
    build_drawing_comparison_messages,
    build_image_verification_messages,
    prepare_api_test_gen_corpus,
    prepare_mcp_roadmap_corpus,
    prepare_polarion_test_draft_corpus,
    prepare_req_decomposition_corpus,
    prepare_sdlc_ba_test_corpus,
    prepare_structured_log_corpus,
)
from conversation_memory import build_recent_history_messages, format_memory_usage, get_env_int
from large_context import condense_large_document
from ocr_support import (
    extract_text_from_image,
    extract_text_from_image_path,
    extract_text_from_pdf_bytes,
    extract_text_from_pdf_path,
    render_pdf_pages_from_bytes,
    render_pdf_pages_from_path,
)
from knowledge_graph import build_graph_context
from retrieval_index import index_corpus_entries, retrieve_chunks, retrieve_context
from response_export import (
    build_export_filename,
    export_conversation_to_docx_bytes,
    export_conversation_to_pptx_bytes,
    export_conversation_to_xlsx_bytes,
    export_drawing_diff_report_to_docx_bytes,
    export_response_to_docx_bytes,
    export_response_to_pptx_bytes,
    export_response_to_xlsx_bytes,
    export_vv_traceability_to_xlsx_bytes,
    is_drawing_diff_response,
)
try:
    import extract_msg
except ImportError:
    extract_msg = None
import uuid
from audit_log import export_log_as_csv, get_usage_stats, log_interaction
from catalog_workflows import (
    DATA_ANALYTICS_WORKFLOW_ID,
    FUNCTIONAL_SPEC_WORKFLOW_ID,
    TEST_FAILURE_TRIAGE_WORKFLOW_ID,
    WORKFLOW_ID as CATALOG_COVERAGE_WORKFLOW_ID,
    build_data_analytics_messages,
    build_functional_spec_messages,
    build_requirement_coverage_messages,
    build_test_failure_triage_messages,
    get_catalog_root,
    is_workflow_available,
)
from polarion_soap_bridge import PolarionSoapClient, search_polarion_chat
from voice_chat import render_voice_composer
from document_review_ui import render_document_review
from browser_auth import render_access_control
from data_analytics import (
    MAX_COLUMNS_PER_SHEET,
    MAX_ROWS_PER_SHEET,
    MAX_SHEETS_PER_ANALYSIS,
    MAX_TOTAL_CELLS,
    MAX_WORKBOOK_BYTES,
    build_powerbi_prep_package,
    list_workbook_sheets,
    profile_workbook,
    profile_columns_for_display,
)
from dashboard_report import build_workbook_dashboard_html
from agent_routing import (
    dispatch_chat_route,
    load_agent_catalog,
    route_chat_source,
)
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# Load credentials from .env file
load_dotenv(dotenv_path=Path(__file__).with_name(".env.local"), override=True)
load_dotenv()

# ---- Medtronic API Details (loaded from .env) ----
BASE_URL = os.getenv('BASE_URL', 'https://api.gpt-dev.medtronic.com')
MODEL_NAME = os.getenv('MODEL_NAME', os.getenv('MODEL', 'gpt-5.2'))
ENDPOINT = os.getenv('ENDPOINT') or f'/models/{MODEL_NAME}'
REFRESH_URL = os.getenv('REFRESH_URL', 'https://api.gpt-dev.medtronic.com/tokens/refresh')
SUBSCRIPTION_KEY = os.getenv('SUBSCRIPTION_KEY', '')
API_TOKEN = os.getenv('API_TOKEN', '')
REFRESH_TOKEN = os.getenv('REFRESH_TOKEN', '')

# SharePoint credentials
SP_SITE_URL = os.getenv('SP_SITE_URL', '')

# Polarion ALM credentials
POLARION_URL = (os.getenv('POLARION_URL') or '').strip() or 'https://polarion.ent.core.medtronic.com/polarion'

IMAGE_EXTENSIONS = {'.png', '.jpg', '.jpeg', '.bmp', '.tiff', '.tif', '.gif', '.webp'}
LOG_EXTENSIONS   = {'.log', '.har', '.xml', '.evtx', '.ini', '.svclog', '.gfh', '.ggfh', '.nfo'}
API_SPEC_EXTENSIONS = {'.json', '.yaml', '.yml'}
DOCUMENT_EXTENSIONS = {'.txt', '.pdf', '.docx', '.pptx', '.xlsx', '.xls', '.msg'} | LOG_EXTENSIONS | API_SPEC_EXTENSIONS
SUPPORTED_EXTENSIONS = DOCUMENT_EXTENSIONS | IMAGE_EXTENSIONS

# Default model context window is ~128K tokens. Reserve 20K for response, ~2K for prompts.
# 1 token ≈ 4 chars → (128000 - 20000 - 2000) * 4 ≈ 424,000 chars.
MAX_CONTEXT_CHARS = get_env_int(os.getenv, 'MAX_CONTEXT_CHARS', 400_000)
CHUNK_SUMMARY_BATCH_CHARS = get_env_int(os.getenv, 'CHUNK_SUMMARY_BATCH_CHARS', 120_000)
CHUNK_SUMMARY_TARGET_CHARS = get_env_int(os.getenv, 'CHUNK_SUMMARY_TARGET_CHARS', 180_000)
REQUEST_TIMEOUT_SECONDS = get_env_int(os.getenv, 'REQUEST_TIMEOUT_SECONDS', 300)
MAX_FILE_CHARS = get_env_int(os.getenv, 'MAX_FILE_CHARS', 500_000)
OCR_MIN_TEXT_CHARS = get_env_int(os.getenv, 'OCR_MIN_TEXT_CHARS', 40)
RETRIEVAL_TRIGGER_CHARS = get_env_int(os.getenv, 'RETRIEVAL_TRIGGER_CHARS', 80_000)
RETRIEVAL_TOP_K = get_env_int(os.getenv, 'RETRIEVAL_TOP_K', 6)
RETRIEVAL_CHAR_BUDGET = get_env_int(os.getenv, 'RETRIEVAL_CHAR_BUDGET', 120_000)
CHAT_MEMORY_TURNS = get_env_int(os.getenv, 'CHAT_MEMORY_TURNS', 6)
CHAT_MEMORY_CHAR_BUDGET = get_env_int(os.getenv, 'CHAT_MEMORY_CHAR_BUDGET', 12000)


def _build_corpus_entries_from_text(document_text, fallback_name="Loaded Context"):
    text = (document_text or "").strip()
    if not text:
        return []
    separator = "=" * 60
    marker = f"\n{separator}\n"
    parts = text.split(marker)
    if len(parts) < 2:
        return [{"name": fallback_name, "path": "", "content": text}]

    entries = []
    index = 1
    for part in parts[1:]:
        if f"\n{separator}\n" not in part:
            continue
        title, content = part.split(f"\n{separator}\n", 1)
        label = title.strip()
        content = content.strip()
        if not content:
            continue
        clean_label = label
        for prefix in ("📄 FILE:", "📷 IMAGE:", "📄 RETRIEVED:"):
            if clean_label.startswith(prefix):
                clean_label = clean_label[len(prefix):].strip()
        entries.append({"name": clean_label or f"Source {index}", "path": "", "content": content})
        index += 1
    return entries or [{"name": fallback_name, "path": "", "content": text}]


def get_visual_source_names(image_entries, fallback_names=None):
    fallback = [name.strip() for name in (fallback_names or []) if (name or "").strip()]
    if len(fallback) == 2:
        return fallback

    seen = set()
    names = []
    for image in image_entries or []:
        candidate = (image.get("source") or image.get("name") or "").strip()
        if not candidate or candidate in seen:
            continue
        seen.add(candidate)
        names.append(candidate)
    return names


def set_session_corpus_entries(entries=None):
    clean_entries = [entry for entry in (entries or []) if entry.get("content", "").strip()]
    st.session_state.corpus_entries = clean_entries
    st.session_state.corpus_id = index_corpus_entries(clean_entries) if clean_entries else None


def extract_text_from_msg_path(file_path):
    if extract_msg is None:
        raise ImportError("extract-msg is not installed. Install it with: pip install extract-msg")

    msg = extract_msg.Message(file_path)
    try:
        parts = []
        subject = (msg.subject or "").strip()
        sender = (msg.sender or "").strip()
        to_recipients = (msg.to or "").strip()
        cc_recipients = (msg.cc or "").strip()
        bcc_recipients = (msg.bcc or "").strip()
        sent_date = str(msg.date or "").strip()
        body = (msg.body or "").strip()

        if subject:
            parts.append(f"Subject: {subject}")
        if sender:
            parts.append(f"From: {sender}")
        if to_recipients:
            parts.append(f"To: {to_recipients}")
        if cc_recipients:
            parts.append(f"CC: {cc_recipients}")
        if bcc_recipients:
            parts.append(f"BCC: {bcc_recipients}")
        if sent_date:
            parts.append(f"Date: {sent_date}")
        if body:
            parts.append(f"\nBody:\n{body}")

        attachment_names = []
        for attachment in getattr(msg, 'attachments', []):
            name = getattr(attachment, 'longFilename', None) or getattr(attachment, 'shortFilename', None)
            if name:
                attachment_names.append(name)
        if attachment_names:
            parts.append("\nAttachments:\n" + "\n".join(f"- {name}" for name in attachment_names))

        return "\n".join(parts) if parts else "(No text found in Outlook message)"
    finally:
        close_method = getattr(msg, 'close', None)
        if callable(close_method):
            close_method()

SYSTEM_PROMPT = """You are an expert medical device assistant specializing in Medtronic products including Endoscopy, Energy Devices, Robotics (Hugo), CVG, and Neuro Modulation.
You have been provided with one or more documents. First, try to answer the user's question based on the information in the provided document(s).
When multiple documents are loaded, reference the specific file name in your answer when relevant.
Be direct, concise, and accurate.
If the answer is NOT found in the provided document(s), clearly state that it is not in the documents, then provide a helpful answer from your general medical device knowledge.
When answering from general knowledge, prefix that part with: "📌 Based on general knowledge (not from the loaded documents):"
Do not ask the user to clarify unless the question is truly ambiguous.
Always provide the answer in the same language as the user's question."""

GENERAL_PROMPT = """You are an expert medical device assistant specializing in ALL Medtronic products and medical device industry knowledge.
Your expertise covers:
- Medical Surgical: Endoscopy (GI Genius, PillCam, ManoScan), Energy Devices (LigaSure, Sonicision, Valleylab)
- Robotics: Hugo RAS system
- Cardiac & Vascular Group (CVG): Pacemakers, ICDs, CRT, Stents, Heart Valves, ECMO
- Neuro Modulation: Spinal Cord Stimulators, Deep Brain Stimulation, Drug Pumps
- Diabetes: Insulin Pumps, CGM systems
- Surgical Innovations: Stapling, Hernia solutions
- Regulatory: FDA 21 CFR 820, ISO 13485, IEC 62304, ISO 14971, EU MDR

No document has been uploaded. Answer the user's question using your comprehensive medical device knowledge.
Be direct, detailed, and accurate. Provide thorough answers.
If you are not confident about specific Medtronic proprietary details, say so, but still provide the best available information.
Always provide the answer in the same language as the user's question."""

VV_QUESTION = get_analysis_profile("vv")["question"]
FO_QUESTION = get_analysis_profile("fo")["question"]
LOG_QUESTION = get_analysis_profile("logs")["question"]
STRUCTURED_LOG_QUESTION = get_analysis_profile("structured_logs")["question"]
POLARION_DRAFT_QUESTION = get_analysis_profile("polarion_draft")["question"]
ROADMAP_QUESTION = get_analysis_profile("roadmap")["question"]
SDLC_BA_TEST_QUESTION = get_analysis_profile("sdlc_ba_test")["question"]
REQ_DECOMP_QUESTION   = get_analysis_profile("req_decomposition")["question"]
API_TEST_GEN_QUESTION = get_analysis_profile("api_test_gen")["question"]

# ---- Initialize session state ----
if "api_token" not in st.session_state:
    st.session_state.api_token = API_TOKEN
if "refresh_token" not in st.session_state:
    st.session_state.refresh_token = REFRESH_TOKEN
if "doc_text" not in st.session_state:
    st.session_state.doc_text = ""
if "image_base64" not in st.session_state:
    st.session_state.image_base64 = None
if "image_mime" not in st.session_state:
    st.session_state.image_mime = None
if "folder_images" not in st.session_state:
    st.session_state.folder_images = []  # list of {"name": ..., "base64": ..., "mime": ...}
if "corpus_entries" not in st.session_state:
    st.session_state.corpus_entries = []
if "corpus_id" not in st.session_state:
    st.session_state.corpus_id = None
if "chat_history" not in st.session_state:
    st.session_state.chat_history = []
if "last_analysis_profile" not in st.session_state:
    st.session_state.last_analysis_profile = None
if "folder_path" not in st.session_state:
    st.session_state.folder_path = ""
if "sp_site_url" not in st.session_state:
    st.session_state.sp_site_url = SP_SITE_URL
if "sp_folder" not in st.session_state:
    st.session_state.sp_folder = "Shared Documents/General"
if "sp_link" not in st.session_state:
    st.session_state.sp_link = SP_SITE_URL
if "sp_loaded_files" not in st.session_state:
    st.session_state.sp_loaded_files = []  # list of file names loaded from SharePoint
if "polarion_project" not in st.session_state:
    st.session_state.polarion_project = ""
if not st.session_state.get("polarion_search_url", "").strip():
    st.session_state.polarion_search_url = POLARION_URL
if "polarion_query" not in st.session_state:
    st.session_state.polarion_query = "type:requirement"
if "polarion_preview_items" not in st.session_state:
    st.session_state.polarion_preview_items = None
if "session_id" not in st.session_state:
    st.session_state.session_id = str(uuid.uuid4())[:8]


def get_recent_chat_history():
    return build_recent_history_messages(
        st.session_state.chat_history,
        max_turns=CHAT_MEMORY_TURNS,
        char_budget=CHAT_MEMORY_CHAR_BUDGET,
    )


def get_last_assistant_exchange():
    """Return the latest assistant response and the nearest preceding user question."""
    response_index = None
    response_text = ""
    for index in range(len(st.session_state.chat_history) - 1, -1, -1):
        message = st.session_state.chat_history[index]
        if message["role"] == "assistant":
            response_index = index
            response_text = message["content"]
            break

    if response_index is None:
        return "", ""

    for index in range(response_index - 1, -1, -1):
        message = st.session_state.chat_history[index]
        if message["role"] == "user":
            return response_text, message["content"]

    return response_text, ""


def browse_folder():
    """Open a native folder picker dialog using tkinter."""
    import tkinter as tk
    from tkinter import filedialog
    root = tk.Tk()
    root.withdraw()
    root.wm_attributes('-topmost', 1)
    folder = filedialog.askdirectory(title="Select Folder to Scan")
    root.destroy()
    return folder if folder else ""


def parse_sharepoint_link(link: str):
    """Parse a raw SharePoint browser URL into (site_url, folder_path).

    Handles common SharePoint URL formats:
    - Sharing links: /:f:/r/, /:i:/r/, /:b:/r/, etc.
    - Modern AllItems.aspx with ?id= or ?RootFolder= query params
    - Direct server-relative path URLs
    - Site root URLs (returns Shared Documents as default folder)

    Returns (site_url, folder_relative_path) where folder_relative_path is
    relative to the site root (e.g. 'Shared Documents/Manoview ESO 3.4').
    """
    import re as _re
    from urllib.parse import urlparse, parse_qs, unquote

    link = (link or "").strip()
    if not link:
        return "", "Shared Documents"

    parsed = urlparse(link)
    base = f"{parsed.scheme}://{parsed.netloc}"

    # Decode the raw path
    path = unquote(parsed.path)

    # SharePoint sharing links use format: /:f:/r/sites/... or /:i:/r/sites/...
    # Strip the sharing prefix so we get a clean server-relative path
    sharing_match = _re.search(r'/:[a-zA-Z]:/r(/.*)', path)
    if sharing_match:
        path = sharing_match.group(1)  # e.g. /sites/ManoscanProduct/Shared Documents/...

    # Find site path under /sites/, /teams/, /personal/
    site_path = ""
    site_path_end = 0
    for prefix in ("/sites/", "/teams/", "/personal/"):
        idx = path.find(prefix)
        if idx != -1:
            rest = path[idx + len(prefix):]
            seg = rest.split("/")[0]
            site_path = f"{prefix.rstrip('/')}/{seg}"
            site_path_end = idx + len(prefix) + len(seg)
            break

    site_url = base + site_path if site_path else base + path.rstrip("/")

    # Try ?id= or ?RootFolder= first (modern SharePoint AllItems pages)
    qs = parse_qs(parsed.query)
    folder_server_rel = ""
    for param in ("id", "RootFolder"):
        vals = qs.get(param) or qs.get(param.lower())
        if vals:
            folder_server_rel = unquote(vals[0])
            break

    if folder_server_rel:
        sp = site_path if site_path else ""
        if folder_server_rel.lower().startswith(sp.lower()):
            rel = folder_server_rel[len(sp):].lstrip("/")
        else:
            rel = folder_server_rel.lstrip("/")
        return site_url, rel or "Shared Documents"

    # Extract folder from the portion of path after the site segment
    if site_path and site_path_end:
        after_site = path[site_path_end:].lstrip("/")
        _SKIP = {"forms", "allitems.aspx", "_layouts", "15", "viewlsts.aspx"}
        parts = [p for p in after_site.split("/") if p and p.lower() not in _SKIP]
        if parts:
            return site_url, "/".join(parts)

    return site_url, "Shared Documents"


def get_sharepoint_session(site_url):
    """Keep Edge open for sign-in until its cookies can access the target site's API."""
    import time
    try:
        from selenium import webdriver
        from selenium.webdriver.edge.options import Options as EdgeOptions
    except ImportError:
        return None, "selenium is not installed. Run: pip install selenium"

    driver = None
    try:
        from urllib.parse import urlparse
        target = urlparse(site_url)
        target_path = target.path.rstrip('/').lower()

        options = EdgeOptions()
        options.add_argument("--disable-blink-features=AutomationControlled")
        options.add_argument("--no-first-run")
        options.add_argument("--no-default-browser-check")
        options.add_experimental_option("excludeSwitches", ["enable-automation"])

        driver = webdriver.Edge(options=options)
        driver.get(site_url)

        session = requests.Session()
        session.verify = False  # Medtronic internal CA
        session.headers.update({"Accept": "application/json;odata=verbose"})
        deadline = time.monotonic() + 180
        last_error = "No authenticated SharePoint session was obtained."
        while time.monotonic() < deadline:
            current = urlparse(driver.current_url)
            current_path = current.path.rstrip('/').lower()
            if (current.scheme == target.scheme and current.hostname == target.hostname
                    and (current_path == target_path or current_path.startswith(target_path + '/'))):
                cookies = driver.get_cookies()
                if cookies:
                    session.cookies.clear()
                    for cookie in cookies:
                        session.cookies.set(cookie['name'], cookie['value'],
                                            domain=cookie.get('domain', ''),
                                            path=cookie.get('path', '/'))
                    try:
                        response = session.get(f"{site_url.rstrip('/')}/_api/web/title",
                                               timeout=10, allow_redirects=False)
                        if response.status_code == 200:
                            payload = response.json()
                            if isinstance(payload, dict) and isinstance(payload.get('d'), dict) and 'Title' in payload['d']:
                                return session, None
                            last_error = "SharePoint did not return the expected site information."
                        else:
                            last_error = f"SharePoint access check returned HTTP {response.status_code}."
                    except (requests.RequestException, ValueError):
                        last_error = "SharePoint access check failed or returned a sign-in page."
            time.sleep(1)
        session.close()
        return None, (
            "SharePoint sign-in timed out after 180 seconds. Complete sign-in/MFA in the Edge "
            "window and ensure your account can open the selected site, then try again. " + last_error)

    except Exception as e:
        return None, str(e)
    finally:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass


def _sp_list_files_recursive(session, site_url, folder_server_rel_url, errors=None, progress=None):
    """Recursively list all files in a SharePoint folder via REST API."""
    from urllib.parse import quote
    all_files = []
    if errors is None:
        errors = []
    if progress:
        progress(f"Listing folder: {folder_server_rel_url}")

    encoded = quote(folder_server_rel_url, safe='/')

    # Get files in this folder
    files_url = f"{site_url}/_api/web/GetFolderByServerRelativeUrl('{encoded}')/Files"
    try:
        resp = session.get(files_url, timeout=(10, 30))
        if resp.status_code == 200:
            for f in resp.json().get("d", {}).get("results", []):
                all_files.append({
                    "Name": f.get("Name", ""),
                    "ServerRelativeUrl": f.get("ServerRelativeUrl", ""),
                })
        else:
            errors.append(f"Files API returned {resp.status_code} for: {folder_server_rel_url}")
    except Exception as e:
        errors.append(f"Files API error for {folder_server_rel_url}: {e}")

    # Get subfolders and recurse
    folders_url = f"{site_url}/_api/web/GetFolderByServerRelativeUrl('{encoded}')/Folders"
    try:
        resp = session.get(folders_url, timeout=(10, 30))
        if resp.status_code == 200:
            for folder in resp.json().get("d", {}).get("results", []):
                name = folder.get("Name", "")
                if name.startswith("_") or name == "Forms":
                    continue
                sub_url = folder.get("ServerRelativeUrl", "")
                if sub_url:
                    all_files.extend(_sp_list_files_recursive(session, site_url, sub_url, errors, progress))
        else:
            errors.append(f"Folders API returned {resp.status_code} for: {folder_server_rel_url}")
    except Exception as e:
        errors.append(f"Folders API error for {folder_server_rel_url}: {e}")

    return all_files


def _sp_resolve_folder_path(session, site_url, site_path, folder_name):
    """Try to resolve the correct server-relative folder path.
    Users may type 'General' instead of 'Shared Documents/General'.
    This function checks multiple possibilities.
    """
    from urllib.parse import quote
    candidates = [
        f"{site_path}/{folder_name}",
    ]
    # If folder_name doesn't already start with 'Shared Documents',
    # try prepending common document library root paths
    fn_lower = folder_name.lower().replace('\\', '/')
    if not fn_lower.startswith('shared documents') and not fn_lower.startswith('shared%20documents'):
        # Query SharePoint for document libraries to find the correct root
        libs_url = (f"{site_url}/_api/web/lists?$filter=BaseTemplate eq 101"
                    f"&$select=Title,RootFolder/ServerRelativeUrl&$expand=RootFolder")
        try:
            resp = session.get(libs_url, timeout=(10, 30))
            if resp.status_code == 200:
                for lib in resp.json().get("d", {}).get("results", []):
                    root = lib.get("RootFolder", {}).get("ServerRelativeUrl", "")
                    if root:
                        candidates.insert(0, f"{root}/{folder_name}")
        except Exception:
            pass
        # Also try common default
        candidates.insert(0, f"{site_path}/Shared Documents/{folder_name}")

    # Remove duplicates while preserving order
    seen = set()
    unique = []
    for c in candidates:
        if c not in seen:
            seen.add(c)
            unique.append(c)

    # Test each candidate
    for path in unique:
        enc = quote(path, safe='/')
        url = f"{site_url}/_api/web/GetFolderByServerRelativeUrl('{enc}')"
        try:
            resp = session.get(url, timeout=(10, 30))
            if resp.status_code == 200:
                return path
        except Exception:
            pass
    return unique[0]  # fallback to first candidate


def scan_sharepoint(site_url, folder_name, progress=None):
    """Scan all supported files in a SharePoint document library via REST API + browser cookies.
    Returns (combined_text, file_count, image_count, skipped, images_list, error_msg).
    """
    session, err = get_sharepoint_session(site_url)
    if err:
        return "", 0, 0, 0, [], f"SharePoint session failed: {err}"
    if progress:
        progress("Sign-in verified. Edge closed normally; checking SharePoint access.")

    # Verify session works
    test_url = f"{site_url}/_api/web/title"
    try:
        test_resp = session.get(test_url, timeout=(10, 30))
        if test_resp.status_code != 200:
            return "", 0, 0, 0, [], (
                "Cannot access SharePoint with browser cookies.\n"
                "Please open SharePoint in Edge or Chrome, make sure you are logged in, then try again.")
    except Exception as e:
        return "", 0, 0, 0, [], f"Connection test failed: {e}"

    # Build server-relative folder URL
    from urllib.parse import urlparse
    parsed = urlparse(site_url)
    site_path = parsed.path.rstrip('/')

    # Resolve the correct folder path (auto-detect document library)
    if progress:
        progress(f"Sign-in verified. Resolving folder: {folder_name}")
    folder_server_rel_url = _sp_resolve_folder_path(session, site_url, site_path, folder_name)

    # List all files recursively via SharePoint REST API
    scan_errors = []
    all_sp_files = _sp_list_files_recursive(session, site_url, folder_server_rel_url, scan_errors, progress)

    all_text = []
    file_count = 0
    image_count = 0
    skipped = 0
    images_list = []

    for file_index, sp_file in enumerate(all_sp_files, 1):
        name = sp_file.get("Name", "")
        server_rel_url = sp_file.get("ServerRelativeUrl", "")
        ext = os.path.splitext(name)[1].lower()
        if ext not in SUPPORTED_EXTENSIONS:
            continue
        if progress:
            progress(f"Processing file {file_index} of {len(all_sp_files)}: {name}")

        # Download file via SharePoint REST API
        from urllib.parse import quote
        encoded = quote(server_rel_url, safe='/')
        download_url = f"{site_url}/_api/web/GetFileByServerRelativeUrl('{encoded}')/$value"

        try:
            file_resp = session.get(download_url, timeout=(10, 120))
            if file_resp.status_code != 200:
                skipped += 1
                continue
            file_content = io.BytesIO(file_resp.content)
        except requests.Timeout:
            scan_errors.append(f"Download timed out: {name}")
            skipped += 1
            continue
        except Exception:
            skipped += 1
            continue

        if ext in IMAGE_EXTENSIONS:
            try:
                img = Image.open(file_content)
                if img.mode in ('RGBA', 'P', 'LA'):
                    img = img.convert('RGB')
                max_dim = 2048
                if max(img.size) > max_dim:
                    ratio = max_dim / max(img.size)
                    new_size = (int(img.size[0] * ratio), int(img.size[1] * ratio))
                    img = img.resize(new_size, Image.LANCZOS)
                buffer = io.BytesIO()
                img.save(buffer, format='JPEG', quality=85)
                img_b64 = base64.b64encode(buffer.getvalue()).decode('utf-8')
                image_count += 1
                images_list.append({"name": name, "base64": img_b64, "mime": "image/jpeg", "source": name})
                ocr_text = extract_text_from_image(img)
                image_note = "[Image loaded for GPT Vision analysis]"
                if ocr_text:
                    image_note += f"\n\n--- OCR EXTRACT ---\n{ocr_text}"
                all_text.append(f"\n{'='*60}\n📷 IMAGE: {name} (included for GPT Vision)\n{'='*60}\n{image_note}")
            except Exception:
                skipped += 1
            continue

        # Text-based files
        try:
            content = None
            if ext == '.txt' or ext in LOG_EXTENSIONS or ext in API_SPEC_EXTENSIONS:
                content = file_content.read().decode('utf-8', errors='ignore')
            elif ext == '.pdf':
                images_list.extend(build_pdf_visual_entries_from_bytes(name, file_resp.content))
                reader = PyPDF2.PdfReader(file_content)
                content = ""
                for page in reader.pages:
                    text = page.extract_text()
                    if text:
                        content += text
                if len((content or "").strip()) < OCR_MIN_TEXT_CHARS:
                    try:
                        file_content.seek(0)
                        ocr_text = extract_text_from_pdf_bytes(file_content.read())
                    except Exception:
                        ocr_text = ""
                    if ocr_text:
                        content = (content + "\n\n--- OCR EXTRACT ---\n" + ocr_text).strip()
            elif ext == '.docx':
                doc = Document(file_content)
                parts = []
                for section in doc.sections:
                    if section.header:
                        for p in section.header.paragraphs:
                            if p.text.strip():
                                parts.append(p.text.strip())
                for para in doc.paragraphs:
                    if para.text.strip():
                        parts.append(para.text.strip())
                for table in doc.tables:
                    table_rows = []
                    for row in table.rows:
                        cells = [cell.text.strip() for cell in row.cells]
                        seen = []
                        for c in cells:
                            if c not in seen:
                                seen.append(c)
                        row_text = " | ".join(seen)
                        if row_text.strip(" |"):
                            table_rows.append(row_text)
                    if table_rows:
                        parts.append("\n".join(table_rows))
                content = "\n\n".join(parts) if parts else None
            elif ext == '.pptx':
                prs = Presentation(file_content)
                slides_text = []
                for i, slide in enumerate(prs.slides, 1):
                    slide_content = []
                    for shape in slide.shapes:
                        if shape.has_text_frame:
                            for paragraph in shape.text_frame.paragraphs:
                                text = paragraph.text.strip()
                                if text:
                                    slide_content.append(text)
                        if shape.has_table:
                            table = shape.table
                            for row in table.rows:
                                row_text = " | ".join(cell.text.strip() for cell in row.cells)
                                if row_text.strip(" |"):
                                    slide_content.append(row_text)
                    if slide_content:
                        slides_text.append(f"--- Slide {i} ---\n" + "\n".join(slide_content))
                content = "\n\n".join(slides_text) if slides_text else None

            if content:
                file_count += 1
                if len(content) > MAX_FILE_CHARS:
                    content = content[:MAX_FILE_CHARS] + f"\n[TRUNCATED — file too large, showing first {MAX_FILE_CHARS:,} of {len(content):,} chars]"
                all_text.append(f"\n{'='*60}\n📄 FILE: {name}\n{'='*60}\n{content}")
            else:
                skipped += 1
        except Exception:
            skipped += 1

    summary = f"🌐 SHAREPOINT SCAN: {site_url}\n"
    summary += f"📁 Folder: {folder_name} → {folder_server_rel_url}\n"
    summary += f"✅ {file_count} document(s) + {image_count} image(s) loaded"
    if skipped:
        summary += f" | ⚠️ {skipped} file(s) skipped"
    if scan_errors:
        summary += f" | ⚠️ {len(scan_errors)} API error(s)"
    summary += "\n" + "=" * 60

    if file_count == 0 and image_count == 0:
        diag = f"No supported files in: {folder_server_rel_url}\n"
        diag += f"Total files from API: {len(all_sp_files)}\n"
        if all_sp_files:
            exts = set(os.path.splitext(f.get('Name',''))[1].lower() for f in all_sp_files)
            diag += f"Extensions found: {', '.join(sorted(exts))}\n"
        if scan_errors:
            diag += f"API Errors:\n" + "\n".join(scan_errors[:5])
        return "", 0, 0, 0, [], diag

    combined = summary + "\n".join(all_text)
    return combined, file_count, image_count, skipped, images_list, None


# ---- Polarion ALM Functions (SOAP API) ----
def _polarion_soap_login(base_url=None):
    """Create a Polarion client backed by the OS-encrypted credential helper."""
    try:
        return PolarionSoapClient(base_url or POLARION_URL), None, None
    except Exception as e:
        return None, None, str(e)


def _polarion_soap_request(http_session, session_id, service, body_xml):
    """Send a SOAP request with session header. Returns (response_text, error)."""
    if isinstance(http_session, PolarionSoapClient):
        return http_session.request(service, "Polarion operation", body_xml)

    service_namespaces = {
        "TrackerWebService": "http://tracker.ws.polarion.com/",
        "ProjectWebService": "http://project.ws.polarion.com/",
        "TestManagementWebService": "http://testmanagement.ws.polarion.com/",
    }
    service_namespace = service_namespaces.get(service)
    if not service_namespace:
        return None, f"Unsupported Polarion SOAP service: {service}"

    soap_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<soapenv:Envelope xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/"'
        f'  xmlns:svc="{service_namespace}"'
        '  xmlns:ses="http://ws.polarion.com/session">'
        '<soapenv:Header>'
        f'<ses:sessionID>{session_id}</ses:sessionID>'
        '</soapenv:Header>'
        '<soapenv:Body>'
        f'{body_xml}'
        '</soapenv:Body>'
        '</soapenv:Envelope>'
    )
    try:
        resp = http_session.post(
            POLARION_URL + f'/ws/services/{service}',
            data=soap_xml,
            headers={'Content-Type': 'text/xml; charset=utf-8', 'SOAPAction': '""'},
            timeout=60
        )
        if resp.status_code != 200:
            detail = resp.text[:500] if resp.text else "(empty response)"
            return None, f"HTTP {resp.status_code}: {detail}"
        if '<faultstring>' in resp.text:
            import re as _re
            fm = _re.search(r'<faultstring>([^<]+)</faultstring>', resp.text)
            fault = fm.group(1) if fm else "Unknown SOAP fault"
            return None, fault
        return resp.text, None
    except Exception as e:
        return None, str(e)


def _polarion_list_projects(http_session, session_id):
    """List all Polarion projects via SOAP ProjectWebService."""
    import re as _re
    body = '<svc:getRootProjectGroup/>'
    resp_text, err = _polarion_soap_request(http_session, session_id, 'ProjectWebService', body)
    if err:
        return None, f"getRootProjectGroup: {err}"

    # Extract URI from attribute: uri="subterra:..."
    grp_match = _re.search(r'getRootProjectGroupReturn[^>]*uri="([^"]+)"', resp_text)
    if not grp_match:
        grp_match = _re.search(r'<groupURI[^>]*>([^<]+)</groupURI>', resp_text)
    if not grp_match:
        return None, "Could not find root project group URI"
    group_uri = grp_match.group(1)

    body2 = f'<svc:getDeepContainedProjects><svc:groupURI>{group_uri}</svc:groupURI></svc:getDeepContainedProjects>'
    resp_text2, err2 = _polarion_soap_request(http_session, session_id, 'ProjectWebService', body2)
    if err2:
        return None, f"getDeepContainedProjects: {err2}"

    _ns = r'(?:\w+:)?'
    proj_blocks = _re.findall(
        r'<getDeepContainedProjectsReturn[^>]*>(.*?)</getDeepContainedProjectsReturn>',
        resp_text2, _re.DOTALL
    )
    projects = []
    for block in proj_blocks:
        id_m = _re.search(rf'<{_ns}id[^>]*>([^<]+)</{_ns}id>', block)
        all_names = _re.findall(rf'<{_ns}name[^>]*>([^<]+)</{_ns}name>', block)
        if id_m:
            pid = id_m.group(1)
            pname = all_names[-1] if all_names else pid
            projects.append((pid, pname))
    return projects, None


def _polarion_resolve_project_id(http_session, session_id, user_input):
    """Resolve a user-entered project identifier to the actual Polarion short-code.

    If user_input already matches a project ID exactly, return it as-is.
    Otherwise, search all projects for a display-name match (case-insensitive).
    Returns (resolved_id, display_name, error).
    """
    body = (
        '<svc:getProject>'
        f'<svc:projectId>{user_input}</svc:projectId>'
        '</svc:getProject>'
    )
    resp_text, err = _polarion_soap_request(http_session, session_id, 'ProjectWebService', body)
    if resp_text:
        import xml.etree.ElementTree as _ET
        try:
            project_xml = _ET.fromstring(resp_text)
            project_return = next(
                (node for node in project_xml.iter() if node.tag.rsplit('}', 1)[-1] == 'getProjectReturn'),
                None,
            )
            if project_return is not None:
                project_id_node = next(
                    (node for node in project_return.iter() if node.tag.rsplit('}', 1)[-1] == 'id'),
                    None,
                )
                project_name_node = next(
                    (node for node in project_return.iter() if node.tag.rsplit('}', 1)[-1] == 'name'),
                    None,
                )
                if project_id_node is not None and (project_id_node.text or '').strip():
                    return (project_id_node.text or '').strip(), (
                        (project_name_node.text or '').strip() if project_name_node is not None else None
                    ), None
        except _ET.ParseError:
            pass

    projects, err = _polarion_list_projects(http_session, session_id)
    if err:
        return user_input, None, None

    input_lower = user_input.lower()
    for pid, pname in projects:
        if pid.lower() == input_lower:
            return pid, pname, None
    for pid, pname in projects:
        if pname.lower() == input_lower:
            return pid, pname, None
    for pid, pname in projects:
        if pname.lower().startswith(input_lower):
            return pid, pname, None
    for pid, pname in projects:
        if input_lower in pname.lower():
            return pid, pname, None

    return user_input, None, None


def _polarion_query_workitems(http_session, session_id, project_id, query, max_items=50):
    """Query work items via SOAP TrackerWebService."""
    import re as _re
    from html import unescape
    _ns = r'(?:\w+:)?'

    full_query = f"project.id:{project_id}"
    if query and query.strip():
        full_query += f" AND {query.strip()}"

    fields_xml = ''.join(
        f'<svc:fields>{f}</svc:fields>'
        for f in ['id', 'title', 'type', 'status', 'severity', 'priority',
                  'description', 'author', 'created', 'updated', 'resolution']
    )
    body = (
        '<svc:queryWorkItemsLimited>'
        f'<svc:query>{full_query}</svc:query>'
        '<svc:sort>id</svc:sort>'
        f'{fields_xml}'
        f'<svc:resultsLimit>{max_items}</svc:resultsLimit>'
        '</svc:queryWorkItemsLimited>'
    )

    resp_text, err = _polarion_soap_request(http_session, session_id, 'TrackerWebService', body)
    if err:
        return None, err

    items = []
    wi_blocks_raw = _re.findall(
        r'<queryWorkItemsLimitedReturn([^>]*)>(.*?)</queryWorkItemsLimitedReturn>',
        resp_text, _re.DOTALL
    )
    wi_blocks = [(attrs, body) for attrs, body in wi_blocks_raw]
    if not wi_blocks:
        return [], None

    for block_attrs, block in wi_blocks:
        wi = {}

        # Capture work-item URI from the element attribute  uri="subterra:..."
        uri_m = _re.search(r'uri="([^"]+)"', block_attrs)
        if uri_m:
            wi['_uri'] = uri_m.group(1)

        # ── Step 0: Strip <description> and <testSteps> from a working copy
        #    BEFORE extracting nested fields.  The description block contains
        #    <type>text/html</type> (content-type) which confuses the
        #    work-item type regex in DOTALL mode.
        work_block = _re.sub(
            rf'<{_ns}description[^>]*>.*?</{_ns}description>',
            '', block, count=1, flags=_re.DOTALL
        )
        work_block = _re.sub(
            rf'<{_ns}testSteps[^>]*>.*?</{_ns}testSteps>',
            '', work_block, count=1, flags=_re.DOTALL
        )

        # ── Step 1: Extract NESTED fields (type, status, severity,
        #    priority, author) — these wrap a sub-element <id>.
        #    Then STRIP those blocks so the simple-field regex below
        #    does not accidentally match a nested <id>.
        clean_block = work_block
        for field in ['type', 'status', 'severity', 'priority', 'author']:
            m = _re.search(
                rf'<{_ns}{field}[^>]*>.*?<{_ns}id[^>]*>([^<]+)</{_ns}id>.*?</{_ns}{field}>',
                work_block, _re.DOTALL
            )
            if m:
                wi[field] = unescape(m.group(1))
            clean_block = _re.sub(
                rf'<{_ns}{field}[^>]*>.*?</{_ns}{field}>',
                '', clean_block, count=1, flags=_re.DOTALL
            )
            clean_block = _re.sub(
                rf'<{_ns}{field}[^/]*/>', '', clean_block, count=1
            )

        # ── Step 2: Extract SIMPLE fields from cleaned block
        for field in ['id', 'title', 'created', 'updated', 'resolution']:
            m = _re.search(rf'<{_ns}{field}[^>]*>([^<]*)</{_ns}{field}>', clean_block)
            if m:
                wi[field] = unescape(m.group(1))

        # ── Step 3: Fallback — if type is still missing, try simple text
        if 'type' not in wi:
            type_simple = _re.search(rf'<{_ns}type[^>]*>([^<]+)</{_ns}type>', block)
            if type_simple:
                wi['type'] = unescape(type_simple.group(1))

        # ── Step 4: Extract description (HTML-decoded properly)
        desc_m = _re.search(rf'<{_ns}description[^>]*>(.*?)</{_ns}description>', block, _re.DOTALL)
        if desc_m:
            desc = desc_m.group(1)
            cdata_m = _re.search(r'<!\[CDATA\[(.*?)\]\]>', desc, _re.DOTALL)
            if cdata_m:
                desc = cdata_m.group(1)
            val_m = _re.search(rf'<{_ns}(?:value|content)[^>]*>(.*?)</{_ns}(?:value|content)>', desc, _re.DOTALL)
            if val_m:
                desc = val_m.group(1)
            # Decode HTML entities FIRST, then strip HTML tags
            desc = unescape(desc)
            desc = _re.sub(r'<[^>]+>', ' ', desc)
            desc = _re.sub(r'\s+', ' ', desc).strip()
            if len(desc) > 4000:
                desc = desc[:4000] + "..."
            wi['description'] = desc

        # ── Step 5: (testSteps fetched separately via TestManagementWebService)

        # ── Step 6: Author name fallback
        if 'author' not in wi:
            author_name_m = _re.search(
                rf'<{_ns}author[^>]*>.*?<{_ns}name[^>]*>([^<]+)</{_ns}name>.*?</{_ns}author>',
                block, _re.DOTALL
            )
            if author_name_m:
                wi['author'] = unescape(author_name_m.group(1))

        if wi.get('id') or wi.get('title'):
            items.append(wi)

    # ── Fetch test steps for swTestCase items via TestManagementWebService ──
    for wi in items:
        if wi.get('type') == 'swTestCase' and wi.get('_uri'):
            steps, step_error = _polarion_get_test_steps(http_session, session_id, wi['_uri'])
            if steps:
                wi['testSteps'] = steps
            elif step_error:
                wi['testStepsError'] = step_error

    return items, None


def _polarion_xml_local_name(element):
    return element.tag.rsplit('}', 1)[-1].split(':')[-1]


def _polarion_xml_field_value(parent, field_name, nested_id=False):
    field = next(
        (child for child in list(parent) if _polarion_xml_local_name(child) == field_name),
        None,
    )
    if field is None:
        return ''
    if nested_id:
        identifier = next(
            (node for node in field.iter() if _polarion_xml_local_name(node) == 'id'),
            None,
        )
        if identifier is not None and identifier.text:
            return identifier.text.strip()

    value_node = next(
        (
            node for node in field.iter()
            if node is not field and _polarion_xml_local_name(node) in ('content', 'value')
        ),
        None,
    )
    value = ''.join(value_node.itertext()) if value_node is not None else ' '.join(field.itertext())
    from html import unescape
    import re as _re
    value = unescape(value)
    value = _re.sub(r'<[^>]+>', ' ', value)
    return _re.sub(r'\s+', ' ', unescape(value)).strip()


def _polarion_parse_workitem_details(response_xml):
    try:
        parser = ET.XMLParser(recover=True, resolve_entities=False, no_network=True)
        root = ET.fromstring(response_xml.encode('utf-8'), parser=parser)
    except (ET.XMLSyntaxError, ValueError):
        return None
    item = next(
        (
            node for node in root.iter()
            if _polarion_xml_local_name(node) in (
                'getWorkItemByIdsWithFieldsReturn',
                'getWorkItemByUriWithFieldsReturn',
            )
        ),
        None,
    )
    if item is None:
        return None
    result = {
        'id': _polarion_xml_field_value(item, 'id'),
        'title': _polarion_xml_field_value(item, 'title'),
        'type': _polarion_xml_field_value(item, 'type', nested_id=True),
        'status': _polarion_xml_field_value(item, 'status', nested_id=True),
        'description': _polarion_xml_field_value(item, 'description'),
        '_uri': item.attrib.get('uri', ''),
    }
    return result if result['id'] or result['title'] else None


def _polarion_extract_linked_workitems(response_xml):
    try:
        parser = ET.XMLParser(recover=True, resolve_entities=False, no_network=True)
        root = ET.fromstring(response_xml.encode('utf-8'), parser=parser)
    except (ET.XMLSyntaxError, ValueError):
        return None
    import re as _re
    links = []
    seen = set()
    for field in root.iter():
        source_field = _polarion_xml_local_name(field)
        if source_field not in ('linkedWorkItems', 'linkedWorkItemsDerived'):
            continue
        for link_node in field.iter():
            if _polarion_xml_local_name(link_node).lower() != 'linkedworkitem':
                continue
            relationship = _polarion_xml_field_value(link_node, 'role', nested_id=True)
            uri_node = next(
                (
                    node for node in link_node.iter()
                    if _polarion_xml_local_name(node) in ('workItemURI', 'uri') and node.text
                ),
                None,
            )
            linked_uri = uri_node.text.strip() if uri_node is not None else ''
            key = (source_field, relationship, linked_uri)
            if not linked_uri or key in seen:
                continue
            seen.add(key)
            id_match = _re.search(r'\$\{WorkItem\}([^#]+)$', linked_uri)
            links.append({
                'sourceField': source_field,
                'relationship': relationship or 'unspecified',
                'suspect': _polarion_xml_field_value(link_node, 'suspect').lower() == 'true',
                'uri': linked_uri,
                'id': id_match.group(1) if id_match else '',
            })
    return links


def _polarion_expand_selected_workitems(http_session, session_id, project_id, items):
    """Expand a bounded set of selected seeds and fetch linked software test steps."""
    warnings = []
    expanded_link_count = 0
    max_seed_items = 10
    max_linked_items = 25
    detail_key_xml = ''.join(
        f'<svc:keys>{key}</svc:keys>'
        for key in ('id', 'title', 'type', 'status', 'description')
    )

    for seed_index, item in enumerate(items):
        if seed_index >= max_seed_items:
            item['linksNotExpanded'] = 'The per-request seed limit was reached.'
            continue
        item_id = item.get('id', '').strip()
        if not item_id:
            item['linkFetchError'] = 'Work item ID was unavailable.'
            continue
        seed_body = (
            '<svc:getWorkItemByIdsWithFields>'
            f'<svc:projectId>{xml_escape(project_id)}</svc:projectId>'
            f'<svc:workitemId>{xml_escape(item_id)}</svc:workitemId>'
            '<svc:keys>id</svc:keys><svc:keys>linkedWorkItems</svc:keys>'
            '<svc:keys>linkedWorkItemsDerived</svc:keys>'
            '</svc:getWorkItemByIdsWithFields>'
        )
        seed_xml, error = _polarion_soap_request(
            http_session, session_id, 'TrackerWebService', seed_body
        )
        if error:
            item['linkFetchError'] = error
            warnings.append(f'{item_id}: linked work items could not be fetched.')
            continue

        links = _polarion_extract_linked_workitems(seed_xml)
        if links is None:
            item['linkFetchError'] = 'Polarion returned unreadable linked-item data.'
            warnings.append(f'{item_id}: linked work item data could not be parsed.')
            continue
        item['linkedItems'] = []
        for link in links:
            if expanded_link_count >= max_linked_items:
                link['expansionStatus'] = 'Not expanded: linked-item limit reached.'
                item['linkedItems'].append(link)
                continue
            linked_body = (
                '<svc:getWorkItemByUriWithFields>'
                f'<svc:uri>{xml_escape(link["uri"])}</svc:uri>'
                f'{detail_key_xml}'
                '</svc:getWorkItemByUriWithFields>'
            )
            linked_xml, error = _polarion_soap_request(
                http_session, session_id, 'TrackerWebService', linked_body
            )
            expanded_link_count += 1
            details = _polarion_parse_workitem_details(linked_xml) if not error else None
            if not details and link.get('id'):
                fallback_items, _ = _polarion_query_workitems(
                    http_session, session_id, project_id, f'id:{link["id"]}', max_items=1
                )
                details = fallback_items[0] if fallback_items else None
            if not details:
                link['fetchError'] = 'Linked item details could not be fetched by URI or ID.'
                warnings.append(f'{link.get("id") or item_id}: linked item details could not be fetched.')
                item['linkedItems'].append(link)
                continue
            link.update(details)
            if details.get('type') == 'swTestCase':
                steps, step_error = _polarion_get_test_steps(
                    http_session, session_id, details.get('_uri') or link['uri']
                )
                if steps:
                    link['testSteps'] = steps
                elif step_error:
                    link['testStepsError'] = step_error
                    warnings.append(f'{details.get("id", item_id)}: test steps could not be fetched.')
            item['linkedItems'].append(link)
    return warnings


def _polarion_get_test_steps(http_session, session_id, workitem_uri):
    """Fetch test steps for a work item via TestManagementWebService.

    Returns (list_of_step_dicts, error).  Each dict has keys:
      'step'           – step number
      'description'    – step description text
      'expectedResult' – expected result text
    """
    import re as _re
    from html import unescape
    _ns = r'(?:\w+:)?'

    body = (
        f'<svc:getTestSteps>'
        f'<svc:uri>{xml_escape(workitem_uri)}</svc:uri>'
        f'</svc:getTestSteps>'
    )
    resp_text, err = _polarion_soap_request(
        http_session, session_id, 'TestManagementWebService', body)
    if err:
        return None, err

    # Parse column keys (ordered): step, description, expectedResult
    keys = _re.findall(
        rf'<{_ns}EnumOptionId[^>]*>.*?<{_ns}id[^>]*>([^<]+)</{_ns}id>.*?</{_ns}EnumOptionId>',
        resp_text, _re.DOTALL
    )
    if not keys:
        keys = ['step', 'description', 'expectedResult']  # fallback

    # Parse each <TestStep> block
    step_blocks = _re.findall(
        rf'<{_ns}TestStep[^>]*>(.*?)</{_ns}TestStep>',
        resp_text, _re.DOTALL
    )

    parsed_steps = []
    for sb in step_blocks:
        # Each TestStep has <values> containing <Text> elements in key order
        text_blocks = _re.findall(
            rf'<{_ns}Text[^>]*>(.*?)</{_ns}Text>',
            sb, _re.DOTALL
        )
        row = {}
        for idx, tb in enumerate(text_blocks):
            # Extract <content> from each <Text>
            content_m = _re.search(
                rf'<{_ns}content[^>]*>(.*?)</{_ns}content>', tb, _re.DOTALL)
            val = content_m.group(1).strip() if content_m else ''
            # Decode HTML entities, strip tags
            val = unescape(val)
            val = _re.sub(r'<[^>]+>', ' ', val)
            val = _re.sub(r'\s+', ' ', val).strip()
            key = keys[idx] if idx < len(keys) else f'col{idx}'
            row[key] = val
        if row:
            parsed_steps.append(row)

    return parsed_steps, None


def _polarion_format_workitems(items):
    """Format list of work item dicts into readable text for GPT."""
    if not items:
        return "(No work items found matching the query)"
    parts = []
    for wi in items:
        wi_id = wi.get('id', '?')
        title = wi.get('title', '(no title)')
        record = f"\n--- Work Item: {wi_id} ---"
        record += f"\n  Title: {title}"
        for field in ['type', 'status', 'severity', 'priority', 'author', 'created', 'resolution']:
            val = wi.get(field, '')
            if val:
                record += f"\n  {field.capitalize()}: {val}"
        desc = wi.get('description', '')
        if desc:
            record += f"\n  Description: {desc}"
        steps = wi.get('testSteps', [])
        if steps:
            record += f"\n  Test Steps ({len(steps)}):"
            for step in steps:
                snum = step.get('step', '')
                sdesc = step.get('description', '')
                sexp = step.get('expectedResult', '')
                record += f"\n    Step {snum}: {sdesc}"
                if sexp:
                    record += f"\n      Expected Result: {sexp}"
        if wi.get('linkFetchError'):
            record += "\n  Linked-item evidence: Not available; Polarion link retrieval failed."
        elif wi.get('linksNotExpanded'):
            record += f"\n  Linked-item evidence: {wi['linksNotExpanded']}"
        elif 'linkedItems' in wi and not wi['linkedItems']:
            record += "\n  Linked-item evidence: No direct or derived links were returned by Polarion."
        for linked_item in wi.get('linkedItems', []):
            related_id = linked_item.get('id') or '(ID unavailable)'
            record += (
                f"\n  Linked work item: {related_id}"
                f" | relationship={linked_item.get('relationship', 'unspecified')}"
                f" | source={linked_item.get('sourceField', 'unknown')}"
                f" | suspect={linked_item.get('suspect', False)}"
            )
            for field_name in ('title', 'type', 'status', 'description'):
                if linked_item.get(field_name):
                    record += f"\n    {field_name.capitalize()}: {linked_item[field_name]}"
            if linked_item.get('fetchError'):
                record += "\n    Details: linked work item could not be fetched."
            if linked_item.get('expansionStatus'):
                record += f"\n    Details: {linked_item['expansionStatus']}"
            linked_steps = linked_item.get('testSteps', [])
            if linked_steps:
                record += f"\n    Test Steps ({len(linked_steps)}):"
                for step in linked_steps:
                    record += f"\n      Step {step.get('step', '')}: {step.get('description', '')}"
                    if step.get('expectedResult'):
                        record += f"\n        Expected Result: {step['expectedResult']}"
            elif linked_item.get('testStepsError'):
                record += "\n    Test steps: unavailable from Polarion."
        if wi.get('testStepsError'):
            record += "\n  Test steps: unavailable from Polarion."
        parts.append(record)
    return f"Total work items: {len(items)}\n" + "\n".join(parts)


# ---- Type ID → friendly folder name mapping ----
_TYPE_FOLDER_NAMES = {
    'productRequirement': 'Product Requirements',
    'systemRequirement': 'System Requirements',
    'swRequirement': 'SW Requirements',
    'hwRequirement': 'HW Requirements',
    'swTestCase': 'SW Test Cases',
    'systemVerification': 'System Verification',
    'unitTest': 'Unit Tests',
    'validation': 'Validation',
    'defect': 'Defects',
    'designSpecification': 'Design Specifications',
    'useCondition': 'Use Conditions',
    'hwTestReport': 'HW Test Reports',
    'userStory': 'User Stories',
    'heading': 'Headings',
}


def _polarion_export_to_word(items, project_id, query_desc, export_root=None):
    """Export Polarion work items to a formatted Word document.

    Saves to: <export_root>/Export/Polarion/<project_id>/<TypeFolder>/<filename>.docx
    If items contain mixed types, groups them into separate files per type.
    Returns (list_of_saved_file_paths, error).
    """
    from docx import Document as DocxDocument
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    import time as _time

    if not items:
        return None, "No items to export"

    if export_root is None:
        export_root = os.path.dirname(os.path.abspath(__file__))

    # Group items by type
    type_groups = {}
    for wi in items:
        wi_type = wi.get('type', 'Unknown')
        type_groups.setdefault(wi_type, []).append(wi)

    saved_files = []

    for wi_type, type_items in type_groups.items():
        folder_name = _TYPE_FOLDER_NAMES.get(wi_type, wi_type)
        export_dir = os.path.join(export_root, "Export", "Polarion", project_id, folder_name)
        os.makedirs(export_dir, exist_ok=True)

        doc = DocxDocument()

        title_para = doc.add_heading(f'Polarion Work Items — {folder_name}', level=0)
        title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

        meta = doc.add_paragraph()
        meta.alignment = WD_ALIGN_PARAGRAPH.LEFT
        meta_run = meta.add_run(
            f"Project: {project_id}\n"
            f"Type: {folder_name} ({wi_type})\n"
            f"Query: {query_desc}\n"
            f"Total Items: {len(type_items)}\n"
            f"Exported: {_time.strftime('%Y-%m-%d %H:%M:%S')}"
        )
        meta_run.font.size = Pt(9)
        meta_run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

        doc.add_paragraph()

        doc.add_heading('Summary', level=1)
        summary_table = doc.add_table(rows=1, cols=5)
        summary_table.style = 'Light Grid Accent 1'
        summary_table.alignment = WD_TABLE_ALIGNMENT.LEFT
        hdr_cells = summary_table.rows[0].cells
        for idx, hdr_text in enumerate(['#', 'ID', 'Title', 'Status', 'Priority']):
            hdr_cells[idx].text = hdr_text
            for p in hdr_cells[idx].paragraphs:
                for run in p.runs:
                    run.font.bold = True
                    run.font.size = Pt(9)

        for i, wi in enumerate(type_items, 1):
            row_cells = summary_table.add_row().cells
            row_cells[0].text = str(i)
            row_cells[1].text = wi.get('id', '?')
            row_cells[2].text = wi.get('title', '(no title)')
            row_cells[3].text = wi.get('status', '?')
            row_cells[4].text = wi.get('priority', '?')
            for cell in row_cells:
                for p in cell.paragraphs:
                    for run in p.runs:
                        run.font.size = Pt(9)

        doc.add_page_break()

        doc.add_heading('Detailed Work Items', level=1)

        for i, wi in enumerate(type_items, 1):
            wi_id = wi.get('id', '?')
            title = wi.get('title', '(no title)')

            doc.add_heading(f'{wi_id} — {title}', level=2)

            field_table = doc.add_table(rows=0, cols=2)
            field_table.style = 'Light List Accent 1'
            field_table.alignment = WD_TABLE_ALIGNMENT.LEFT

            field_labels = [
                ('ID', 'id'), ('Title', 'title'), ('Type', 'type'),
                ('Status', 'status'), ('Severity', 'severity'),
                ('Priority', 'priority'), ('Author', 'author'),
                ('Created', 'created'), ('Updated', 'updated'),
                ('Resolution', 'resolution'),
            ]
            for label, key in field_labels:
                val = wi.get(key, '')
                if val:
                    row_cells = field_table.add_row().cells
                    row_cells[0].text = label
                    row_cells[1].text = str(val)
                    for run in row_cells[0].paragraphs[0].runs:
                        run.font.bold = True
                        run.font.size = Pt(9)
                    for run in row_cells[1].paragraphs[0].runs:
                        run.font.size = Pt(9)

            desc = wi.get('description', '')
            if desc:
                doc.add_heading('Description', level=3)
                desc_para = doc.add_paragraph(desc)
                desc_para.style.font.size = Pt(9)

            # Test Steps (if present)
            steps = wi.get('testSteps', [])
            if steps:
                doc.add_heading('Test Steps', level=3)
                steps_table = doc.add_table(rows=1, cols=3)
                steps_table.style = 'Light Grid Accent 1'
                steps_table.alignment = WD_TABLE_ALIGNMENT.LEFT
                sh_cells = steps_table.rows[0].cells
                for idx, hdr in enumerate(['Step', 'Description', 'Expected Result']):
                    sh_cells[idx].text = hdr
                    for p in sh_cells[idx].paragraphs:
                        for run in p.runs:
                            run.font.bold = True
                            run.font.size = Pt(9)
                for step in steps:
                    sr_cells = steps_table.add_row().cells
                    sr_cells[0].text = step.get('step', '')
                    sr_cells[1].text = step.get('description', '')
                    sr_cells[2].text = step.get('expectedResult', '')
                    for cell in sr_cells:
                        for p in cell.paragraphs:
                            for run in p.runs:
                                run.font.size = Pt(9)

            if i < len(type_items):
                doc.add_paragraph()
                doc.add_paragraph('─' * 60)

        timestamp = _time.strftime('%Y%m%d_%H%M%S')
        filename = f"{project_id}_{wi_type}_{timestamp}.docx"
        filepath = os.path.join(export_dir, filename)
        doc.save(filepath)
        saved_files.append(filepath)

    return saved_files, None


# ---- File extraction functions ----
def extract_text(uploaded_file):
    """Extract text from uploaded file. Returns (text, image_base64, image_mime)."""
    name = uploaded_file.name
    ext = os.path.splitext(name)[1].lower()

    if ext == '.txt' or ext in LOG_EXTENSIONS or ext in API_SPEC_EXTENSIONS:
        return uploaded_file.read().decode('utf-8', errors='ignore'), None, None

    elif ext == '.pdf':
        reader = PyPDF2.PdfReader(uploaded_file)
        content = ""
        for page in reader.pages:
            text = page.extract_text()
            if text:
                content += text
        if len((content or "").strip()) < OCR_MIN_TEXT_CHARS:
            try:
                uploaded_file.seek(0)
                ocr_text = extract_text_from_pdf_bytes(uploaded_file.read())
            except Exception:
                ocr_text = ""
            if ocr_text:
                content = (content + "\n\n--- OCR EXTRACT ---\n" + ocr_text).strip()
        return content, None, None

    elif ext == '.docx':
        doc = Document(uploaded_file)
        parts = []
        # Extract header text
        for section in doc.sections:
            if section.header:
                for p in section.header.paragraphs:
                    if p.text.strip():
                        parts.append(p.text.strip())
        # Extract paragraphs
        for para in doc.paragraphs:
            if para.text.strip():
                parts.append(para.text.strip())
        # Extract tables
        for ti, table in enumerate(doc.tables):
            table_rows = []
            for row in table.rows:
                cells = [cell.text.strip() for cell in row.cells]
                # Remove duplicate cells (merged cells repeat)
                seen = []
                for c in cells:
                    if c not in seen:
                        seen.append(c)
                row_text = " | ".join(seen)
                if row_text.strip(" |"):
                    table_rows.append(row_text)
            if table_rows:
                parts.append("\n".join(table_rows))
        return "\n\n".join(parts) if parts else "(No text found in document)", None, None

    elif ext == '.pptx':
        prs = Presentation(uploaded_file)
        slides_text = []
        for i, slide in enumerate(prs.slides, 1):
            slide_content = []
            for shape in slide.shapes:
                if shape.has_text_frame:
                    for paragraph in shape.text_frame.paragraphs:
                        text = paragraph.text.strip()
                        if text:
                            slide_content.append(text)
                if shape.has_table:
                    table = shape.table
                    for row in table.rows:
                        row_text = " | ".join(cell.text.strip() for cell in row.cells)
                        if row_text.strip(" |"):
                            slide_content.append(row_text)
            if slide_content:
                slides_text.append(f"--- Slide {i} ---\n" + "\n".join(slide_content))
        text = "\n\n".join(slides_text) if slides_text else "(No text found in PowerPoint)"
        return text, None, None

    elif ext in ('.xlsx', '.xls'):
        # Save uploaded file to temp so openpyxl can read it
        with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
            tmp.write(uploaded_file.read())
            tmp_path = tmp.name
        try:
            wb = openpyxl.load_workbook(tmp_path, data_only=True)
            all_sheets = []
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                if ws.max_row is None or ws.max_row < 1:
                    continue
                sheet_parts = [f"=== Sheet: {sheet_name} ==="]
                headers = {}
                for c in range(1, (ws.max_column or 0) + 1):
                    v1 = ws.cell(1, c).value
                    v2 = ws.cell(2, c).value if (ws.max_row or 0) >= 2 else None
                    if v2 and str(v2).strip():
                        headers[c] = str(v2).strip()
                    elif v1 and str(v1).strip():
                        headers[c] = str(v1).strip()
                if not headers:
                    continue
                has_sub_headers = any(ws.cell(2, c).value for c in headers if (ws.max_row or 0) >= 2)
                start_row = 3 if has_sub_headers else 2
                record_count = 0
                empty_streak = 0
                for row_cells in ws.iter_rows(min_row=start_row, max_col=(ws.max_column or 78), values_only=False):
                    row_vals = {}
                    for cell in row_cells:
                        c = cell.column
                        if c in headers and cell.value is not None and str(cell.value).strip():
                            row_vals[headers[c]] = str(cell.value).strip()
                    if row_vals:
                        empty_streak = 0
                        record_count += 1
                        sheet_parts.append(f"\n--- Record {record_count} ---")
                        for k, v in row_vals.items():
                            sheet_parts.append(f"  {k}: {v}")
                    else:
                        empty_streak += 1
                        if empty_streak >= 50:
                            break
                if record_count > 0:
                    all_sheets.append("\n".join(sheet_parts))
            wb.close()
            result = "\n\n".join(all_sheets) if all_sheets else "(No data found in Excel file)"
            return result, None, None
        finally:
            os.unlink(tmp_path)

    elif ext == '.msg':
        with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
            tmp.write(uploaded_file.read())
            tmp_path = tmp.name
        try:
            return extract_text_from_msg_path(tmp_path), None, None
        finally:
            os.unlink(tmp_path)

    elif ext in IMAGE_EXTENSIONS:
        img = Image.open(uploaded_file)
        if img.mode in ('RGBA', 'P'):
            img = img.convert('RGB')
        max_dim = 2048
        if max(img.size) > max_dim:
            ratio = max_dim / max(img.size)
            new_size = (int(img.size[0] * ratio), int(img.size[1] * ratio))
            img = img.resize(new_size, Image.LANCZOS)
        buffer = io.BytesIO()
        img.save(buffer, format='JPEG', quality=90)
        img_b64 = base64.b64encode(buffer.getvalue()).decode('utf-8')
        w, h = img.size
        placeholder = f"[Image loaded: {name} ({w}x{h}px)]"
        ocr_text = extract_text_from_image(img)
        if ocr_text:
            placeholder += f"\n\n--- OCR EXTRACT ---\n{ocr_text}"
        return placeholder, img_b64, "image/jpeg"

    else:
        return None, None, None


def extract_text_from_path(file_path):
    """Extract text from a file on disk (for folder scanning). Returns text string or None."""
    ext = os.path.splitext(file_path)[1].lower()
    try:
        if ext == '.txt' or ext in LOG_EXTENSIONS or ext in API_SPEC_EXTENSIONS:
            with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                return f.read()
        elif ext == '.pdf':
            with open(file_path, 'rb') as f:
                reader = PyPDF2.PdfReader(f)
                content = ""
                for page in reader.pages:
                    text = page.extract_text()
                    if text:
                        content += text
                if len((content or "").strip()) < OCR_MIN_TEXT_CHARS:
                    ocr_text = extract_text_from_pdf_path(file_path)
                    if ocr_text:
                        content = (content + "\n\n--- OCR EXTRACT ---\n" + ocr_text).strip()
                return content
        elif ext == '.docx':
            doc = Document(file_path)
            parts = []
            for section in doc.sections:
                if section.header:
                    for p in section.header.paragraphs:
                        if p.text.strip():
                            parts.append(p.text.strip())
            for para in doc.paragraphs:
                if para.text.strip():
                    parts.append(para.text.strip())
            for ti, table in enumerate(doc.tables):
                table_rows = []
                for row in table.rows:
                    cells = [cell.text.strip() for cell in row.cells]
                    seen = []
                    for c in cells:
                        if c not in seen:
                            seen.append(c)
                    row_text = " | ".join(seen)
                    if row_text.strip(" |"):
                        table_rows.append(row_text)
                if table_rows:
                    parts.append("\n".join(table_rows))
            return "\n\n".join(parts) if parts else None
        elif ext == '.pptx':
            prs = Presentation(file_path)
            slides_text = []
            for i, slide in enumerate(prs.slides, 1):
                slide_content = []
                for shape in slide.shapes:
                    if shape.has_text_frame:
                        for paragraph in shape.text_frame.paragraphs:
                            text = paragraph.text.strip()
                            if text:
                                slide_content.append(text)
                    if shape.has_table:
                        table = shape.table
                        for row in table.rows:
                            row_text = " | ".join(cell.text.strip() for cell in row.cells)
                            if row_text.strip(" |"):
                                slide_content.append(row_text)
                if slide_content:
                    slides_text.append(f"--- Slide {i} ---\n" + "\n".join(slide_content))
            return "\n\n".join(slides_text) if slides_text else None
        elif ext in ('.xlsx', '.xls'):
            wb = openpyxl.load_workbook(file_path, data_only=True)
            all_sheets = []
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                if ws.max_row is None or ws.max_row < 1:
                    continue
                sheet_parts = [f"=== Sheet: {sheet_name} ==="]
                headers = {}
                for c in range(1, (ws.max_column or 0) + 1):
                    v1 = ws.cell(1, c).value
                    v2 = ws.cell(2, c).value if (ws.max_row or 0) >= 2 else None
                    if v2 and str(v2).strip():
                        headers[c] = str(v2).strip()
                    elif v1 and str(v1).strip():
                        headers[c] = str(v1).strip()
                if not headers:
                    continue
                has_sub_headers = any(ws.cell(2, c).value for c in headers if (ws.max_row or 0) >= 2)
                start_row = 3 if has_sub_headers else 2
                record_count = 0
                empty_streak = 0
                for row_cells in ws.iter_rows(min_row=start_row, max_col=(ws.max_column or 78), values_only=False):
                    row_vals = {}
                    for cell in row_cells:
                        c = cell.column
                        if c in headers and cell.value is not None and str(cell.value).strip():
                            row_vals[headers[c]] = str(cell.value).strip()
                    if row_vals:
                        empty_streak = 0
                        record_count += 1
                        sheet_parts.append(f"\n--- Record {record_count} ---")
                        for k, v in row_vals.items():
                            sheet_parts.append(f"  {k}: {v}")
                    else:
                        empty_streak += 1
                        if empty_streak >= 50:
                            break
                if record_count > 0:
                    all_sheets.append("\n".join(sheet_parts))
            wb.close()
            return "\n\n".join(all_sheets) if all_sheets else None
        elif ext == '.msg':
            return extract_text_from_msg_path(file_path)
        else:
            return None
    except Exception:
        return None


def encode_pil_image(image, *, quality=90):
    try:
        working = image
        if working.mode in ('RGBA', 'P', 'LA'):
            working = working.convert('RGB')
        max_dim = 2048
        if max(working.size) > max_dim:
            ratio = max_dim / max(working.size)
            new_size = (int(working.size[0] * ratio), int(working.size[1] * ratio))
            working = working.resize(new_size, Image.LANCZOS)
        buffer = io.BytesIO()
        working.save(buffer, format='JPEG', quality=quality)
        return base64.b64encode(buffer.getvalue()).decode('utf-8'), "image/jpeg"
    except Exception:
        return None, None


def build_pdf_visual_entries_from_bytes(file_name, file_bytes, max_pages=4):
    entries = []
    for page_number, page_image in enumerate(render_pdf_pages_from_bytes(file_bytes, max_pages=max_pages, scale=1.5), start=1):
        img_b64, img_mime = encode_pil_image(page_image)
        if not img_b64:
            continue
        ocr_text = extract_text_from_image(page_image)
        entries.append({
            "name": f"{file_name} - Page {page_number}",
            "base64": img_b64,
            "mime": img_mime,
            "source": file_name,
            "page": page_number,
            "kind": "pdf_page",
            "ocr_text": ocr_text,
        })
    return entries


def build_pdf_visual_entries_from_path(file_path, max_pages=4):
    file_name = os.path.basename(file_path)
    entries = []
    for page_number, page_image in enumerate(render_pdf_pages_from_path(file_path, max_pages=max_pages, scale=1.5), start=1):
        img_b64, img_mime = encode_pil_image(page_image)
        if not img_b64:
            continue
        ocr_text = extract_text_from_image(page_image)
        entries.append({
            "name": f"{file_name} - Page {page_number}",
            "base64": img_b64,
            "mime": img_mime,
            "source": file_name,
            "page": page_number,
            "kind": "pdf_page",
            "ocr_text": ocr_text,
        })
    return entries


def encode_image_from_path(file_path):
    """Load an image from disk and return (base64_str, mime_type) or (None, None)."""
    try:
        img = Image.open(file_path)
        if img.mode in ('RGBA', 'P'):
            img = img.convert('RGB')
        max_dim = 2048
        if max(img.size) > max_dim:
            ratio = max_dim / max(img.size)
            new_size = (int(img.size[0] * ratio), int(img.size[1] * ratio))
            img = img.resize(new_size, Image.LANCZOS)
        buffer = io.BytesIO()
        img.save(buffer, format='JPEG', quality=85)
        return base64.b64encode(buffer.getvalue()).decode('utf-8'), "image/jpeg"
    except Exception:
        return None, None


def scan_folder(folder_path):
    """Scan all supported files in a folder. Returns (combined_text, file_count, image_count, skipped_count, images_list)."""
    all_text = []
    file_count = 0
    image_count = 0
    skipped = 0
    images_list = []  # list of {"name": ..., "base64": ..., "mime": ...}

    for root_dir, dirs, files in os.walk(folder_path):
        for filename in sorted(files):
            ext = os.path.splitext(filename)[1].lower()
            if ext not in SUPPORTED_EXTENSIONS:
                continue
            fp = os.path.join(root_dir, filename)
            rel_path = os.path.relpath(fp, folder_path)

            if ext in IMAGE_EXTENSIONS:
                img_b64, img_mime = encode_image_from_path(fp)
                if img_b64:
                    image_count += 1
                    images_list.append({"name": rel_path, "base64": img_b64, "mime": img_mime, "source": rel_path})
                    ocr_text = extract_text_from_image_path(fp)
                    image_note = "[Image loaded for GPT Vision analysis]"
                    if ocr_text:
                        image_note += f"\n\n--- OCR EXTRACT ---\n{ocr_text}"
                    all_text.append(f"\n{'='*60}\n\U0001f4f7 IMAGE: {rel_path} (included for GPT Vision)\n{'='*60}\n{image_note}")
                else:
                    skipped += 1
                continue

            try:
                if ext == '.pdf':
                    images_list.extend(build_pdf_visual_entries_from_path(fp))
                content = extract_text_from_path(fp)
                if content:
                    file_count += 1
                    if len(content) > MAX_FILE_CHARS:
                        content = content[:MAX_FILE_CHARS] + f"\n[TRUNCATED — file too large, showing first {MAX_FILE_CHARS:,} of {len(content):,} chars]"
                    all_text.append(f"\n{'='*60}\n📄 FILE: {rel_path}\n{'='*60}\n{content}")
                else:
                    skipped += 1
            except Exception:
                skipped += 1

    summary = f"\U0001f4c1 FOLDER SCAN: {folder_path}\n"
    summary += f"\u2705 {file_count} document(s) + {image_count} image(s) loaded"
    if skipped:
        summary += f" | \u26a0\ufe0f {skipped} file(s) skipped"
    summary += "\n" + "=" * 60

    combined = summary + "\n".join(all_text)
    return combined, file_count, image_count, skipped, images_list


def refresh_api_token():
    """Refresh the API token."""
    headers = {
        "api-token": st.session_state.api_token,
        "refresh-token": st.session_state.refresh_token,
        "subscription-key": SUBSCRIPTION_KEY,
        "api-version": "3.0"
    }
    try:
        response = requests.post(REFRESH_URL, headers=headers, timeout=REQUEST_TIMEOUT_SECONDS)
        if response.status_code == 200:
            tokens = response.json()
            st.session_state.api_token = tokens.get("apiToken", st.session_state.api_token)
            st.session_state.refresh_token = tokens.get("refreshToken", st.session_state.refresh_token)
            return True, "Token refreshed successfully!"
        else:
            return False, f"Status {response.status_code}: {response.text}"
    except Exception as e:
        return False, str(e)


def request_gpt_content(messages):
    """Send prepared messages to GPT and return the assistant content."""
    headers = {
        "subscription-key": SUBSCRIPTION_KEY,
        "api-token": st.session_state.api_token,
        "api-version": "3.0"
    }
    payload = {
        "model": MODEL_NAME,
        "messages": messages,
        "temperature": 0,
        "max_tokens": 20000,
        "top_p": 1,
        "n": 1
    }
    api_url = BASE_URL.rstrip('/') + '/' + ENDPOINT.lstrip('/')

    last_exc = None
    for attempt in range(3):
        try:
            response = requests.post(api_url, json=payload, headers=headers, timeout=REQUEST_TIMEOUT_SECONDS)
            if response.status_code == 200:
                result = response.json()
                choices = result.get("choices", [])
                if choices:
                    return choices[0].get("message", {}).get("content", "") or str(result)
                return str(result)
            if response.status_code == 401:
                ok, msg = refresh_api_token()
                if ok:
                    headers["api-token"] = st.session_state.api_token
                    response = requests.post(api_url, json=payload, headers=headers, timeout=REQUEST_TIMEOUT_SECONDS)
                    if response.status_code == 200:
                        result = response.json()
                        choices = result.get("choices", [])
                        if choices:
                            return choices[0].get("message", {}).get("content", "") or str(result)
                        return str(result)
                    raise RuntimeError(f"API Error {response.status_code}: {response.text[:500]}")
                raise RuntimeError(msg)
            raise RuntimeError(f"API Error {response.status_code}: {response.text[:500]}")
        except (requests.exceptions.Timeout, requests.exceptions.ReadTimeout) as exc:
            last_exc = exc
            import time as _time
            _time.sleep(10)
            continue
        except Exception as exc:
            raise RuntimeError(str(exc)) from exc
    raise RuntimeError(f"API timed out after {REQUEST_TIMEOUT_SECONDS}s (3 attempts). Try reducing file sizes or raising REQUEST_TIMEOUT_SECONDS in .env.") from last_exc


def run_specialized_analysis(profile_name, doc_text, progress_placeholder=None, prepare_document=None):
    """Run a multi-pass analysis profile and return formatted assistant content."""
    status_holder = progress_placeholder or st.empty()
    prepared_text = prepare_document(doc_text) if prepare_document else doc_text
    prepared_text = (prepared_text or "").strip()
    if not prepared_text:
        raise ValueError("No document text supplied for analysis.")

    def update_progress(message):
        status_holder.info(message)

    answer, metadata = run_analysis(
        profile_name,
        prepared_text,
        request_gpt_content,
        progress_callback=update_progress,
    )
    status_holder.empty()
    note = build_analysis_note(metadata)
    return note + answer if note else answer


def build_question_graph_context(question):
    corpus_id = st.session_state.get("corpus_id")
    if not corpus_id or not question:
        return "", []
    chunks = retrieve_chunks(corpus_id, question, top_k=RETRIEVAL_TOP_K)
    if not chunks:
        return "", []

    def extract_graph_facts(source_chunks):
        extraction_request = {
            "question": question,
            "source_chunks": [
                {
                    "chunk_id": chunk["chunk_id"],
                    "source_name": chunk["source_name"],
                    "content": chunk["content"],
                }
                for chunk in source_chunks
            ],
        }
        return request_gpt_content([
            {
                "role": "system",
                "content": (
                    "Extract only explicit subject-predicate-object relationships stated in the supplied text. "
                    "Do not infer missing relationships. For every fact, include the exact contiguous source "
                    "quotation as evidence and the matching chunk_id. Return JSON only in this shape: "
                    '{"facts":[{"chunk_id":"...","subject":"...","predicate":"...",'
                    '"object":"...","evidence":"..."}]}. Use an empty facts array when none are explicit.'
                ),
            },
            {"role": "user", "content": json.dumps(extraction_request, ensure_ascii=False)},
        ])

    def retrieve_related_chunks(entities):
        return retrieve_chunks(corpus_id, " ".join(entities), top_k=RETRIEVAL_TOP_K)

    try:
        graph_context, source_names = build_graph_context(
            corpus_id,
            question,
            chunks,
            extract_graph_facts,
            related_chunks=retrieve_related_chunks,
        )
    except Exception as error:
        st.warning(
            "Knowledge graph context is unavailable for this question; continuing with standard document Q&A. "
            f"Details: {error}"
        )
        return "", []
    if graph_context:
        st.info(f"Added source-validated graph relationships across {len(source_names)} source file(s).")
    return graph_context, source_names


def run_chat_agent(question, route):
    """Execute an automatically selected, existing chat workflow."""
    def execute_qa():
        return send_to_gpt(
            question,
            st.session_state.doc_text,
            st.session_state.image_base64,
            st.session_state.image_mime,
            st.session_state.folder_images,
            chat_history=st.session_state.chat_history,
        )

    def execute_image_verification():
        image_entries = list(st.session_state.folder_images or [])
        if not image_entries and st.session_state.image_base64:
            image_entries = [{
                "name": "Loaded image",
                "base64": st.session_state.image_base64,
                "mime": st.session_state.image_mime or "image/jpeg",
            }]
        source_names = get_visual_source_names(image_entries)
        if len(source_names) == 2:
            messages = build_drawing_comparison_messages(
                st.session_state.doc_text,
                image_entries,
                source_names=source_names,
            )
        else:
            messages = build_image_verification_messages(st.session_state.doc_text, image_entries)
        return request_gpt_content(messages)

    def execute_profile(profile_name):
        prepare_document = {
            "structured_logs": prepare_structured_log_corpus,
            "polarion_draft": prepare_polarion_test_draft_corpus,
            "roadmap": prepare_mcp_roadmap_corpus,
            "sdlc_ba_test": prepare_sdlc_ba_test_corpus,
            "req_decomposition": prepare_req_decomposition_corpus,
            "api_test_gen": prepare_api_test_gen_corpus,
        }.get(profile_name)
        profile_document = st.session_state.doc_text or ""
        graph_context, _ = build_question_graph_context(question)
        if graph_context:
            profile_document += f"\n\n--- SOURCE-VALIDATED KNOWLEDGE GRAPH ---\n{graph_context}"
        return run_specialized_analysis(
            profile_name,
            profile_document,
            st.empty(),
            prepare_document=prepare_document,
        )

    return dispatch_chat_route(
        route,
        qa_executor=execute_qa,
        profile_executor=execute_profile,
        image_executor=execute_image_verification,
        has_document=bool(st.session_state.doc_text.strip()),
        has_images=bool(st.session_state.folder_images or st.session_state.image_base64),
    )


def send_to_gpt(question, doc_text, image_base64, image_mime, folder_images=None, chat_history=None):
    """Send question + document/image(s) to GPT API. Returns (success, content)."""
    _retrieval_sources = []
    if st.session_state.corpus_id and question and doc_text and len(doc_text) > RETRIEVAL_TRIGGER_CHARS:
        retrieved_text, retrieval_hits, retrieval_source_names = retrieve_context(
            st.session_state.corpus_id,
            question,
            top_k=RETRIEVAL_TOP_K,
            char_budget=RETRIEVAL_CHAR_BUDGET,
        )
        if retrieval_hits:
            doc_text = retrieved_text
            _retrieval_sources = retrieval_source_names
            st.info(f"Retrieved {retrieval_hits} indexed knowledge chunks for this question before GPT synthesis.")

    graph_context = ""
    if st.session_state.corpus_id and question and doc_text:
        graph_context, graph_sources = build_question_graph_context(question)
        if graph_context:
            _retrieval_sources = list(dict.fromkeys(_retrieval_sources + graph_sources))
            doc_text = f"{doc_text}\n\n--- SOURCE-VALIDATED KNOWLEDGE GRAPH ---\n{graph_context}"

    if doc_text and len(doc_text) > MAX_CONTEXT_CHARS:
        original_len = len(doc_text)
        try:
            doc_text, chunking_meta = condense_large_document(
                doc_text,
                question,
                request_gpt_content,
                MAX_CONTEXT_CHARS,
                batch_chars=CHUNK_SUMMARY_BATCH_CHARS,
                target_chars=CHUNK_SUMMARY_TARGET_CHARS,
            )
            if chunking_meta.get("used_chunking"):
                cache_note = ""
                if chunking_meta.get("cache_hits"):
                    cache_note = f" Reused {chunking_meta['cache_hits']} cached file summaries."
                st.info(
                    f"Large folder condensed in {chunking_meta['batches']} batches: "
                    f"{chunking_meta['original_chars']:,} → {chunking_meta['final_chars']:,} chars before the final GPT request."
                    f"{cache_note}"
                )
        except Exception:
            doc_text = doc_text[:MAX_CONTEXT_CHARS]
            last_sep = doc_text.rfind("\n" + "=" * 60)
            if last_sep > MAX_CONTEXT_CHARS // 2:
                doc_text = doc_text[:last_sep]
            st.warning(f"⚠️ Text truncated: {original_len:,} → {len(doc_text):,} chars to fit model's context window.")

    headers = {
        "subscription-key": SUBSCRIPTION_KEY,
        "api-token": st.session_state.api_token,
        "api-version": "3.0"
    }
    history_messages = build_recent_history_messages(
        chat_history or [],
        max_turns=CHAT_MEMORY_TURNS,
        char_budget=CHAT_MEMORY_CHAR_BUDGET,
    )

    # Multiple images from folder scan
    if folder_images and len(folder_images) > 0:
        user_content = [{"type": "text", "text": question}]
        # Add document text context if present
        if doc_text:
            user_content.insert(0, {"type": "text", "text": f"Document context:\n{doc_text}"})
        # Add all images
        for img_info in folder_images:
            user_content.append({
                "type": "image_url",
                "image_url": {"url": f"data:{img_info['mime']};base64,{img_info['base64']}"}
            })
        messages = [
            {"role": "system", "content": SYSTEM_PROMPT},
            *history_messages,
            {"role": "user", "content": user_content}
        ]
    elif image_base64:
        image_question = question
        if doc_text:
            image_question = f"{question}\n\nDocument context:\n{doc_text}"
        messages = [
            {"role": "system", "content": SYSTEM_PROMPT},
            *history_messages,
            {"role": "user", "content": [
                {"type": "text", "text": image_question},
                {"type": "image_url", "image_url": {
                    "url": f"data:{image_mime};base64,{image_base64}"
                }}
            ]}
        ]
    elif doc_text:
        messages = [
            {"role": "system", "content": SYSTEM_PROMPT + "\n\n--- DOCUMENT START ---\n" + doc_text + "\n--- DOCUMENT END ---"},
            *history_messages,
            {"role": "user", "content": question}
        ]
    else:
        # No document: general knowledge mode
        messages = [
            {"role": "system", "content": GENERAL_PROMPT},
            *history_messages,
            {"role": "user", "content": question}
        ]

    payload = {
        "model": MODEL_NAME,
        "messages": messages,
        "temperature": 0,
        "max_tokens": 20000,
        "top_p": 1,
        "n": 1
    }

    api_url = BASE_URL.rstrip('/') + '/' + ENDPOINT.lstrip('/')

    def _with_sources(content):
        if _retrieval_sources:
            source_list = ", ".join(_retrieval_sources)
            return content.rstrip() + f"\n\n---\n\U0001f4ce Sources Used: {source_list}"
        return content

    try:
        response = requests.post(api_url, json=payload, headers=headers, timeout=REQUEST_TIMEOUT_SECONDS)

        if response.status_code == 200:
            result = response.json()
            if "choices" in result and len(result["choices"]) > 0:
                content = result["choices"][0].get("message", {}).get("content", "")
                return True, _with_sources(content if content else str(result))
            return True, _with_sources(str(result))

        elif response.status_code == 401:
            # Try token refresh
            ok, msg = refresh_api_token()
            if ok:
                headers["api-token"] = st.session_state.api_token
                response = requests.post(api_url, json=payload, headers=headers, timeout=REQUEST_TIMEOUT_SECONDS)
                if response.status_code == 200:
                    result = response.json()
                    if "choices" in result and len(result["choices"]) > 0:
                        content = result["choices"][0].get("message", {}).get("content", "")
                        return True, _with_sources(content if content else str(result))
                    return True, _with_sources(str(result))
            return False, f"Token refresh failed. Update tokens in .env file."

        else:
            return False, f"Status {response.status_code}: {response.text[:500]}"

    except requests.exceptions.ConnectionError:
        return False, f"Cannot reach {api_url}. Check your network or VPN."
    except Exception as e:
        return False, str(e)


# ==============================
#        STREAMLIT UI
# ==============================

st.set_page_config(
    page_title="Medtronic Quality ChatBot",
    page_icon="🔬",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS
st.markdown("""
<style>
    /* Reduce default Streamlit top padding */
    .block-container { padding-top: 1rem !important; padding-bottom: 0.5rem !important; }
    header[data-testid="stHeader"] { height: 2rem !important; }
    .main-header {
        background: linear-gradient(90deg, #0044a9, #0066cc);
        padding: 10px 20px;
        border-radius: 8px;
        margin-bottom: 10px;
    }
    .main-header h1 {
        color: white;
        margin: 0;
        font-size: 22px;
    }
    .main-header p {
        color: #cce0ff;
        margin: 2px 0 0 0;
        font-size: 12px;
    }
    .chat-user {
        background-color: #e3f2fd;
        padding: 10px 14px;
        border-radius: 10px;
        margin: 5px 0;
        border-left: 4px solid #0044a9;
    }
    .chat-bot {
        background-color: #f5f5f5;
        padding: 10px 14px;
        border-radius: 10px;
        margin: 5px 0;
        border-left: 4px solid #2e7d32;
    }
    .stButton > button {
        border-radius: 6px;
        font-weight: 600;
    }
    /* Tighten subheader spacing */
    [data-testid="stSubheader"] { margin-bottom: -10px; }
</style>
""", unsafe_allow_html=True)

# ---- Header ----
st.markdown("""
<div class="main-header">
    <h1>🔬 Medtronic Quality ChatBot</h1>
    <p>Upload a document or image, then ask questions — powered by GPT</p>
</div>
""", unsafe_allow_html=True)

# ---- Sidebar ----
with st.sidebar:
    # --- Access control ---
    _APP_PASSWORD = os.getenv("APP_PASSWORD", "")
    if not render_access_control(_APP_PASSWORD):
        st.stop()

    st.header("📁 Load Documents")
    
    load_mode = st.radio("Choose input method:", ["Upload File", "Scan Folder", "SharePoint", "Polarion", "Agile PLM"], horizontal=True)
    
    if load_mode == "Upload File":
        uploaded_file = st.file_uploader(
            "Choose a file",
            type=["txt", "pdf", "docx", "pptx", "xlsx", "xls", "msg", "png", "jpg", "jpeg", "bmp", "tiff", "tif", "gif", "webp"],
            help="Supported: TXT, PDF, DOCX, PPTX, XLSX, XLS, MSG, PNG, JPG, JPEG, BMP, TIFF, GIF, WEBP"
        )
        if uploaded_file is not None:
            with st.spinner("Reading file..."):
                text, img_b64, img_mime = extract_text(uploaded_file)
                if text is not None:
                    ext = os.path.splitext(uploaded_file.name)[1].lower()
                    pdf_visuals = []
                    if ext == '.pdf':
                        try:
                            uploaded_file.seek(0)
                            pdf_visuals = build_pdf_visual_entries_from_bytes(uploaded_file.name, uploaded_file.read())
                        except Exception:
                            pdf_visuals = []
                    st.session_state.doc_text = text
                    st.session_state.image_base64 = img_b64
                    st.session_state.image_mime = img_mime
                    st.session_state.folder_images = pdf_visuals
                    set_session_corpus_entries([{"name": uploaded_file.name, "path": uploaded_file.name, "content": text}])
                    st.session_state.chat_history = []
                    st.success(f"✅ Loaded: **{uploaded_file.name}**")
                    if img_b64:
                        st.image(uploaded_file, caption=uploaded_file.name, use_container_width=True)
                else:
                    st.error("Unsupported file format.")
    
    elif load_mode == "Scan Folder":
        st.markdown("""<style>
            div[data-testid="stButton"] button { white-space: nowrap !important; }
        </style>""", unsafe_allow_html=True)
        col_input, col_browse = st.columns([4, 1.5])
        with col_input:
            folder_path = st.text_input(
                "Folder path",
                value=st.session_state.folder_path,
                placeholder=r"e.g. C:\Bajaj\Bot",
                help="Enter path or use Browse button",
                label_visibility="collapsed"
            )
        with col_browse:
            if st.button("📂 Browse", use_container_width=True):
                picked = browse_folder()
                if picked:
                    st.session_state.folder_path = picked
                    st.rerun()
        
        if st.button("🔍 Scan Folder", use_container_width=True, type="primary"):
            path = folder_path.strip() if folder_path else st.session_state.folder_path.strip()
            if not path:
                st.error("Please enter or browse to a folder.")
            elif not os.path.isdir(path):
                st.error(f"Folder not found: {path}")
            else:
                with st.spinner(f"Scanning {path}..."):
                    combined, fc, ic, sc, images_list = scan_folder(path)
                if fc == 0 and ic == 0:
                    st.warning("No supported files found in this folder.")
                else:
                    st.session_state.doc_text = combined
                    st.session_state.image_base64 = None
                    st.session_state.image_mime = None
                    st.session_state.folder_images = images_list
                    set_session_corpus_entries(_build_corpus_entries_from_text(combined, os.path.basename(path) or "Folder Scan"))
                    st.session_state.chat_history = []
                    st.success(f"✅ Loaded **{fc}** document(s) + **{ic}** image(s) from folder")
                    if len(combined) > MAX_CONTEXT_CHARS:
                        st.info(
                            f"Large folder detected: {len(combined):,} characters. "
                            "When you send a question, the app will summarize the folder in batches before the final GPT request."
                        )

    elif load_mode == "SharePoint":
        st.markdown("##### 🌐 SharePoint Connection")
        sp_link = st.text_input(
            "SharePoint Link",
            value=st.session_state.sp_link,
            placeholder="https://medtronic.sharepoint.com/sites/YourSite/Shared%20Documents/General",
            help=(
                "Paste the browser URL of any SharePoint folder or document library. "
                "The site URL and folder path are detected automatically."
            ),
        )

        # Live preview of parsed site + folder
        _scan_whole_library = True
        _folder_override = ""
        if sp_link and sp_link.strip():
            _preview_site, _preview_folder = parse_sharepoint_link(sp_link.strip())
            if "/" not in _preview_folder.strip("/"):
                _folder_override = st.text_input(
                    f"Folder inside {_preview_folder}",
                    placeholder="Manoscan 3.2 EUMDR/Software Deliverables/320 Cybersecurity",
                    key="sp_folder_override",
                    help="Type the folder path as shown in SharePoint's breadcrumb, separated by /, or paste the folder's URL.",
                ).strip()
                if _folder_override.lower().startswith(("http://", "https://")):
                    _folder_override = parse_sharepoint_link(_folder_override)[1]
                _folder_override = _folder_override.strip("/").replace("\\", "/")
                if _folder_override.lower() == _preview_folder.lower():
                    _folder_override = ""
                if _folder_override and not _folder_override.lower().startswith(_preview_folder.lower() + "/"):
                    _folder_override = f"{_preview_folder}/{_folder_override}"
            st.caption(f"🔎 Site: `{_preview_site}` | Folder: `{_folder_override or _preview_folder}`")
            if "/" not in _preview_folder.strip("/") and not _folder_override:
                st.warning(
                    "This link points to a whole document library, not a specific folder. Scanning every "
                    "subfolder can take a very long time. Type the folder path above.")
                _scan_whole_library = st.checkbox("Scan the entire library anyway", key="sp_scan_whole_library")

        st.info("Edge will open for SharePoint sign-in. Complete any sign-in/MFA prompts within "
            "3 minutes. The window closes automatically once access is verified or the attempt ends.")
        if st.button("🔍 Connect & Load SharePoint", use_container_width=True, type="primary"):
            if not sp_link or not sp_link.strip():
                st.error("Please paste a SharePoint link.")
            elif not _scan_whole_library:
                st.error("Type the folder path, or confirm scanning the entire library.")
            else:
                _site_url, _folder_path = parse_sharepoint_link(sp_link.strip())
                _folder_path = _folder_override or _folder_path
                if not _site_url:
                    st.error("Could not parse a valid SharePoint site URL from the link.")
                else:
                    st.session_state.sp_link = sp_link.strip()
                    st.session_state.sp_site_url = _site_url
                    st.session_state.sp_folder = _folder_path

                    with st.status("Opening Edge for SharePoint sign-in...", expanded=False) as sp_status:
                        def _sp_progress(message):
                            print(f"[SharePoint] {message}", flush=True)
                            sp_status.update(label=message)

                        combined, fc, ic, sc, images_list, err = scan_sharepoint(
                            _site_url, _folder_path, progress=_sp_progress,
                        )
                        print(f"[SharePoint] Finished: {fc} document(s), {ic} image(s), "
                              f"{sc} skipped, error={err!r}", flush=True)
                        sp_status.update(
                            label="SharePoint scan failed" if err else f"Loaded {fc} document(s) and {ic} image(s)",
                            state="error" if err else "complete",
                        )
                    if err:
                        st.error(f"❌ {err}")
                    elif fc == 0 and ic == 0:
                        st.warning("No supported files found in this SharePoint folder.")
                    else:
                        st.session_state.doc_text = combined
                        st.session_state.image_base64 = None
                        st.session_state.image_mime = None
                        st.session_state.folder_images = images_list
                        set_session_corpus_entries(_build_corpus_entries_from_text(combined, _folder_path or "SharePoint Scan"))
                        st.session_state.sp_loaded_files = [
                            e["name"] for e in st.session_state.corpus_entries
                        ]
                        st.session_state.chat_history = []
                        st.success(f"✅ Loaded **{fc}** document(s) + **{ic}** image(s) from SharePoint")
                        if len(combined) > MAX_CONTEXT_CHARS:
                            st.info(
                                f"Large SharePoint scan detected: {len(combined):,} characters. "
                                "When you send a question, the app will summarize the folder in batches before the final GPT request."
                            )

        # Show loaded file list + query hint
        if st.session_state.get("sp_loaded_files") and load_mode == "SharePoint":
            st.markdown("**📂 Loaded files:**")
            for _fname in st.session_state.sp_loaded_files:
                st.caption(f"• {_fname}")
            st.info(
                "💬 Type your question in the chat below. "
                "Answers will include **📎 Sources Used** citing the document(s) the answer came from."
            )

        st.caption("🛈 Edge browser will open for automatic SSO login.")

    elif load_mode == "Polarion":
        st.markdown("##### 🔗 Polarion ALM Connection (SOAP)")

        if not (Path.home() / ".copilot" / "skills" / "polarion" / "scripts" / "Invoke-PolarionSoap.ps1").is_file():
            st.error(
                "The secure Polarion helper is not installed. Configure the read-only Polarion skill for this Windows user."
            )
        else:
            pol_url = st.text_input(
                "Polarion URL",
                key="polarion_search_url",
                help="Your Polarion server base URL"
            )
            pol_project = st.text_input(
                "Project ID (short code — click 'List Projects' to find it)",
                key="polarion_project",
                placeholder="e.g. mans, mano (NOT 'Manoscan')",
                help="The short project code, not the display name. Click 'List Projects' to see available IDs."
            )

            # Quick-select for common queries
            query_presets = {
                "Product Req": "type:productRequirement",
                "System Req": "type:systemRequirement",
                "SW Req": "type:swRequirement",
                "HW Req": "type:hwRequirement",
                "SW Test Case": "type:swTestCase",
                "Defects": "type:defect",
                "All Items": ""
            }
            preset = st.selectbox("Query Preset", list(query_presets.keys()), index=0)
            pol_query = st.text_input(
                "Query (Lucene syntax — leave blank for all items)",
                value=query_presets[preset],
                help="Polarion Lucene query, e.g. type:requirement AND status:approved"
            )
            pol_max = st.number_input("Max Items", min_value=1, max_value=500, value=50)
            pol_expand_links = st.checkbox(
                "Include linked work items and test steps",
                value=True,
                help="On Load Selected, fetch direct/derived links and linked software test steps. Expansion is capped for safety.",
            )

            col_list, col_load = st.columns(2)
            with col_list:
                if st.button("📋 List Projects", use_container_width=True):
                    with st.spinner("Logging in to Polarion..."):
                        http_session, session_id, err = _polarion_soap_login(pol_url)
                    if err:
                        st.error(f"Login failed: {err}")
                    else:
                        with st.spinner("Fetching project list..."):
                            projects, err = _polarion_list_projects(http_session, session_id)
                        if err:
                            st.error(f"Could not list projects: {err}")
                        elif not projects:
                            st.warning("No projects found.")
                        else:
                            proj_text = "\n".join(f"- **{pid}** — {name}" for pid, name in projects[:40])
                            if len(projects) > 40:
                                proj_text += f"\n- ... and {len(projects) - 40} more"
                            st.info(f"Found {len(projects)} project(s):\n\n{proj_text}")

            with col_load:
                if st.button("🔍 Load Work Items", use_container_width=True, type="primary"):
                    if not pol_project.strip():
                        st.error("Please enter a Project ID. Click 'List Projects' to see available ones.")
                    else:
                        with st.spinner("Logging in to Polarion..."):
                            http_session, session_id, err = _polarion_soap_login(pol_url)
                        if err:
                            st.error(f"Login failed: {err}")
                        else:
                            # Auto-resolve display name to project short code
                            with st.spinner("Resolving project ID..."):
                                resolved_id, resolved_name, _ = _polarion_resolve_project_id(
                                    http_session, session_id, pol_project.strip())
                            actual_project = resolved_id
                            if resolved_id != pol_project.strip() and resolved_name:
                                st.info(f"Resolved **{pol_project.strip()}** → **{resolved_id}** ({resolved_name})")
                            with st.spinner("Querying Polarion work items..."):
                                items, err = _polarion_query_workitems(
                                    http_session, session_id,
                                    actual_project,
                                    pol_query.strip(),
                                    max_items=pol_max
                                )
                            if err:
                                st.error(f"Polarion query failed: {err}")
                            else:
                                item_count = len(items)
                                if item_count == 0:
                                    query_desc = pol_query if pol_query else "(all items)"
                                    st.warning(
                                        f"No work items found for query: {query_desc}\n\n"
                                        f"Try 'All Items' preset or check your Project ID."
                                    )
                                else:
                                    # Store items in session for preview
                                    st.session_state.polarion_preview_items = items
                                    st.session_state.polarion_preview_project = actual_project
                                    st.session_state.polarion_preview_query = pol_query if pol_query else "(all items)"
                                    st.session_state.polarion_preview_url = pol_url
                                    st.success(f"Found **{item_count}** work items — review below and click 'Load Selected'")

            # Show preview table if items are available
            if st.session_state.get('polarion_preview_items'):
                preview_items = st.session_state.polarion_preview_items
                st.subheader(f"📋 {len(preview_items)} Work Items Found")
                # Build preview dataframe
                preview_rows = []
                for wi in preview_items:
                    preview_rows.append({
                        "Select": True,
                        "ID": wi.get("id", "?"),
                        "Type": wi.get("type", "?"),
                        "Status": wi.get("status", "?"),
                        "Title": wi.get("title", "(no title)"),
                    })
                import pandas as pd
                df = pd.DataFrame(preview_rows)
                edited_df = st.data_editor(
                    df,
                    column_config={
                        "Select": st.column_config.CheckboxColumn("Select", default=True),
                        "ID": st.column_config.TextColumn("ID", width="small"),
                        "Type": st.column_config.TextColumn("Type", width="small"),
                        "Status": st.column_config.TextColumn("Status", width="small"),
                        "Title": st.column_config.TextColumn("Title", width="large"),
                    },
                    disabled=["ID", "Type", "Status", "Title"],
                    hide_index=True,
                    use_container_width=True,
                    key="polarion_wi_editor",
                )
                col_load_sel, col_export, col_clear = st.columns(3)
                with col_load_sel:
                    if st.button("📥 Load Selected", use_container_width=True, type="primary"):
                        selected_mask = edited_df["Select"].tolist()
                        selected_items = [wi for wi, sel in zip(preview_items, selected_mask) if sel]
                        if not selected_items:
                            st.warning("No items selected. Check at least one item.")
                        else:
                            p_project = st.session_state.polarion_preview_project
                            p_query = st.session_state.polarion_preview_query
                            p_url = st.session_state.polarion_preview_url
                            link_warnings = []
                            if pol_expand_links:
                                with st.spinner("Fetching linked work items and test steps (bounded read-only expansion)..."):
                                    link_client, link_session_id, link_error = _polarion_soap_login(p_url)
                                    if link_error:
                                        link_warnings.append("Linked work item expansion could not authenticate.")
                                    else:
                                        link_warnings = _polarion_expand_selected_workitems(
                                            link_client, link_session_id, p_project, selected_items
                                        )
                            formatted = _polarion_format_workitems(selected_items)
                            combined = (
                                f"🔗 POLARION ALM: {p_url}\n"
                                f"📋 Project: {p_project}\n"
                                f"🔍 Query: {p_query}\n"
                                f"✅ {len(selected_items)} work item(s) loaded"
                                f" (from {len(preview_items)} found)\n"
                                f"{'='*60}\n\n"
                                f"{formatted}"
                            )
                            st.session_state.doc_text = combined
                            st.session_state.image_base64 = None
                            st.session_state.image_mime = None
                            st.session_state.folder_images = []
                            set_session_corpus_entries([{"name": f"Polarion {p_project}", "path": p_project, "content": formatted}])
                            st.session_state.chat_history = []
                            st.session_state.polarion_preview_items = None
                            st.success(f"✅ Loaded **{len(selected_items)}** Polarion work items")
                            if link_warnings:
                                st.warning("Some linked evidence could not be loaded: " + " ".join(link_warnings))
                with col_export:
                    if st.button("📄 Export to Word", use_container_width=True):
                        selected_mask = edited_df["Select"].tolist()
                        selected_items = [wi for wi, sel in zip(preview_items, selected_mask) if sel]
                        if not selected_items:
                            st.warning("No items selected. Check at least one item to export.")
                        else:
                            p_project = st.session_state.polarion_preview_project
                            p_query = st.session_state.polarion_preview_query
                            with st.spinner("Exporting to Word..."):
                                saved_files, err = _polarion_export_to_word(
                                    selected_items, p_project, p_query)
                            if err:
                                st.error(f"Export failed: {err}")
                            else:
                                file_list = "\n".join(f"- 📄 `{os.path.basename(f)}`" for f in saved_files)
                                folder_paths = set(os.path.dirname(f) for f in saved_files)
                                folder_list = "\n".join(f"- 📁 `{p}`" for p in folder_paths)
                                st.success(
                                    f"Exported **{len(selected_items)}** work items to Word!\n\n"
                                    f"{file_list}\n\n"
                                    f"Saved to:\n{folder_list}"
                                )
                with col_clear:
                    if st.button("🗑️ Clear Preview", use_container_width=True):
                        st.session_state.polarion_preview_items = None
                        st.rerun()

    elif load_mode == "Agile PLM":
        st.markdown("##### 🔩 Agile PLM Attachment Downloader")

        AGILE_DEFAULT_USER = os.getenv("AGILE_USERNAME", "")
        agile_user = st.text_input(
            "Agile Username",
            value=st.session_state.get("agile_username", AGILE_DEFAULT_USER),
            key="agile_username_input",
        )
        agile_pwd = st.text_input(
            "Agile Password",
            type="password",
            key="agile_password_input",
            help="Your Agile PLM password — never stored or logged.",
        )

        # ---- MEIC Forms Quick-Select (only shown when SHOW_MEIC_FORMS=true in .env) ----
        _MEIC_FORMS = [
            ("QS00004175", "MEIC PM checklist for Oxygen cylinders"),
            ("QD09058",    "MEIC ESD MAT verification checklist"),
            ("QD09071",    "MEIC ESD CHAIR verification checklist"),
            ("QD08918",    "MEIC ESD Wriststrap checklist"),
            ("QS00027626", "MEIC calibration incoming inspection"),
            ("QD09618",    "Calibration Monthly due run report"),
            ("QD08956",    "MEIC electrical PM checklist"),
            ("QD09315",    "Air compressor PM checklist"),
            ("QD08919",    "Instron PM checklist"),
            ("QD09103",    "OGP PM checklist"),
            ("QS00007652", "3D Printer PM checklist"),
            ("QD08922",    "Climatic Chamber PM checklist"),
            ("QD09341",    "Frequency convertors PM checklist"),
            ("QS00011103", "Gas Monitors PM checklist"),
            ("QS00012515", "MEIC deviation request form"),
            ("QS00025596", "PPE Inventory"),
            ("QS00011055", "Lab checklist"),
            ("QS00012634", "Chemical Inventory"),
            ("QD09022",    "MEIC Laboratory Service Request"),
            ("QD08914",    "MEIC ESD Floor mat verification form"),
            ("QD09096",    "MEIC Earth Pit Resistance measurement"),
            ("QS00026324", "MEIC Touch Me Pad Verification form"),
            ("QS00026683", "MEIC PM check list for Mark-10 Motorized test stand"),
            ("QS00028804", "MEIC breakdown issue form"),
        ]
        _meic_doc_prefill = ""
        if os.getenv("SHOW_MEIC_FORMS", "").strip().lower() == "true":
            _meic_options = ["-- Select a form (optional) --"] + [
                f"{code}  —  {desc}" for code, desc in _MEIC_FORMS
            ]
            _meic_sel = st.selectbox(
                "Quick-select MEIC Form/Checklist",
                options=_meic_options,
                key="meic_form_select",
                help="Select a form to auto-fill the document number below.",
            )
            if _meic_sel and _meic_sel != "-- Select a form (optional) --":
                _meic_doc_prefill = _meic_sel.split("  —  ")[0].strip()
                st.session_state["agile_docs_input"] = _meic_doc_prefill

        agile_docs_raw = st.text_input(
            "Document Number(s)",
            placeholder="e.g. RE00087740  or  RE00087740 RE00556637",
            help="Space- or comma-separated Agile PLM document numbers.",
            key="agile_docs_input",
        )
        agile_load_files = st.checkbox(
            "Load downloaded files into chat context",
            value=True,
            key="agile_load_files",
            help="After download, automatically load the documents so you can ask questions about them.",
        )

        if st.button("⬇️ Download Attachments", use_container_width=True, type="primary", key="agile_download_btn"):
            _doc_nums = [d.strip().upper() for d in agile_docs_raw.replace(",", " ").split() if d.strip()]
            if not agile_user.strip():
                st.error("Please enter your Agile username.")
            elif not agile_pwd.strip():
                st.error("Please enter your Agile password.")
            elif not _doc_nums:
                st.error("Please enter at least one document number.")
            else:
                st.session_state.agile_username = agile_user.strip()
                st.session_state.agile_docs_raw = agile_docs_raw.strip()

                # Collect log lines from the background thread — Streamlit UI
                # can only be updated from the main thread, so we update after
                # the download completes.
                _log_lines = []
                _status_box = st.empty()

                def _agile_log(msg):
                    _log_lines.append(msg)

                try:
                    from agile_recorded_new import download_attachments as _agile_download
                    from pathlib import Path as _Path

                    _agile_out = _Path.home() / "Downloads" / "AgileDownloads"

                    with st.spinner("Connecting to Agile PLM… (browser window will open)"):
                        _results = _agile_download(
                            username=agile_user.strip(),
                            password=agile_pwd,
                            doc_numbers=_doc_nums,
                            out_root=_agile_out,
                            headless=False,  # GWT requires real browser rendering
                            log_fn=_agile_log,
                        )

                    # Display collected log lines now that we're back on the main thread
                    if _log_lines:
                        _status_box.code("\n".join(_log_lines), language="")

                    saved   = _results.get("saved", [])
                    skipped = _results.get("skipped", [])
                    errors  = _results.get("errors", [])

                    if saved:
                        st.success(f"✅ Downloaded **{len(saved)}** file(s)")
                        for s in saved:
                            st.caption(f"📄 `{os.path.basename(s['file'])}`  ← {s['doc']}")
                            # Allow user to download the file directly to their browser
                            try:
                                with open(s["file"], "rb") as _dl_f:
                                    _dl_bytes = _dl_f.read()
                                st.download_button(
                                    label=f"⬇️ Save to my PC: {os.path.basename(s['file'])}",
                                    data=_dl_bytes,
                                    file_name=os.path.basename(s["file"]),
                                    key=f"dl_{s['file']}",
                                    use_container_width=True,
                                )
                            except Exception:
                                pass
                        # Store saved paths in session for the Doc Sign shortcut
                        st.session_state["agile_last_saved"] = [s["file"] for s in saved]

                    if skipped:
                        st.warning(f"⏭ Skipped **{len(skipped)}** blocked file(s) (.exe):")
                        for sk in skipped:
                            st.caption(f"• {sk['file']}")

                    if errors:
                        for e in errors:
                            st.error(f"❌ {e['doc']}: {e['msg']}")

                    # Load downloaded files into chat context
                    if agile_load_files and saved:
                        _corpus = []
                        for s in saved:
                            _fpath = s["file"]
                            try:
                                _ext = os.path.splitext(_fpath)[1].lower()
                                _content = ""
                                if _ext in (".docx",):
                                    from docx import Document as _DocxDoc
                                    _d = _DocxDoc(_fpath)
                                    _content = "\n".join(p.text for p in _d.paragraphs)
                                elif _ext == ".pdf":
                                    _content = extract_text_from_pdf_path(_fpath)
                                elif _ext in (".xlsx", ".xls"):
                                    _wb = openpyxl.load_workbook(_fpath, data_only=True)
                                    _rows = []
                                    for _ws in _wb.worksheets:
                                        for _row in _ws.iter_rows(values_only=True):
                                            _rows.append("\t".join(str(c) if c is not None else "" for c in _row))
                                    _content = "\n".join(_rows)
                                elif _ext in (".txt", ".csv", ".xml"):
                                    with open(_fpath, encoding="utf-8", errors="replace") as _f:
                                        _content = _f.read()
                                if _content.strip():
                                    _corpus.append({"name": os.path.basename(_fpath), "path": _fpath, "content": _content})
                            except Exception as _ex:
                                st.warning(f"Could not read {os.path.basename(_fpath)}: {_ex}")

                        if _corpus:
                            _combined = "\n\n".join(
                                f"=== {e['name']} ===\n{e['content']}" for e in _corpus
                            )
                            st.session_state.doc_text = _combined
                            st.session_state.image_base64 = None
                            st.session_state.image_mime = None
                            st.session_state.folder_images = []
                            set_session_corpus_entries(_corpus)
                            st.session_state.chat_history = []
                            st.info(f"💬 Loaded **{len(_corpus)}** file(s) into chat context — ask questions below!")

                except Exception as _ex:
                    st.error(f"Download failed: {_ex}")
                    import traceback
                    st.code(traceback.format_exc(), language="python")

        st.caption(
            "Files are saved to `~/Downloads/AgileDownloads/<DocNumber>/`. "
            "Priority order: .doc/.docx → .pdf → .xls → .zip. .exe files are blocked."
        )

        st.markdown("---")
        # ---- Open Last Agile Doc ----
        _last_saved = st.session_state.get("agile_last_saved", [])
        if _last_saved:
            st.markdown("**📂 Open Last Agile Doc**")
            for _lpath in _last_saved:
                if os.path.isfile(_lpath):
                    try:
                        with open(_lpath, "rb") as _lf:
                            _lbytes = _lf.read()
                        st.download_button(
                            label=f"📥 {os.path.basename(_lpath)}",
                            data=_lbytes,
                            file_name=os.path.basename(_lpath),
                            key=f"last_{_lpath}",
                            use_container_width=True,
                        )
                    except Exception:
                        st.caption(f"`{_lpath}`")
        else:
            st.button("📂 Open Last Agile Doc", disabled=True, use_container_width=True,
                      help="Download an Agile document first — files will appear here.")

        # ---- Doc Sign shortcut ----
        st.link_button(
            "✍️ Doc Sign (DocuSign)",
            url="https://account.docusign.com",
            use_container_width=True,
        )

    st.divider()

    with st.expander("🤖 Agent Catalog", expanded=False):
        st.caption("Automatic chat routing runs only on explicit workflow requests. Other questions use Document Q&A.")
        _agent_rows = [
            {
                "Agent": agent["name"],
                "Routing": agent["routing"],
                "Evidence": agent.get("evidence", "See its existing sidebar controls"),
            }
            for agent in load_agent_catalog()
        ]
        st.dataframe(pd.DataFrame(_agent_rows), hide_index=True, width="stretch")
        st.caption("Workflows requiring source selection or explicit consent remain in their guided controls.")

    st.divider()
    with st.expander("📚 Catalog Workflow: Requirement Coverage Review", expanded=False):
        _catalog_root = get_catalog_root()
        _coverage_available = is_workflow_available(CATALOG_COVERAGE_WORKFLOW_ID, _catalog_root)
        if _coverage_available:
            st.caption(f"Connected catalog: {_catalog_root}")
        else:
            st.warning(f"Catalog workflow files not found under {_catalog_root}")
        st.caption("Analyze selected, already-loaded evidence only. This action does not fetch or update Polarion.")
        _coverage_source_entries = st.session_state.get("corpus_entries", []) or []
        if not _coverage_source_entries and st.session_state.get("doc_text"):
            _coverage_source_entries = [{"name": "Loaded context", "content": st.session_state.doc_text}]
        _coverage_source_options = {
            f"{index + 1}. {entry.get('name') or f'Source {index + 1}'}": entry
            for index, entry in enumerate(_coverage_source_entries)
        }
        _coverage_option_labels = list(_coverage_source_options)
        if st.session_state.get("_catalog_coverage_option_labels") != _coverage_option_labels:
            st.session_state["catalog_coverage_sources"] = _coverage_option_labels
            st.session_state["_catalog_coverage_option_labels"] = _coverage_option_labels
        if _coverage_option_labels:
            _coverage_selected_sources = st.multiselect(
                "Evidence sources",
                options=_coverage_option_labels,
                default=_coverage_option_labels,
                key="catalog_coverage_sources",
                help="Select the loaded requirement, specification, or test evidence for this review.",
            )
        else:
            _coverage_selected_sources = []
            st.info("No evidence is loaded. Load Polarion work items and click Load Selected, then return here.")
        coverage_requirement_id = st.text_input(
            "Requirement / Polarion ID (optional)", key="catalog_coverage_requirement_id"
        )
        coverage_product_version = st.text_input(
            "Product / software version", key="catalog_coverage_product_version"
        )
        coverage_review_scope = st.text_input(
            "Review scope", value="ManoScan Endoscopy", key="catalog_coverage_scope"
        )
        coverage_review_clicked = st.button(
            "🔍 Run Requirement Coverage Review",
            key="catalog_coverage_review_btn",
            type="primary",
            use_container_width=True,
            disabled=not _coverage_available or not _coverage_selected_sources,
        )

    st.divider()
    with st.expander("📚 Catalog Workflow: Functional Specification Generator", expanded=False):
        _catalog_root = get_catalog_root()
        _spec_available = is_workflow_available(FUNCTIONAL_SPEC_WORKFLOW_ID, _catalog_root)
        if _spec_available:
            st.caption(f"Connected catalog: {_catalog_root}")
        else:
            st.warning(f"Functional specification guidance not found under {_catalog_root}")
        st.caption("Create a source-cited functional specification draft from loaded documents or Polarion evidence.")
        _spec_source_entries = st.session_state.get("corpus_entries", []) or []
        if not _spec_source_entries and st.session_state.get("doc_text"):
            _spec_source_entries = [{"name": "Loaded context", "content": st.session_state.doc_text}]
        _spec_source_options = {
            f"{index + 1}. {entry.get('name') or f'Source {index + 1}'}": entry
            for index, entry in enumerate(_spec_source_entries)
        }
        _spec_option_labels = list(_spec_source_options)
        if st.session_state.get("_catalog_spec_option_labels") != _spec_option_labels:
            st.session_state["catalog_spec_sources"] = _spec_option_labels
            st.session_state["_catalog_spec_option_labels"] = _spec_option_labels
        if _spec_option_labels:
            _spec_selected_sources = st.multiselect(
                "Specification evidence sources",
                options=_spec_option_labels,
                default=_spec_option_labels,
                key="catalog_spec_sources",
                help="Select the loaded documents or Polarion items to use as specification evidence.",
            )
        else:
            _spec_selected_sources = []
            st.info("No evidence is loaded. Upload documents, scan a folder, or load Polarion items first.")
        spec_title = st.text_input("Specification title / feature", key="catalog_spec_title")
        spec_product_version = st.text_input("Product / software version", key="catalog_spec_product_version")
        spec_audience = st.selectbox(
            "Intended audience",
            options=("Cross-functional", "Product / Business", "Engineering", "Verification & Validation", "Executive review"),
            key="catalog_spec_audience",
        )
        spec_focus = st.text_area(
            "Focus or additional context",
            key="catalog_spec_focus",
            height=90,
        )
        spec_generator_clicked = st.button(
            "✨ Generate Functional Specification Draft",
            key="catalog_spec_generator_btn",
            type="primary",
            use_container_width=True,
            disabled=not _spec_available or not _spec_selected_sources,
        )

    st.divider()
    with st.expander("📚 Catalog Workflow: Test Failure Triage", expanded=False):
        _catalog_root = get_catalog_root()
        _triage_available = is_workflow_available(TEST_FAILURE_TRIAGE_WORKFLOW_ID, _catalog_root)
        if _triage_available:
            st.caption(f"Connected catalog: {_catalog_root}")
        else:
            st.warning(f"Test Failure Triage guidance not found under {_catalog_root}")
        st.caption("Compare uploaded run artifacts and selected logs. This is advisory; it never reruns pipelines, changes gates, mutes tests, or merges changes.")
        _triage_source_entries = st.session_state.get("corpus_entries", []) or []
        if not _triage_source_entries and st.session_state.get("doc_text"):
            _triage_source_entries = [{"name": "Loaded context", "content": st.session_state.doc_text}]
        _triage_source_options = {
            f"{index + 1}. {entry.get('name') or f'Source {index + 1}'}": entry
            for index, entry in enumerate(_triage_source_entries)
        }
        _triage_option_labels = list(_triage_source_options)
        if st.session_state.get("_catalog_triage_option_labels") != _triage_option_labels:
            st.session_state["catalog_triage_sources"] = _triage_option_labels
            st.session_state["_catalog_triage_option_labels"] = _triage_option_labels
        if _triage_option_labels:
            _triage_selected_sources = st.multiselect(
                "Failure log evidence sources",
                options=_triage_option_labels,
                default=_triage_option_labels,
                key="catalog_triage_sources",
                help="Select uploaded or loaded build/test logs for analysis.",
            )
        else:
            _triage_selected_sources = []
            st.info("No evidence is loaded. Upload or scan pipeline/build logs first.")
        _triage_run_uploads = st.file_uploader(
            "CI run artifacts (JUnit XML, VSTest TRX, or text logs)",
            type=["xml", "trx", "txt", "log"],
            accept_multiple_files=True,
            key="catalog_triage_run_uploads",
            help="Upload one artifact per pipeline run. XML/TRX test outcomes are parsed locally; text logs are scanned for test outcomes and failure evidence.",
        )
        triage_pipeline_id = st.text_input("Pipeline / build ID (optional)", key="catalog_triage_pipeline_id")
        triage_pipeline_type = st.selectbox(
            "Pipeline type",
            options=("Not specified", "Sanity", "Regression", "End-to-end", "Other"),
            key="catalog_triage_pipeline_type",
        )
        triage_pipeline_stage = st.text_input(
            "Pipeline stage (optional)",
            key="catalog_triage_pipeline_stage",
            help="Applied to uploaded artifacts unless the report contains a stage label.",
        )
        triage_run_history = st.text_area(
            "Recent run history or context (optional)",
            key="catalog_triage_run_history",
            height=80,
        )
        triage_clicked = st.button(
            "🔍 Analyze CI Runs",
            key="catalog_test_failure_triage_btn",
            type="primary",
            use_container_width=True,
            disabled=not _triage_available or not (_triage_selected_sources or _triage_run_uploads),
        )

    st.divider()
    with st.expander("📊 Catalog Workflow: Data Analytics & Power BI Prep", expanded=False):
        _catalog_root = get_catalog_root()
        _analytics_available = is_workflow_available(DATA_ANALYTICS_WORKFLOW_ID, _catalog_root)
        if _analytics_available:
            st.caption(f"Connected catalog: {_catalog_root}")
        else:
            st.warning(f"Data analytics guidance not found under {_catalog_root}")
        st.caption(
            "Profiling creates a local HTML dashboard preview. A separate consented action creates the Power BI model/dashboard brief. "
            "Neither action creates a .pbix or publishes to Power BI."
        )
        st.caption(
            f"Local limits: {MAX_WORKBOOK_BYTES // (1024 * 1024)} MB, "
            f"{MAX_ROWS_PER_SHEET:,} rows/sheet, {MAX_TOTAL_CELLS:,} cells, "
            f"{MAX_SHEETS_PER_ANALYSIS} sheets, {MAX_COLUMNS_PER_SHEET} columns/sheet."
        )
        analytics_file = st.file_uploader(
            "Workbook or CSV",
            type=["xlsx", "xls", "xlsm", "csv"],
            key="data_analytics_upload",
            help="Choose a workbook for local profiling. The source file is not modified.",
        )
        analytics_file_bytes = analytics_file.getvalue() if analytics_file is not None else None
        analytics_sheet_names = []
        analytics_selected_sheets = []
        analytics_profile_clicked = False
        analytics_clicked = False
        if analytics_file is not None and analytics_file_bytes is not None:
            analytics_file_digest = hashlib.sha256(analytics_file_bytes).hexdigest()
            if st.session_state.get("_data_analytics_file_digest") != analytics_file_digest:
                st.session_state["_data_analytics_file_digest"] = analytics_file_digest
                st.session_state.pop("data_analytics_profile", None)
                st.session_state.pop("data_analytics_prep_package", None)
                st.session_state.pop("data_analytics_dashboard_html", None)
                st.session_state["data_analytics_source_bytes"] = analytics_file_bytes
                st.session_state["data_analytics_gpt_consent"] = False
            try:
                analytics_sheet_names = list_workbook_sheets(analytics_file.name, analytics_file_bytes)
            except Exception as error:
                st.error(f"Could not inspect workbook: {error}")
            _analytics_sheet_options = analytics_sheet_names[:MAX_SHEETS_PER_ANALYSIS]
            if st.session_state.get("_data_analytics_sheet_options") != _analytics_sheet_options:
                st.session_state["data_analytics_selected_sheets"] = list(_analytics_sheet_options)
                st.session_state["_data_analytics_sheet_options"] = list(_analytics_sheet_options)
            if analytics_sheet_names:
                if len(analytics_sheet_names) > MAX_SHEETS_PER_ANALYSIS:
                    st.warning(
                        f"Workbook has {len(analytics_sheet_names)} sheets; select up to "
                        f"{MAX_SHEETS_PER_ANALYSIS} to profile."
                    )
                analytics_selected_sheets = st.multiselect(
                    "Worksheets to profile",
                    options=_analytics_sheet_options,
                    default=_analytics_sheet_options,
                    key="data_analytics_selected_sheets",
                )
            analytics_profile_clicked = st.button(
                "Profile & Build HTML Dashboard",
                key="data_analytics_profile_btn",
                disabled=not _analytics_available or not analytics_selected_sheets,
                use_container_width=True,
            )
            if analytics_profile_clicked:
                with st.spinner("Profiling selected worksheets locally..."):
                    try:
                        st.session_state["data_analytics_profile"] = profile_workbook(
                            analytics_file.name,
                            analytics_file_bytes,
                            analytics_selected_sheets,
                        )
                        st.session_state["data_analytics_dashboard_html"] = build_workbook_dashboard_html(
                            analytics_file.name,
                            analytics_file_bytes,
                            analytics_selected_sheets,
                        )
                        st.session_state["data_analytics_profiled_sheets"] = list(analytics_selected_sheets)
                        st.session_state["data_analytics_source_bytes"] = analytics_file_bytes
                        st.session_state["data_analytics_source_filename"] = analytics_file.name
                        st.session_state["data_analytics_dashboard_digest"] = analytics_file_digest
                        st.session_state["data_analytics_dashboard_sheets"] = list(analytics_selected_sheets)
                        st.session_state["data_analytics_gpt_consent"] = False
                        st.session_state.pop("data_analytics_prep_package", None)
                    except Exception as error:
                        st.session_state.pop("data_analytics_profile", None)
                        st.session_state.pop("data_analytics_dashboard_html", None)
                        st.error(f"Workbook profiling failed: {error}")

            analytics_profile = st.session_state.get("data_analytics_profile")
            profile_is_current = (
                analytics_profile is not None
                and st.session_state.get("_data_analytics_file_digest") == analytics_file_digest
                and st.session_state.get("data_analytics_profiled_sheets") == list(analytics_selected_sheets)
            )
            if profile_is_current:
                st.success(
                    f"Profiled {analytics_profile['total_rows']:,} rows across "
                    f"{len(analytics_profile['sheets'])} worksheet(s)."
                )
                with st.expander("Local workbook profile", expanded=False):
                    for sheet_profile in analytics_profile["sheets"]:
                        st.markdown(
                            f"**{sheet_profile['sheet_name']}**: {sheet_profile['row_count']:,} rows, "
                            f"{sheet_profile['column_count']} columns, "
                            f"{sheet_profile['duplicate_row_count']:,} duplicate rows"
                        )
                        st.dataframe(
                            pd.DataFrame(profile_columns_for_display(sheet_profile["columns"])),
                            hide_index=True,
                            use_container_width=True,
                        )
                analytics_goal = st.text_area(
                    "Business question / analysis goal",
                    key="data_analytics_goal",
                    height=75,
                    placeholder="Example: Compare monthly sales by BU and product; highlight mix and growth.",
                )
                analytics_audience = st.selectbox(
                    "Dashboard audience",
                    options=("Executive", "Business unit leaders", "Sales / Marketing", "Finance", "Operations"),
                    key="data_analytics_audience",
                )
                analytics_consent = st.checkbox(
                    "I approve sending the workbook profile and bounded sample rows to the configured Medtronic GPT service.",
                    key="data_analytics_gpt_consent",
                )
                analytics_clicked = st.button(
                    "✨ Generate Power BI Model & Dashboard Brief",
                    key="data_analytics_generate_btn",
                    type="primary",
                    use_container_width=True,
                    disabled=not _analytics_available or not analytics_consent,
                )
            elif analytics_profile is not None:
                st.session_state.pop("data_analytics_dashboard_html", None)
                st.info("Worksheet selection changed. Profile the selected worksheets again before generating the brief.")
        else:
            st.info("Upload an .xlsx, .xls, .xlsm, or .csv file to begin.")

    st.divider()

    st.header("✅ V&V Analysis")
    st.caption("Load Design, Requirements & V&V Protocol documents, then click below.")
    vv_clicked = st.button("🔍 Run V&V Traceability Analysis", use_container_width=True, type="primary")

    st.divider()

    st.header("🔶 FO / Complaint Analysis")
    st.caption("Load Field Observations, Complaints, or Service Reports, then click below.")
    fo_clicked = st.button("🔍 Run FO / Complaint Analysis", use_container_width=True, type="primary")

    st.divider()

    st.header("📊 Log Categorization")
    st.caption("Load large marketing, sales, support, or quality logs to separate them into categories and trends.")
    log_clicked = st.button("🔍 Run Log Categorization Analysis", use_container_width=True, type="primary")

    st.divider()

    st.header("🖼 Image Verification")
    st.caption("Use loaded image evidence plus surrounding instructions to produce a pass/fail style verification review.")
    image_verify_clicked = st.button("🔍 Run Image Verification", use_container_width=True, type="primary")

    st.divider()

    st.header("📈 Structured Log Analysis")
    st.caption("Apply rule-based schema hints and anomaly detection before the final GPT summary.")
    structured_log_clicked = st.button("🔍 Run Structured Log Analysis", use_container_width=True, type="primary")

    st.divider()

    st.header("🧪 Polarion Test Draft")
    st.caption("Turn loaded Polarion work items into automation-ready draft outlines without generating final code.")
    polarion_draft_clicked = st.button("🔍 Run Polarion Test-Draft Assistance", use_container_width=True, type="primary")

    st.divider()

    st.header("🗺 Automation Roadmap")
    st.caption("Generate a staged roadmap toward MCP, Figma, and git / pull-request automation.")
    roadmap_clicked = st.button("🔍 Generate Automation Roadmap", use_container_width=True, type="primary")

    st.divider()

    st.header("🔗 SDLC BA & Test Pipeline")
    st.caption(
        "Load project docs (DOCX/PPTX) + Polarion work items, then run a combined "
        "requirements traceability matrix + Tricentis-compatible test outline generation. "
        "Tailored for Jira→Polarion→Tricentis SDLC workflows."
    )
    sdlc_ba_test_clicked = st.button("🔍 Run SDLC BA & Test Pipeline", use_container_width=True, type="primary")

    st.divider()

    st.header("🧩 Requirement Decomposition & Test Design")
    st.caption(
        "Paste or load a single high-level requirement. "
        "The AI will generate all sub-system requirements (SRS), a full GUI design spec "
        "for developers, and a comprehensive test case set with steps and expected results."
    )
    req_decomp_clicked = st.button("🔍 Decompose Requirement & Generate Tests", use_container_width=True, type="primary")

    st.divider()

    st.header("🧪 API Test Generator")
    st.caption(
        "Load an OpenAPI spec (JSON or YAML) — and optionally existing test files. "
        "The AI generates a complete test case plan + production-ready automation code "
        "covering happy path, boundary values, negative, and authorization scenarios."
    )
    api_test_gen_clicked = st.button("🔍 Generate API Test Cases & Code", use_container_width=True, type="primary")

    st.divider()
    st.header("📊 Usage Metrics")
    with st.expander("View statistics", expanded=False):
        _stats = get_usage_stats()
        _c1, _c2, _c3 = st.columns(3)
        with _c1:
            st.metric("Total Queries", _stats["total_interactions"])
        with _c2:
            st.metric("Today", _stats["today"])
        with _c3:
            st.metric("This Week", _stats["this_week"])
        if _stats["analysis_counts"]:
            st.markdown("**By analysis type:**")
            for _atype, _cnt in _stats["analysis_counts"]:
                st.text(f"  {_atype}: {_cnt}")
        _csv_data = export_log_as_csv()
        st.download_button(
            "📥 Export audit log CSV",
            data=_csv_data,
            file_name="audit_log_export.csv",
            mime="text/csv",
            use_container_width=True,
        )

    st.divider()

    st.header("🔑 Token Management")
    if st.button("Refresh API Token", use_container_width=True):
        ok, msg = refresh_api_token()
        if ok:
            st.success(msg)
        else:
            st.error(msg)

    st.divider()
    st.caption("Medtronic Quality ChatBot v2.0")
    st.caption("Supported: TXT, PDF, DOCX, PPTX, XLSX, XLS, PNG, JPG, BMP, TIFF, GIF, WEBP")

# ---- Main area ----
workspace = st.radio("Workspace", ["Chat & Analysis", "Document Review"], horizontal=True, key="nexus_workspace")
if workspace == "Document Review":
    render_document_review(extract_text, request_gpt_content, MODEL_NAME)
    st.stop()

col_doc, col_chat = st.columns([1, 2])

with col_doc:
    st.subheader("📄 Document Content")
    if st.session_state.doc_text:
        st.text_area(
            "Extracted text",
            value=st.session_state.doc_text,
            height=300,
            disabled=True,
            label_visibility="collapsed"
        )
    else:
        st.info("No file uploaded — GPT will answer from general knowledge. Upload a file for document-specific answers.")

with col_chat:
    st.subheader("💬 Chat")
    st.caption(
        f"Model memory: {format_memory_usage(st.session_state.chat_history, max_turns=CHAT_MEMORY_TURNS, char_budget=CHAT_MEMORY_CHAR_BUDGET)}"
    )

    # Display chat history
    chat_container = st.container(height=520)
    with chat_container:
        if not st.session_state.chat_history:
            st.caption("Your conversation will appear here. Ask any question — or upload a file for document-specific answers.")
        for msg in st.session_state.chat_history:
            if msg["role"] == "user":
                st.markdown(f'<div class="chat-user"><strong>🧑 You:</strong><br>{msg["content"]}</div>', unsafe_allow_html=True)
            else:
                st.markdown(f'<div class="chat-bot"><strong>🤖 GPT:</strong><br>{msg["content"]}</div>', unsafe_allow_html=True)

    if st.session_state.chat_history:
        st.caption("Export the full remembered conversation")
        conversation_docx = export_conversation_to_docx_bytes(st.session_state.chat_history, model_name=MODEL_NAME)
        conversation_xlsx = export_conversation_to_xlsx_bytes(st.session_state.chat_history, model_name=MODEL_NAME)
        conversation_pptx = export_conversation_to_pptx_bytes(st.session_state.chat_history, model_name=MODEL_NAME)
        conversation_name = os.path.splitext(build_export_filename("gpt_conversation", ".docx"))[0]

        col_conv_docx, col_conv_xlsx, col_conv_pptx = st.columns(3)
        with col_conv_docx:
            st.download_button(
                "Save Conversation DOCX",
                data=conversation_docx,
                file_name=f"{conversation_name}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
                key="download_conversation_docx",
            )
        with col_conv_xlsx:
            st.download_button(
                "Save Conversation XLSX",
                data=conversation_xlsx,
                file_name=f"{conversation_name}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="download_conversation_xlsx",
            )
        with col_conv_pptx:
            st.download_button(
                "Save Conversation PPTX",
                data=conversation_pptx,
                file_name=f"{conversation_name}.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                use_container_width=True,
                key="download_conversation_pptx",
            )

    latest_response, latest_question = get_last_assistant_exchange()
    if latest_response:
        st.caption("Export the latest GPT response")
        export_docx = export_response_to_docx_bytes(latest_response, question=latest_question, model_name=MODEL_NAME)
        export_xlsx = export_response_to_xlsx_bytes(latest_response, question=latest_question, model_name=MODEL_NAME)
        export_pptx = export_response_to_pptx_bytes(latest_response, question=latest_question, model_name=MODEL_NAME)
        export_name = os.path.splitext(build_export_filename("gpt_response", ".docx"))[0]

        col_docx, col_xlsx, col_pptx = st.columns(3)
        with col_docx:
            st.download_button(
                "Save as DOCX",
                data=export_docx,
                file_name=f"{export_name}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
                key="download_latest_docx",
            )
        with col_xlsx:
            st.download_button(
                "Save as XLSX",
                data=export_xlsx,
                file_name=f"{export_name}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="download_latest_xlsx",
            )
        with col_pptx:
            st.download_button(
                "Save as PPTX",
                data=export_pptx,
                file_name=f"{export_name}.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                use_container_width=True,
                key="download_latest_pptx",
            )

        if is_drawing_diff_response(latest_response):
            drawing_diff_docx = export_drawing_diff_report_to_docx_bytes(
                latest_response,
                question=latest_question,
                model_name=MODEL_NAME,
            )
            drawing_diff_name = os.path.splitext(build_export_filename("drawing_diff_report", ".docx"))[0]
            st.download_button(
                "Export Drawing Diff Report",
                data=drawing_diff_docx,
                file_name=f"{drawing_diff_name}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
                key="download_drawing_diff_docx",
            )

        if st.session_state.last_analysis_profile == "vv":
            st.caption("Need the stricter Excel-ready V&V traceability workbook? Click below only if you want it.")
            vv_traceability_xlsx = export_vv_traceability_to_xlsx_bytes(
                latest_response,
                question=latest_question,
                model_name=MODEL_NAME,
            )
            vv_export_name = os.path.splitext(build_export_filename("vv_traceability", ".xlsx"))[0]
            st.download_button(
                "Yes: Export V&V Traceability Workbook",
                data=vv_traceability_xlsx,
                file_name=f"{vv_export_name}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="download_vv_traceability_xlsx",
            )
        elif st.session_state.last_analysis_profile == "catalog_requirement_coverage":
            st.caption("Export the structured requirement and design coverage matrices.")
            try:
                coverage_matrix_xlsx = export_vv_traceability_to_xlsx_bytes(
                    latest_response,
                    question=latest_question,
                    model_name=MODEL_NAME,
                    export_type="Requirement Coverage Review Workbook",
                )
            except ValueError as error:
                st.warning(f"Coverage workbook unavailable: {error}")
            else:
                coverage_export_name = os.path.splitext(
                    build_export_filename("requirement_coverage_matrix", ".xlsx")
                )[0]
                st.download_button(
                    "Export Requirement Coverage Matrix",
                    data=coverage_matrix_xlsx,
                    file_name=f"{coverage_export_name}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="download_requirement_coverage_xlsx",
                )
        elif (
            st.session_state.last_analysis_profile == "catalog_data_analytics"
            and st.session_state.get("data_analytics_prep_package")
        ):
            source_stem = os.path.splitext(
                os.path.basename(st.session_state.get("data_analytics_source_filename", "workbook"))
            )[0]
            st.caption("The Power BI handoff contains the unchanged source workbook, local data profile, and draft model/dashboard brief.")
            st.download_button(
                "Download Power BI Prep Package (.zip)",
                data=st.session_state["data_analytics_prep_package"],
                file_name=f"{source_stem}_powerbi_prep.zip",
                mime="application/zip",
                use_container_width=True,
                key="download_powerbi_prep_package",
            )

    dashboard_html = st.session_state.get("data_analytics_dashboard_html")
    if (
        dashboard_html
        and st.session_state.get("data_analytics_dashboard_digest") == st.session_state.get("_data_analytics_file_digest")
        and st.session_state.get("data_analytics_dashboard_sheets") == st.session_state.get("data_analytics_profiled_sheets")
    ):
        st.subheader("📊 HTML Dashboard Preview")
        dashboard_filename = os.path.splitext(
            os.path.basename(st.session_state.get("data_analytics_source_filename", "workbook"))
        )[0] + "_dashboard.html"
        st.download_button(
            "Download HTML Dashboard",
            data=dashboard_html,
            file_name=dashboard_filename,
            mime="text/html",
            key="download_data_analytics_dashboard_html",
        )
        st.components.v1.html(dashboard_html, height=900, scrolling=True)

    st.caption(
        "ManoScan, ManoView, EndoFLIP and Bravo questions search the selected Polarion project. "
        "General questions use MedtronicGPT. Include the product name or explicitly ask to search Polarion for ambiguous questions."
    )
    question, clear = render_voice_composer(
        latest_response=latest_response,
        revision=len(st.session_state.chat_history),
    )
    submitted = bool(question)

    if submitted and question:
        def query_polarion_chat(project_id, query, max_items):
            client, session_id, error = _polarion_soap_login(st.session_state.polarion_search_url)
            if error:
                return None, error
            return _polarion_query_workitems(client, session_id, project_id, query, max_items=max_items)

        source = route_chat_source(question, st.session_state.polarion_project, st.session_state.chat_history)
        handler = "Polarion Search" if source == "polarion" else "MedtronicGPT"
        with st.spinner("Searching Polarion..." if source == "polarion" else "Asking MedtronicGPT..."):
            try:
                if source == "polarion":
                    ok, answer = search_polarion_chat(question, st.session_state.polarion_project, query_polarion_chat,
                                                      base_url=st.session_state.polarion_search_url)
                else:
                    general_history = [message for message in st.session_state.chat_history if message.get("source") == "gpt"]
                    ok, answer = send_to_gpt(question, "", None, None, [], chat_history=general_history)
            except Exception as error:
                ok, answer = False, str(error)
        answer = f"**Handled by: {handler}**\n\n{answer}"
        st.session_state.last_analysis_profile = None
        st.session_state.chat_history.append({"role": "user", "content": question, "source": source})
        if ok:
            st.session_state.chat_history.append({"role": "assistant", "content": answer, "source": source})
            log_interaction(
                question=question,
                answer=answer,
                source_files=[f"Polarion {st.session_state.polarion_project.strip()}"] if source == "polarion" else [],
                model_name="Polarion SOAP" if source == "polarion" else MODEL_NAME,
                analysis_type="polarion_search" if source == "polarion" else "general_chat",
                session_id=st.session_state.get("session_id", ""),
            )
        else:
            st.session_state.chat_history.append({"role": "assistant", "content": f"❌ Error: {answer}", "source": source})
        st.rerun()

    if clear:
        st.session_state.chat_history = []
        st.session_state.last_analysis_profile = None
        st.rerun()

    # V&V Analysis button handler (from sidebar)
    if vv_clicked:
        if not st.session_state.doc_text:
            st.error("❌ No documents loaded. Please scan a folder or SharePoint site containing "
                     "Design Document, Requirements Document, and V&V Protocol first.")
        else:
            with st.spinner("🔍 Running V&V Traceability Analysis... (this may take a minute)"):
                try:
                    assistant_content = run_specialized_analysis("vv", st.session_state.doc_text, st.empty())
                    st.session_state.last_analysis_profile = "vv"
                except Exception as e:
                    st.session_state.last_analysis_profile = None
                    assistant_content = f"❌ Error: {e}"
                st.session_state.chat_history.append({"role": "user", "content": "🔍 V&V Traceability Analysis Request"})
                st.session_state.chat_history.append({"role": "assistant", "content": assistant_content})
                log_interaction(
                    question="[Analysis] V&V Traceability",
                    answer=assistant_content,
                    source_files=[e["name"] for e in st.session_state.get("corpus_entries", [])],
                    model_name=MODEL_NAME,
                    analysis_type="vv",
                    session_id=st.session_state.get("session_id", ""),
                )
            st.rerun()

    # FO Analysis button handler (from sidebar)
    if fo_clicked:
        if not st.session_state.doc_text:
            st.error("❌ No documents loaded. Please scan a folder or SharePoint site containing "
                     "Field Observations, Customer Complaints, or Service Reports first.")
        else:
            with st.spinner("🔍 Analyzing Field Observations / Complaints... (this may take a minute)"):
                try:
                    assistant_content = run_specialized_analysis("fo", st.session_state.doc_text, st.empty())
                    st.session_state.last_analysis_profile = "fo"
                except Exception as e:
                    st.session_state.last_analysis_profile = None
                    assistant_content = f"❌ Error: {e}"
                st.session_state.chat_history.append({"role": "user", "content": "🔍 Field Observation / Complaint Analysis Request"})
                st.session_state.chat_history.append({"role": "assistant", "content": assistant_content})
                log_interaction(
                    question="[Analysis] Field Observation / Complaint",
                    answer=assistant_content,
                    source_files=[e["name"] for e in st.session_state.get("corpus_entries", [])],
                    model_name=MODEL_NAME,
                    analysis_type="fo",
                    session_id=st.session_state.get("session_id", ""),
                )
            st.rerun()

    if log_clicked:
        if not st.session_state.doc_text:
            st.error("❌ No documents loaded. Please scan a folder or upload logs, notes, or observation records first.")
        else:
            with st.spinner("🔍 Categorizing large logs and records... (this may take a minute)"):
                try:
                    assistant_content = run_specialized_analysis("logs", st.session_state.doc_text, st.empty())
                    st.session_state.last_analysis_profile = "logs"
                except Exception as e:
                    st.session_state.last_analysis_profile = None
                    assistant_content = f"❌ Error: {e}"
                st.session_state.chat_history.append({"role": "user", "content": "🔍 Log Categorization Analysis Request"})
                st.session_state.chat_history.append({"role": "assistant", "content": assistant_content})
                log_interaction(
                    question="[Analysis] Log Categorization",
                    answer=assistant_content,
                    source_files=[e["name"] for e in st.session_state.get("corpus_entries", [])],
                    model_name=MODEL_NAME,
                    analysis_type="logs",
                    session_id=st.session_state.get("session_id", ""),
                )
            st.rerun()

    if image_verify_clicked:
        image_entries = []
        if st.session_state.folder_images:
            image_entries = st.session_state.folder_images
        elif st.session_state.image_base64:
            image_entries = [{
                "name": "Loaded image",
                "base64": st.session_state.image_base64,
                "mime": st.session_state.image_mime or "image/jpeg",
            }]

        if not image_entries:
            st.error("❌ No image evidence is loaded. Upload an image or scan a folder / SharePoint location containing images first.")
        else:
            source_names = get_visual_source_names(
                image_entries,
                fallback_names=[entry.get("name", "").strip() for entry in st.session_state.get("corpus_entries", []) if entry.get("name", "").strip()],
            )
            use_drawing_comparison = len(source_names) == 2
            with st.spinner("🔍 Verifying image evidence... (this may take a minute)"):
                try:
                    if use_drawing_comparison:
                        assistant_content = request_gpt_content(
                            build_drawing_comparison_messages(
                                st.session_state.doc_text,
                                image_entries,
                                source_names=source_names,
                            )
                        )
                    else:
                        assistant_content = request_gpt_content(
                            build_image_verification_messages(st.session_state.doc_text, image_entries)
                        )
                    st.session_state.last_analysis_profile = "image_verify"
                except Exception as e:
                    st.session_state.last_analysis_profile = None
                    assistant_content = f"❌ Error: {e}"
                st.session_state.chat_history.append({
                    "role": "user",
                    "content": DRAWING_COMPARISON_QUESTION if use_drawing_comparison else IMAGE_VERIFICATION_QUESTION,
                })
                st.session_state.chat_history.append({"role": "assistant", "content": assistant_content})
                log_interaction(
                    question="[Analysis] Drawing Comparison" if use_drawing_comparison else "[Analysis] Image Verification",
                    answer=assistant_content,
                    source_files=[e["name"] for e in st.session_state.get("corpus_entries", [])],
                    model_name=MODEL_NAME,
                    analysis_type="image_verify",
                    session_id=st.session_state.get("session_id", ""),
                )
            st.rerun()

    if structured_log_clicked:
        if not st.session_state.doc_text:
            st.error("❌ No logs loaded. Upload or scan logs, traces, or issue records first.")
        else:
            with st.spinner("🔍 Running structured log analysis... (this may take a minute)"):
                try:
                    assistant_content = run_specialized_analysis(
                        "structured_logs",
                        st.session_state.doc_text,
                        st.empty(),
                        prepare_document=prepare_structured_log_corpus,
                    )
                    st.session_state.last_analysis_profile = "structured_logs"
                except Exception as e:
                    st.session_state.last_analysis_profile = None
                    assistant_content = f"❌ Error: {e}"
                st.session_state.chat_history.append({"role": "user", "content": STRUCTURED_LOG_QUESTION})
                st.session_state.chat_history.append({"role": "assistant", "content": assistant_content})
                log_interaction(
                    question="[Analysis] Structured Log",
                    answer=assistant_content,
                    source_files=[e["name"] for e in st.session_state.get("corpus_entries", [])],
                    model_name=MODEL_NAME,
                    analysis_type="structured_logs",
                    session_id=st.session_state.get("session_id", ""),
                )
            st.rerun()

    if polarion_draft_clicked:
        if not st.session_state.doc_text:
            st.error("❌ No Polarion or test content is loaded. Load Polarion work items first.")
        else:
            with st.spinner("🔍 Drafting automation-ready outlines from Polarion content... (this may take a minute)"):
                try:
                    assistant_content = run_specialized_analysis(
                        "polarion_draft",
                        st.session_state.doc_text,
                        st.empty(),
                        prepare_document=prepare_polarion_test_draft_corpus,
                    )
                    st.session_state.last_analysis_profile = "polarion_draft"
                except Exception as e:
                    st.session_state.last_analysis_profile = None
                    assistant_content = f"❌ Error: {e}"
                st.session_state.chat_history.append({"role": "user", "content": POLARION_DRAFT_QUESTION})
                st.session_state.chat_history.append({"role": "assistant", "content": assistant_content})
                log_interaction(
                    question="[Analysis] Polarion Test Draft",
                    answer=assistant_content,
                    source_files=[e["name"] for e in st.session_state.get("corpus_entries", [])],
                    model_name=MODEL_NAME,
                    analysis_type="polarion_draft",
                    session_id=st.session_state.get("session_id", ""),
                )
            st.rerun()

    if coverage_review_clicked:
        selected_coverage_entries = [
            _coverage_source_options[label]
            for label in _coverage_selected_sources
            if label in _coverage_source_options
        ]
        if not selected_coverage_entries:
            st.error("Load or select requirement, specification, or test evidence before running this review.")
        else:
            with st.spinner("🔍 Reviewing requirement coverage from loaded evidence..."):
                try:
                    coverage_messages = build_requirement_coverage_messages(
                        coverage_requirement_id,
                        coverage_product_version,
                        coverage_review_scope,
                        selected_coverage_entries,
                        catalog_root=_catalog_root,
                    )
                    assistant_content = request_gpt_content(coverage_messages)
                    st.session_state.last_analysis_profile = "catalog_requirement_coverage"
                except Exception as e:
                    st.session_state.last_analysis_profile = None
                    assistant_content = f"❌ Error: {e}"
                review_label = coverage_requirement_id.strip() or "loaded evidence"
                review_question = f"[Catalog] Requirement Coverage Review: {review_label}"
                st.session_state.chat_history.append({"role": "user", "content": review_question})
                st.session_state.chat_history.append({"role": "assistant", "content": assistant_content})
                log_interaction(
                    question=review_question,
                    answer=assistant_content,
                    source_files=[entry.get("name", "") for entry in selected_coverage_entries],
                    model_name=MODEL_NAME,
                    analysis_type="catalog_requirement_coverage",
                    session_id=st.session_state.get("session_id", ""),
                )
            st.rerun()

    if spec_generator_clicked:
        selected_spec_entries = [
            _spec_source_options[label]
            for label in _spec_selected_sources
            if label in _spec_source_options
        ]
        if not selected_spec_entries:
            st.error("Load or select source documents before generating a specification.")
        else:
            with st.spinner("✨ Building a source-grounded functional specification draft..."):
                try:
                    spec_messages = build_functional_spec_messages(
                        spec_title,
                        spec_product_version,
                        spec_audience,
                        spec_focus,
                        selected_spec_entries,
                        catalog_root=_catalog_root,
                    )
                    assistant_content = request_gpt_content(spec_messages)
                    st.session_state.last_analysis_profile = "catalog_functional_spec"
                except Exception as e:
                    st.session_state.last_analysis_profile = None
                    assistant_content = f"❌ Error: {e}"
                spec_label = spec_title.strip() or "loaded source evidence"
                spec_question = f"[Catalog] Functional Specification Draft: {spec_label}"
                st.session_state.chat_history.append({"role": "user", "content": spec_question})
                st.session_state.chat_history.append({"role": "assistant", "content": assistant_content})
                log_interaction(
                    question=spec_question,
                    answer=assistant_content,
                    source_files=[entry.get("name", "") for entry in selected_spec_entries],
                    model_name=MODEL_NAME,
                    analysis_type="catalog_functional_spec",
                    session_id=st.session_state.get("session_id", ""),
                )
            st.rerun()

    if triage_clicked:
        selected_triage_entries = [
            _triage_source_options[label]
            for label in _triage_selected_sources
            if label in _triage_source_options
        ]
        for run_number, uploaded_run in enumerate(_triage_run_uploads or [], start=1):
            selected_triage_entries.append({
                "name": f"Uploaded run {run_number}: {uploaded_run.name}",
                "content": uploaded_run.getvalue().decode("utf-8-sig", errors="replace"),
            })
        if not selected_triage_entries:
            st.error("Upload CI run artifacts or load and select pipeline/build evidence first.")
        else:
            with st.spinner("🔍 Comparing runs and grouping evidence-backed failures..."):
                try:
                    triage_messages = build_test_failure_triage_messages(
                        triage_pipeline_id,
                        triage_pipeline_type,
                        triage_run_history,
                        selected_triage_entries,
                        catalog_root=_catalog_root,
                        pipeline_stage=triage_pipeline_stage,
                    )
                    assistant_content = request_gpt_content(triage_messages)
                    st.session_state.last_analysis_profile = "catalog_test_failure_triage"
                except Exception as e:
                    st.session_state.last_analysis_profile = None
                    assistant_content = f"❌ Error: {e}"
                triage_label = triage_pipeline_id.strip() or "uploaded logs"
                triage_question = f"[Catalog] Test Failure Triage: {triage_label}"
                st.session_state.chat_history.append({"role": "user", "content": triage_question})
                st.session_state.chat_history.append({"role": "assistant", "content": assistant_content})
                log_interaction(
                    question=triage_question,
                    answer=assistant_content,
                    source_files=[entry.get("name", "") for entry in selected_triage_entries],
                    model_name=MODEL_NAME,
                    analysis_type="catalog_test_failure_triage",
                    session_id=st.session_state.get("session_id", ""),
                )
            st.rerun()

    if analytics_clicked:
        analytics_profile = st.session_state.get("data_analytics_profile")
        with st.spinner("📊 Preparing the Power BI handoff brief..."):
            try:
                analytics_messages = build_data_analytics_messages(
                    analytics_profile,
                    analytics_goal,
                    analytics_audience,
                    catalog_root=_catalog_root,
                )
                assistant_content = request_gpt_content(analytics_messages)
                st.session_state["data_analytics_prep_package"] = build_powerbi_prep_package(
                    st.session_state["data_analytics_source_filename"],
                    st.session_state["data_analytics_source_bytes"],
                    analytics_profile,
                    assistant_content,
                    dashboard_html=st.session_state.get("data_analytics_dashboard_html"),
                )
                st.session_state.last_analysis_profile = "catalog_data_analytics"
            except Exception as error:
                st.session_state.last_analysis_profile = None
                st.session_state.pop("data_analytics_prep_package", None)
                assistant_content = f"❌ Error: {error}"
            analytics_question = (
                f"[Catalog] Data Analytics & Power BI Prep: "
                f"{st.session_state.get('data_analytics_source_filename', 'workbook')}"
            )
            st.session_state.chat_history.append({"role": "user", "content": analytics_question})
            st.session_state.chat_history.append({"role": "assistant", "content": assistant_content})
            log_interaction(
                question=analytics_question,
                answer=assistant_content,
                source_files=[st.session_state.get("data_analytics_source_filename", "")],
                model_name=MODEL_NAME,
                analysis_type="catalog_data_analytics",
                session_id=st.session_state.get("session_id", ""),
            )
        st.rerun()

    if roadmap_clicked:
        with st.spinner("🔍 Building staged automation roadmap... (this may take a minute)"):
            try:
                assistant_content = run_specialized_analysis(
                    "roadmap",
                    st.session_state.doc_text,
                    st.empty(),
                    prepare_document=prepare_mcp_roadmap_corpus,
                )
                st.session_state.last_analysis_profile = "roadmap"
            except Exception as e:
                st.session_state.last_analysis_profile = None
                assistant_content = f"❌ Error: {e}"
            st.session_state.chat_history.append({"role": "user", "content": ROADMAP_QUESTION})
            st.session_state.chat_history.append({"role": "assistant", "content": assistant_content})
            log_interaction(
                question="[Analysis] Automation Roadmap",
                answer=assistant_content,
                source_files=[e["name"] for e in st.session_state.get("corpus_entries", [])],
                model_name=MODEL_NAME,
                analysis_type="roadmap",
                session_id=st.session_state.get("session_id", ""),
            )
        st.rerun()

    if sdlc_ba_test_clicked:
        if not st.session_state.doc_text:
            st.error(
                "❌ No documents loaded.\n\n"
                "For best results:\n"
                "1. Scan a folder containing project DOCX/PPTX files (e.g. SDLC BA Solution Options, SmartSDLC Project), OR\n"
                "2. Load Polarion work items via the Polarion tab, OR\n"
                "3. Upload individual files — then run the pipeline."
            )
        else:
            with st.spinner("🔍 Running SDLC BA & Test Pipeline... requirements → traceability → Tricentis test outlines (this may take a couple of minutes)"):
                try:
                    assistant_content = run_specialized_analysis(
                        "sdlc_ba_test",
                        st.session_state.doc_text,
                        st.empty(),
                        prepare_document=prepare_sdlc_ba_test_corpus,
                    )
                    st.session_state.last_analysis_profile = "sdlc_ba_test"
                except Exception as e:
                    st.session_state.last_analysis_profile = None
                    assistant_content = f"❌ Error: {e}"
                st.session_state.chat_history.append({"role": "user", "content": SDLC_BA_TEST_QUESTION})
                st.session_state.chat_history.append({"role": "assistant", "content": assistant_content})
                log_interaction(
                    question="[Analysis] SDLC BA & Test Pipeline",
                    answer=assistant_content,
                    source_files=[e["name"] for e in st.session_state.get("corpus_entries", [])],
                    model_name=MODEL_NAME,
                    analysis_type="sdlc_ba_test",
                    session_id=st.session_state.get("session_id", ""),
                )
            st.rerun()

    if req_decomp_clicked:
        if not st.session_state.doc_text:
            st.error(
                "❌ No requirement text loaded.\n\n"
                "Paste your high-level requirement into the chat box and click Send, "
                "or load a TXT/DOCX file containing the requirement, "
                "then click \"Decompose Requirement & Generate Tests\"."
            )
        else:
            with st.spinner(
                "🧩 Decomposing requirement → SRS → GUI design spec → full test cases… "
                "(this may take a couple of minutes)"
            ):
                try:
                    assistant_content = run_specialized_analysis(
                        "req_decomposition",
                        st.session_state.doc_text,
                        st.empty(),
                        prepare_document=prepare_req_decomposition_corpus,
                    )
                    st.session_state.last_analysis_profile = "req_decomposition"
                except Exception as e:
                    st.session_state.last_analysis_profile = None
                    assistant_content = f"❌ Error: {e}"
                st.session_state.chat_history.append({"role": "user", "content": REQ_DECOMP_QUESTION})
                st.session_state.chat_history.append({"role": "assistant", "content": assistant_content})
                log_interaction(
                    question="[Analysis] Requirement Decomposition & Test Design",
                    answer=assistant_content,
                    source_files=[e["name"] for e in st.session_state.get("corpus_entries", [])],
                    model_name=MODEL_NAME,
                    analysis_type="req_decomposition",
                    session_id=st.session_state.get("session_id", ""),
                )
            st.rerun()

    if api_test_gen_clicked:
        if not st.session_state.doc_text:
            st.error(
                "❌ No API spec loaded.\n\n"
                "Load a JSON or YAML OpenAPI spec file (use 'Select File(s)' or 'Scan Folder'), "
                "then click 'Generate API Test Cases & Code'."
            )
        else:
            with st.spinner(
                "🧪 Parsing API spec \u2192 generating test case plan + automation code\u2026 "
                "(this may take a couple of minutes)"
            ):
                try:
                    assistant_content = run_specialized_analysis(
                        "api_test_gen",
                        st.session_state.doc_text,
                        st.empty(),
                        prepare_document=prepare_api_test_gen_corpus,
                    )
                    st.session_state.last_analysis_profile = "api_test_gen"
                except Exception as e:
                    st.session_state.last_analysis_profile = None
                    assistant_content = f"\u274c Error: {e}"
                st.session_state.chat_history.append({"role": "user", "content": API_TEST_GEN_QUESTION})
                st.session_state.chat_history.append({"role": "assistant", "content": assistant_content})
                log_interaction(
                    question="[Analysis] API Test Automation Generator",
                    answer=assistant_content,
                    source_files=[e["name"] for e in st.session_state.get("corpus_entries", [])],
                    model_name=MODEL_NAME,
                    analysis_type="api_test_gen",
                    session_id=st.session_state.get("session_id", ""),
                )
            st.rerun()
