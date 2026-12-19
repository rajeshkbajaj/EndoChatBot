import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, font as tkfont, simpledialog
from docx import Document
from pptx import Presentation
from PIL import Image
import PyPDF2
import openpyxl
import os
import base64
import io
import requests
import urllib3
import threading
import queue
import pyttsx3
import speech_recognition as sr
from dotenv import load_dotenv
from analysis_engine import build_analysis_note, get_analysis_profile, run_analysis
from automation_extensions import (
    DRAWING_COMPARISON_QUESTION,
    IMAGE_VERIFICATION_QUESTION,
    build_drawing_comparison_messages,
    build_image_verification_messages,
    prepare_api_test_gen_corpus,
    prepare_capa_intelligence_corpus,
    prepare_code_review_corpus,
    prepare_complaint_mdr_corpus,
    prepare_design_change_corpus,
    prepare_dfmea_review_corpus,
    prepare_sfmea_review_corpus,
    prepare_mcp_roadmap_corpus,
    # prepare_oq_pq_gen_corpus,        # DISABLED — OQ/PQ Protocol not required at present
    prepare_polarion_test_draft_corpus,
    prepare_release_notes_corpus,
    prepare_req_decomposition_corpus,
    prepare_risk_mgmt_audit_corpus,
    prepare_sdlc_ba_test_corpus,
    prepare_structured_log_corpus,
    # prepare_submission_gap_corpus,    # DISABLED — 510(k)/Tech File Gap not required at present
    prepare_test_exec_report_corpus,
)
from conversation_memory import build_recent_history_messages, format_memory_usage, get_env_int
from audit_log import export_log_as_csv, get_usage_stats, log_interaction
from large_context import condense_large_document
from ocr_support import (
    extract_text_from_image,
    extract_text_from_image_path,
    extract_text_from_pdf_bytes,
    extract_text_from_pdf_path,
    render_pdf_pages_from_bytes,
    render_pdf_pages_from_path,
)
from retrieval_index import index_corpus_entries, retrieve_context
from response_export import (
    build_export_filename,
    save_conversation_to_file,
    save_response_to_file,
    save_vv_traceability_to_file,
    is_drawing_diff_response,
    save_drawing_diff_report_to_file,
)
try:
    import extract_msg
except ImportError:
    extract_msg = None

# Optional analytics libraries — graceful fallback if not installed
try:
    import pandas as pd
    import numpy as np
    _PANDAS_AVAILABLE = True
except ImportError:
    pd = None
    np = None
    _PANDAS_AVAILABLE = False

try:
    from scipy import stats as scipy_stats
    _SCIPY_AVAILABLE = True
except ImportError:
    scipy_stats = None
    _SCIPY_AVAILABLE = False

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

EXCEL_EXTENSIONS = {'.xlsx', '.xls'}

# Load credentials from .env file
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
POLARION_URL = os.getenv('POLARION_URL', 'https://polarion.ent.core.medtronic.com/polarion')
POLARION_USERNAME = os.getenv('POLARION_USERNAME', '')
POLARION_PASSWORD = os.getenv('POLARION_PASSWORD', '')

# Agile PLM credentials
AGILE_URL = os.getenv('AGILE_URL', 'https://agile.covidien.com/Agile')
AGILE_USERNAME = os.getenv('AGILE_USERNAME', '')
AGILE_PASSWORD = os.getenv('AGILE_PASSWORD', '')
AGILE_DOWNLOAD_DIR = os.getenv('AGILE_DOWNLOAD_DIR', os.path.join(os.path.expanduser('~'), 'Downloads', 'AgileExport'))
_agile_prompts_active = False  # Set True after a successful Agile PLM document load
_agile_last_downloaded_paths = []  # Paths of the most recently downloaded Agile files
# --------------------------------

# Validate that required credentials are present
if not SUBSCRIPTION_KEY or not API_TOKEN:
    print("WARNING: Missing credentials in .env file. Please check your .env file.")
current_api_token = API_TOKEN
current_refresh_token = REFRESH_TOKEN

# Store image data for vision API
loaded_image_base64 = None
loaded_image_mime = None
folder_images = []  # Store images from folder scan
pdf_visual_entries = []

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
conversation_history = []
current_response_analysis_type = None
loaded_source_files = []
loaded_corpus_entries = []
loaded_corpus_id = None
_background_task_running = False
COMPARISON_KEYWORDS = [
    "compare",
    "comparison",
    "difference",
    "differences",
    "deviation",
    "deviations",
    "diff",
    "mismatch",
    "mismatches",
    "vs",
    "versus",
    "against",
]


def create_tooltip(widget, text):
    tooltip_state = {"window": None}

    def show_tooltip(_event=None):
        if tooltip_state["window"] is not None:
            return
        x = widget.winfo_rootx() + 16
        y = widget.winfo_rooty() + widget.winfo_height() + 8
        window = tk.Toplevel(widget)
        window.wm_overrideredirect(True)
        window.wm_geometry(f"+{x}+{y}")
        window.configure(bg="#263238")
        label = tk.Label(
            window,
            text=text,
            justify=tk.LEFT,
            bg="#263238",
            fg="#ffffff",
            font=("Segoe UI", 8),
            padx=8,
            pady=6,
            relief=tk.SOLID,
            borderwidth=1,
        )
        label.pack()
        tooltip_state["window"] = window

    def hide_tooltip(_event=None):
        window = tooltip_state["window"]
        if window is not None:
            window.destroy()
            tooltip_state["window"] = None

    widget.bind("<Enter>", show_tooltip)
    widget.bind("<Leave>", hide_tooltip)
    widget.bind("<ButtonPress>", hide_tooltip)


def set_loaded_source_files(file_paths=None):
    global loaded_source_files, pdf_visual_entries, _agile_prompts_active
    loaded_source_files = []
    pdf_visual_entries = []
    _agile_prompts_active = False  # Reset; Agile on_success will re-enable after
    for file_path in file_paths or []:
        loaded_source_files.append(
            {
                "name": os.path.basename(file_path),
                "path": file_path,
                "extension": os.path.splitext(file_path)[1].lower(),
            }
        )
    refresh_comparison_mode_indicator()
    refresh_suggested_prompts()


def get_loaded_source_names():
    return [entry["name"] for entry in loaded_source_files]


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


def set_loaded_corpus_entries(entries=None):
    global loaded_corpus_entries, loaded_corpus_id
    loaded_corpus_entries = [entry for entry in (entries or []) if entry.get("content", "").strip()]
    loaded_corpus_id = index_corpus_entries(loaded_corpus_entries) if loaded_corpus_entries else None


def clear_loaded_corpus_entries():
    set_loaded_corpus_entries([])


def _set_desktop_busy(is_busy):
    global _background_task_running
    _background_task_running = is_busy
    widgets = [
        "btn_select", "btn_folder", "btn_sharepoint", "btn_polarion", "btn_agile", "btn_vv", "btn_fo",
        "btn_logs", "btn_structured_logs", "btn_image_verify", "btn_polarion_draft",
        "btn_roadmap", "btn_sdlc_ba_test", "btn_req_decomp", "btn_send", "btn_refresh", "btn_clear_conversation", "btn_clear",
        "btn_save_response", "btn_export_drawing_diff", "btn_save_conversation",
        "btn_sfmea_review", "btn_dfmea_review", "btn_capa_intelligence", "btn_complaint_mdr",
        "btn_design_change", "btn_test_exec_report", "btn_risk_mgmt_audit", "btn_drm",
        # "btn_submission_gap",  # DISABLED — 510(k)/Tech File Gap not required at present
        "btn_release_notes", "btn_code_review",
        # "btn_oq_pq_gen",       # DISABLED — OQ/PQ Protocol not required at present
        "btn_excel_stats", "btn_keyword_search",
    ]
    state = tk.DISABLED if is_busy else tk.NORMAL
    for widget_name in widgets:
        widget = globals().get(widget_name)
        if widget is not None:
            try:
                widget.config(state=state)
            except Exception:
                pass


def run_desktop_background_task(start_message, worker, on_success, error_title="Operation Error", on_progress=None):
    print(f"[DEBUG] run_desktop_background_task: busy={_background_task_running}, msg={start_message[:60]}")
    if _background_task_running:
        status = globals().get("status_bar")
        if status is not None:
            status.config(text="Another task is already running. Please wait...", fg="#e65100")
        print("[DEBUG] run_desktop_background_task: BLOCKED by busy flag")
        return

    event_queue = queue.Queue()
    _set_desktop_busy(True)
    print("[DEBUG] run_desktop_background_task: started background thread")
    status = globals().get("status_bar")
    if status is not None:
        status.config(text=start_message, fg="#0044a9")

    def progress(message):
        event_queue.put(("progress", message))

    def run_worker():
        try:
            result = worker(progress)
            event_queue.put(("success", result))
        except Exception as exc:
            event_queue.put(("error", str(exc)))

    def poll_queue():
        processed_terminal = False
        try:
            while True:
                event_type, payload = event_queue.get_nowait()
                if event_type == "progress":
                    if status is not None:
                        status.config(text=payload, fg="#0044a9")
                    if on_progress is not None:
                        on_progress(payload)
                elif event_type == "success":
                    _set_desktop_busy(False)
                    on_success(payload)
                    processed_terminal = True
                elif event_type == "error":
                    _set_desktop_busy(False)
                    if status is not None:
                        status.config(text=payload, fg="#c62828")
                    messagebox.showerror(error_title, payload)
                    processed_terminal = True
        except queue.Empty:
            pass

        if not processed_terminal and _background_task_running:
            root.after(120, poll_queue)

    threading.Thread(target=run_worker, daemon=True).start()
    root.after(120, poll_queue)


def refresh_comparison_mode_indicator(question_text=None):
    label = globals().get("comparison_mode_label")
    if label is None:
        return

    source_names = get_loaded_source_names()
    if question_text is None:
        question_widget = globals().get("question_entry")
        question_text = question_widget.get(1.0, tk.END).strip() if question_widget is not None else ""

    if len(source_names) != 2:
        label.config(text="Compare Off", fg="#546e7a", bg="#eceff1")
        return

    if is_comparison_request(question_text):
        label.config(text=f"  ⇄ Compare Active: {source_names[0]} vs {source_names[1]}  ", fg="#ffffff", bg="#2e7d32")
        return

    label.config(text=f"  ⇄ Compare Ready: {source_names[0]} vs {source_names[1]}  ", fg="#ffffff", bg="#1565c0")


def is_comparison_request(question):
    lowered = (question or "").strip().lower()
    return any(term in lowered for term in COMPARISON_KEYWORDS)


def refresh_suggested_prompts():
    """Rebuild quick-prompt chips below the question box based on loaded documents."""
    bar = globals().get("suggested_prompts_bar")
    if bar is None:
        return

    # Clear existing chips
    for w in bar.winfo_children():
        w.destroy()

    # Prefer tracked file names; fall back to corpus entry names (folder/SP scans)
    source_names = get_loaded_source_names()
    if not source_names:
        source_names = [
            e.get("name", "")
            for e in (loaded_corpus_entries or [])[:6]
            if e.get("name") and e.get("content", "").strip()
        ]

    if not source_names:
        return  # Bar stays empty (0-height) when nothing is loaded

    # Check for PDFs (show Image Verify chip)
    has_pdf = (
        any(n.lower().endswith(".pdf") for n in source_names)
        or bool(pdf_visual_entries)
    )

    # Build context-aware prompt list
    prompts = []
    base_names = [os.path.splitext(os.path.basename(n))[0] for n in source_names]

    # Agile PLM-specific prompts (shown when doc was loaded from Agile PLM)
    if globals().get('_agile_prompts_active'):
        prompts = [
            "What is the document title, revision number, and ECO number?",
            "List all files and their descriptions in the Attachments tab",
            "Summarize the revision history and all engineering changes",
            "What materials and material specifications are defined?",
            "List all dimensions, tolerances, and units of measure",
            "What are the approval signatures, roles, and dates?",
            "What part numbers and descriptions are referenced?",
            "List all notes, general specifications, and requirements",
        ]
    else:
        # Comparison prompt (highest priority when exactly 2 files loaded)
        if len(source_names) == 2:
            n0 = os.path.basename(source_names[0])
            n1 = os.path.basename(source_names[1])
            prompts.append(
                f"Compare {n0} with {n1} and list all differences, deviations, and missing items"
            )
            prompts.append(
                f"Compare all numerical values in {n0} vs {n1}: list every dimension, tolerance, "
                f"limit, and specification that differs, showing old value → new value"
            )

        # Document-specific prompts
        for base in base_names[:2]:
            prompts.append(f"Summarize the material specifications in {base}")

        # Standard document prompts
        prompts += [
            "Does this document mention tolerance XYZ?",
            "What are the revision changes from Rev B to Rev C?",
            "What ECO numbers and change descriptions are listed?",
            "List all dimensions and tolerances in this document",
            "List all section views and annotations (e.g. A-A, B-B, U-U, O-O)",
            "What notes and general specifications are defined?",
        ]

    # Render label
    lbl = tk.Label(bar, text="Quick prompts:", font=("Segoe UI", 8, "bold"),
                   bg=BG_COLOR, fg="#546e7a")
    lbl.pack(side=tk.LEFT, padx=(2, 6), pady=3)

    chips_frame = tk.Frame(bar, bg=BG_COLOR)
    chips_frame.pack(side=tk.LEFT, fill=tk.X, expand=True, pady=2)

    def make_cmd(t):
        def _cmd():
            qw = globals().get("question_entry")
            if qw:
                qw.delete(1.0, tk.END)
                qw.insert(tk.END, t)
                qw.focus_set()
                refresh_comparison_mode_indicator(t)
            sb = globals().get("status_bar")
            if sb:
                sb.config(
                    text="Prompt ready — press Ctrl+Enter to send, or edit first",
                    fg="#1565c0",
                )
        return _cmd

    for prompt_text in prompts[:8]:
        chip = tk.Button(
            chips_frame, text=prompt_text, command=make_cmd(prompt_text),
            font=("Segoe UI", 8), bg="#e3f2fd", fg="#0d47a1",
            activebackground="#bbdefb", activeforeground="#0d47a1",
            relief=tk.FLAT, cursor="hand2", padx=7, pady=2,
            bd=1, highlightthickness=0,
        )
        chip.pack(side=tk.LEFT, padx=(0, 5))

    # Image Verify shortcut chip when PDFs are loaded
    if has_pdf:
        def _run_img_verify():
            b = globals().get("btn_image_verify")
            if b:
                b.invoke()
        img_chip = tk.Button(
            chips_frame, text="\u2b21 Image Verify (PDFs)",
            command=_run_img_verify,
            font=("Segoe UI", 8, "bold"), bg="#fff3e0", fg="#e65100",
            activebackground="#ffe0b2", activeforeground="#bf360c",
            relief=tk.FLAT, cursor="hand2", padx=7, pady=2,
            bd=1, highlightthickness=0,
        )
        img_chip.pack(side=tk.LEFT, padx=(0, 5))


def build_comparison_system_prompt(source_names):
    joined_sources = " and ".join(source_names)
    return (
        SYSTEM_PROMPT
        + "\n\nYou are in two-document comparison mode."
        + f" The loaded sources to compare are: {joined_sources}."
        + " When the user asks for comparison, compare these two sources directly and do not answer generically."
        + " Start by naming both sources, then summarize each source briefly if helpful, and then provide a structured comparison."
        + " For text, PDF, DOCX, XLS/XLSX, PPTX, and TXT, compare by section, table, row, field, sheet, or record semantics instead of relying only on exact wording."
        + " For images, compare the visible evidence in each image and call out concrete visual differences."
        + " If the user asks for deviations, list items present in the first source but not the second, items present in the second but not the first, and field-level mismatches when possible."
        + " If the evidence is insufficient for a requested comparison, explain exactly what is missing instead of saying comparison is not possible."
        + "\n\nNUMERICAL COMPARISON RULES (apply whenever the user asks about numerical, tolerance, or dimension differences):"
        + " 1. Extract every number with its label/parameter name from BOTH documents (dimensions, tolerances, limits, angles, weights, voltages, pressures, temperatures, counts, ratios, percentages, etc.)."
        + " 2. For each parameter found in both documents, show: Parameter | Doc1 value | Doc2 value | Changed? (Yes/No)."
        + " 3. Highlight rows where values differ using format: OLD_VALUE → NEW_VALUE (e.g. ±0.5 → ±0.3)."
        + " 4. List parameters present in Doc1 but missing in Doc2, and vice versa."
        + " 5. Pay special attention to tolerance notation: ±, +/-, MIN, MAX, nominal/actual pairs, and GD&T callouts."
        + " 6. Output the numerical diff as a Markdown table when there are 3 or more numerical differences."
        + " 7. Never round or interpret values — report exactly as written in the source document."
    )


def build_comparison_user_text(question, source_names, text_context=None):
    source_block = "\n".join(f"- {name}" for name in source_names)
    context_block = f"\n\nLoaded comparison context:\n{text_context}" if text_context else ""
    return (
        "Compare the two loaded sources below and answer the user's request using the uploaded evidence.\n"
        f"Sources:\n{source_block}\n\n"
        f"User request: {question}"
        f"{context_block}"
    )


def insert_comparison_prompt():
    question_widget = globals().get("question_entry")
    if question_widget is None:
        return

    source_names = get_loaded_source_names()
    if len(source_names) != 2:
        status = globals().get("status_bar")
        if status is not None:
            status.config(text="Load exactly 2 files to use comparison mode", fg="#e65100")
        return

    sample_prompt = (
        f"Compare {source_names[0]} with {source_names[1]} and summarize the key differences, missing items, and deviations."
    )
    question_widget.delete(1.0, tk.END)
    question_widget.insert(tk.END, sample_prompt)
    question_widget.focus_set()
    refresh_comparison_mode_indicator(sample_prompt)

    status = globals().get("status_bar")
    if status is not None:
        status.config(text="Comparison prompt inserted — edit it if needed and send to GPT", fg="#1565c0")


def set_current_response_analysis_type(profile_name):
    global current_response_analysis_type
    current_response_analysis_type = profile_name
    button = globals().get("btn_export_vv_matrix")
    if button is not None:
        button.config(state=tk.NORMAL if profile_name == "vv" else tk.DISABLED)


def reset_conversation_history():
    global conversation_history
    conversation_history = []
    refresh_conversation_panel()


def get_recent_conversation_history():
    return build_recent_history_messages(
        conversation_history,
        max_turns=CHAT_MEMORY_TURNS,
        char_budget=CHAT_MEMORY_CHAR_BUDGET,
    )


def append_conversation_turn(user_text, assistant_text):
    if user_text and user_text.strip():
        conversation_history.append({"role": "user", "content": user_text.strip()})
    if assistant_text and assistant_text.strip():
        conversation_history.append({"role": "assistant", "content": assistant_text.strip()})
    refresh_conversation_panel()


def refresh_conversation_panel():
    widget = globals().get("conversation_text")
    status_widget = globals().get("memory_status_label")

    if status_widget is not None:
        status_widget.config(
            text=f"Memory usage: {format_memory_usage(conversation_history, max_turns=CHAT_MEMORY_TURNS, char_budget=CHAT_MEMORY_CHAR_BUDGET)}",
            fg="#666666" if conversation_history else "#888888",
        )

    if widget is None:
        return

    widget.config(state=tk.NORMAL)
    widget.delete(1.0, tk.END)
    if not conversation_history:
        widget.insert(tk.END, "No conversation yet. Ask a question to build follow-up context.")
    else:
        for message in conversation_history:
            speaker = "You" if message["role"] == "user" else "GPT"
            widget.insert(tk.END, f"{speaker}:\n{message['content'].strip()}\n\n")
    widget.config(state=tk.DISABLED)


def save_conversation_history():
    """Save the remembered conversation to DOCX, XLSX, PPTX, or TXT."""
    if not conversation_history:
        messagebox.showerror("No Conversation", "There is no remembered conversation to save yet.")
        return

    suggested_name = build_export_filename("gpt_conversation", ".docx")
    output_path = filedialog.asksaveasfilename(
        title="Save Conversation",
        defaultextension=".docx",
        initialfile=suggested_name,
        filetypes=[
            ("Word Document", "*.docx"),
            ("Excel Workbook", "*.xlsx"),
            ("PowerPoint Presentation", "*.pptx"),
            ("Text File", "*.txt"),
        ],
    )
    if not output_path:
        return

    try:
        save_conversation_to_file(output_path, conversation_history, model_name=MODEL_NAME)
        status_bar.config(text=f"Saved conversation to: {output_path}", fg="#2e7d32")
        messagebox.showinfo("Export Complete", f"Conversation saved to:\n\n{output_path}")
    except Exception as exc:
        messagebox.showerror("Export Error", str(exc))
        status_bar.config(text="Failed to save conversation", fg="#c62828")


def clear_conversation():
    global _background_task_running
    reset_conversation_history()
    set_current_response_analysis_type(None)
    question_entry.delete(1.0, tk.END)
    gpt_response.config(state=tk.NORMAL)
    gpt_response.delete(1.0, tk.END)
    gpt_response.config(state=tk.DISABLED)
    # Safety reset: re-enable all buttons if a background task got stuck
    if _background_task_running:
        _set_desktop_busy(False)
    status_bar.config(text="Conversation cleared. Loaded documents remain available.", fg="#0044a9")


def extract_text_from_msg(file_path):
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

def extract_text_from_file(file_path):
    global loaded_image_base64, loaded_image_mime
    loaded_image_base64 = None
    loaded_image_mime = None
    ext = os.path.splitext(file_path)[1].lower()
    try:
        if ext in {'.txt'} | LOG_EXTENSIONS | API_SPEC_EXTENSIONS:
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
            return "\n\n".join(parts) if parts else "(No text found in document)"
        elif ext == '.pptx':
            prs = Presentation(file_path)
            slides_text = []
            MAX_PPTX_SLIDES = 150          # safety cap: stop after 150 slides (large-file guard)
            MAX_CHARS_PER_SLIDE = 3_000    # cap per-slide text — keeps total well under API limit
            total_pptx_chars = 0
            PPTX_TOTAL_CAP = 120_000       # hard cap: 120K chars, chunked safely by analysis engine
            for i, slide in enumerate(prs.slides, 1):
                if i > MAX_PPTX_SLIDES or total_pptx_chars >= PPTX_TOTAL_CAP:
                    slides_text.append(f"--- Slides {i}+ omitted (large file — first {i-1} slides shown) ---")
                    break
                slide_content = []
                slide_chars = 0
                for shape in slide.shapes:
                    if slide_chars >= MAX_CHARS_PER_SLIDE:
                        break
                    if shape.has_text_frame:
                        for paragraph in shape.text_frame.paragraphs:
                            text = paragraph.text.strip()
                            if text:
                                slide_content.append(text)
                                slide_chars += len(text)
                                if slide_chars >= MAX_CHARS_PER_SLIDE:
                                    break
                    if shape.has_table and slide_chars < MAX_CHARS_PER_SLIDE:
                        table = shape.table
                        for row in table.rows:
                            row_text = " | ".join(cell.text.strip() for cell in row.cells)
                            if row_text.strip(" |"):
                                slide_content.append(row_text)
                                slide_chars += len(row_text)
                                if slide_chars >= MAX_CHARS_PER_SLIDE:
                                    break
                if slide_content:
                    slide_block = f"--- Slide {i} ---\n" + "\n".join(slide_content)
                    slides_text.append(slide_block)
                    total_pptx_chars += len(slide_block)
            return "\n\n".join(slides_text) if slides_text else "(No text found in PowerPoint)"
        elif ext in ('.xlsx', '.xls'):
            wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
            all_sheets = []
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                sheet_parts = [f"=== Sheet: {sheet_name} ==="]
                # Read first 2 rows for headers using iter_rows (required in read_only mode)
                first_rows = []
                for row in ws.iter_rows(min_row=1, max_row=2, values_only=True):
                    first_rows.append(row)
                if not first_rows:
                    continue
                row1 = first_rows[0] if len(first_rows) > 0 else ()
                row2 = first_rows[1] if len(first_rows) > 1 else ()
                headers = {}
                for c_idx in range(max(len(row1), len(row2))):
                    col_num = c_idx + 1
                    v1 = row1[c_idx] if c_idx < len(row1) else None
                    v2 = row2[c_idx] if c_idx < len(row2) else None
                    if v2 and str(v2).strip():
                        headers[col_num] = str(v2).strip()
                    elif v1 and str(v1).strip():
                        headers[col_num] = str(v1).strip()
                if not headers:
                    continue
                # Determine data start row (3 if row 2 has sub-headers, else 2)
                has_sub_headers = len(first_rows) > 1 and any(
                    (c - 1 < len(row2) and row2[c - 1] is not None and str(row2[c - 1]).strip())
                    for c in headers
                )
                start_row = 3 if has_sub_headers else 2
                record_count = 0
                empty_streak = 0
                MAX_RECORDS = 5000  # Safety cap for very large sheets
                for row_vals_tuple in ws.iter_rows(min_row=start_row, values_only=True):
                    if record_count >= MAX_RECORDS:
                        sheet_parts.append(f"\n[Truncated — showing first {MAX_RECORDS} records]")
                        break
                    row_vals = {}
                    for c_idx, val in enumerate(row_vals_tuple, start=1):
                        if c_idx in headers and val is not None and str(val).strip():
                            row_vals[headers[c_idx]] = str(val).strip()
                    if row_vals:
                        empty_streak = 0
                        record_count += 1
                        sheet_parts.append(f"\n--- Record {record_count} ---")
                        for k, v in row_vals.items():
                            sheet_parts.append(f"  {k}: {v}")
                    else:
                        empty_streak += 1
                        if empty_streak >= 50:
                            break  # Stop after 50 consecutive empty rows
                if record_count > 0:
                    all_sheets.append("\n".join(sheet_parts))
            wb.close()
            return "\n\n".join(all_sheets) if all_sheets else "(No data found in Excel file)"
        elif ext == '.msg':
            return extract_text_from_msg(file_path)
        elif ext in IMAGE_EXTENSIONS:
            # Load image and convert to base64 for GPT Vision
            img = Image.open(file_path)
            # Convert to RGB if needed (e.g. RGBA PNGs)
            if img.mode in ('RGBA', 'P'):
                img = img.convert('RGB')
            # Resize if very large (keep under 2048px on longest side)
            max_dim = 2048
            if max(img.size) > max_dim:
                ratio = max_dim / max(img.size)
                new_size = (int(img.size[0] * ratio), int(img.size[1] * ratio))
                img = img.resize(new_size, Image.LANCZOS)
            # Encode to base64
            buffer = io.BytesIO()
            img.save(buffer, format='JPEG', quality=90)
            loaded_image_base64 = base64.b64encode(buffer.getvalue()).decode('utf-8')
            loaded_image_mime = "image/jpeg"
            w, h = img.size
            placeholder = f"[Image loaded: {os.path.basename(file_path)} ({w}x{h}px)]"
            ocr_text = extract_text_from_image(img)
            if ocr_text:
                placeholder += f"\n\n--- OCR EXTRACT ---\n{ocr_text}"
            placeholder += "\n\nThis image will be sent to GPT Vision for analysis. Type your question below."
            return placeholder
        else:
            messagebox.showerror("Unsupported file",
                                 "Supported formats: TXT, PDF, DOCX, PPTX, XLSX, XLS, MSG, PNG, JPG, JPEG, BMP, TIFF, GIF, WEBP")
            return None
    except Exception as e:
        messagebox.showerror("Error reading file", str(e))
        return None


def encode_pil_image(image, *, quality=85):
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
        img_base64 = base64.b64encode(buffer.getvalue()).decode('utf-8')
        return img_base64, 'image/jpeg', working.size
    except Exception as e:
        print(f"Error encoding PIL image: {e}")
        return None, None, None


def build_pdf_visual_entries_from_path(file_path, max_pages=4):
    file_name = os.path.basename(file_path)
    visual_entries = []
    for page_number, page_image in enumerate(render_pdf_pages_from_path(file_path, max_pages=max_pages, scale=1.5), start=1):
        img_b64, img_mime, image_size = encode_pil_image(page_image)
        if not img_b64:
            continue
        ocr_text = extract_text_from_image(page_image)
        visual_entries.append({
            "name": f"{file_name} - Page {page_number}",
            "base64": img_b64,
            "mime": img_mime,
            "source": file_name,
            "page": page_number,
            "kind": "pdf_page",
            "dimensions": image_size,
            "ocr_text": ocr_text,
        })
    return visual_entries


def build_pdf_visual_entries_from_bytes(file_name, file_bytes, max_pages=4):
    visual_entries = []
    for page_number, page_image in enumerate(render_pdf_pages_from_bytes(file_bytes, max_pages=max_pages, scale=1.5), start=1):
        img_b64, img_mime, image_size = encode_pil_image(page_image)
        if not img_b64:
            continue
        ocr_text = extract_text_from_image(page_image)
        visual_entries.append({
            "name": f"{file_name} - Page {page_number}",
            "base64": img_b64,
            "mime": img_mime,
            "source": file_name,
            "page": page_number,
            "kind": "pdf_page",
            "dimensions": image_size,
            "ocr_text": ocr_text,
        })
    return visual_entries


def get_excel_sheet_names(file_path):
    ext = os.path.splitext(file_path)[1].lower()
    if ext == '.xlsx':
        workbook = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
        try:
            return list(workbook.sheetnames)
        finally:
            workbook.close()

    if ext == '.xls':
        try:
            import pandas as pd
        except ImportError as exc:
            raise ImportError("Reading .xls files requires pandas. Install it with: pip install pandas xlrd") from exc

        try:
            workbook = pd.ExcelFile(file_path)
            return list(workbook.sheet_names)
        except ImportError as exc:
            raise ImportError("Reading .xls files requires xlrd. Install it with: pip install xlrd") from exc

    raise ValueError(f"Unsupported Excel format: {ext}")


def _fmt_num(v):
    """Format a number: no decimal if it's a whole number, 2 decimal places otherwise."""
    try:
        return f"{v:,.0f}" if v % 1 == 0 else f"{v:,.2f}"
    except Exception:
        return str(v)


def compute_excel_stats(file_path, filter_col_name=None, filter_value=None, target_sheet=None):
    """Open an Excel file and compute per-sheet, per-column statistics.

    filter_col_name : column header to filter on (partial, case-insensitive match)
    filter_value    : keep only rows where filter_col_name cell CONTAINS this string
                      (case-insensitive). If None, show all non-empty rows of that column.
    target_sheet    : if set, only process this sheet name.
    """
    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)

    filter_col_lower = filter_col_name.strip().lower() if filter_col_name and filter_col_name.strip() else None
    filter_val_lower = filter_value.strip().lower() if filter_value and filter_value.strip() else None

    report_parts = [
        "EXCEL STATISTICS REPORT",
        f"File: {os.path.basename(file_path)}",
    ]
    if filter_col_lower and filter_val_lower:
        report_parts.append(f"FILTER: [{filter_col_name}] contains \"{filter_value}\" (case-insensitive, partial match)")
    elif filter_col_lower:
        report_parts.append(f"FILTER: Showing all rows with non-empty [{filter_col_name}]")
    if target_sheet:
        report_parts.append(f"Sheet: {target_sheet} only")
    report_parts.append("=" * 70)

    sheet_names = wb.sheetnames
    if target_sheet:
        sheet_names = [s for s in sheet_names if s == target_sheet]

    for sheet_name in sheet_names:
        ws = wb[sheet_name]

        # ── Detect header row ─────────────────────────────────────────────
        first_rows = []
        for row in ws.iter_rows(min_row=1, max_row=3, values_only=True):
            first_rows.append(row)
        if not first_rows:
            continue

        row1 = first_rows[0] if len(first_rows) > 0 else ()
        row2 = first_rows[1] if len(first_rows) > 1 else ()
        row3 = first_rows[2] if len(first_rows) > 2 else ()

        def _header_score(row):
            return sum(1 for v in row if v is not None and str(v).strip())

        candidates = [(row3, 4), (row2, 3), (row1, 2)]
        best_row, data_start = max(candidates, key=lambda x: _header_score(x[0]))

        headers = {}
        for c_idx, val in enumerate(best_row):
            col_num = c_idx + 1
            if val is not None and str(val).strip():
                headers[col_num] = str(val).strip()

        if not headers:
            continue

        # ── Resolve filter column number (partial match on header name) ───
        filter_col_num = None
        matched_filter_header = None
        if filter_col_lower:
            for col_num, hdr in headers.items():
                if filter_col_lower in hdr.lower():
                    filter_col_num = col_num
                    matched_filter_header = hdr
                    break
            if filter_col_num is None:
                # filter column not in this sheet — skip
                continue

        # ── Accumulate stats per column ───────────────────────────────────
        col_sums    = {c: 0.0 for c in headers}
        col_mins    = {c: None for c in headers}
        col_maxs    = {c: None for c in headers}
        col_counts  = {c: 0 for c in headers}
        col_nonnull = {c: 0 for c in headers}
        total_rows   = 0
        matched_rows = 0

        for row_vals in ws.iter_rows(min_row=data_start, values_only=True):
            total_rows += 1

            # Apply filter if set
            if filter_col_num is not None:
                cell_raw = row_vals[filter_col_num - 1] if (filter_col_num - 1) < len(row_vals) else None
                cell_str = str(cell_raw).strip().lower() if cell_raw is not None else ""
                if filter_val_lower:
                    if filter_val_lower not in cell_str:
                        continue  # row doesn't match — skip
                else:
                    if not cell_str:
                        continue  # filter col is empty — skip
                matched_rows += 1
            else:
                matched_rows += 1

            for col_num, header in headers.items():
                val = row_vals[col_num - 1] if (col_num - 1) < len(row_vals) else None
                if val is None or str(val).strip() == "":
                    continue
                col_nonnull[col_num] += 1
                try:
                    num = float(val)
                    col_sums[col_num] += num
                    col_counts[col_num] += 1
                    if col_mins[col_num] is None or num < col_mins[col_num]:
                        col_mins[col_num] = num
                    if col_maxs[col_num] is None or num > col_maxs[col_num]:
                        col_maxs[col_num] = num
                except (TypeError, ValueError):
                    pass

        numeric_cols   = [c for c in headers if col_counts[c] > 0]
        text_only_cols = [c for c in headers if col_nonnull[c] > 0 and col_counts[c] == 0]

        if filter_col_num is not None:
            filter_summary = (
                f", FILTER [{matched_filter_header}]=\"{filter_value}\""
                f" → {matched_rows:,} matched / {total_rows:,} total rows"
            )
        else:
            filter_summary = f", {total_rows:,} data rows"

        sheet_lines = [
            f"\n{'─' * 70}",
            f"Sheet: {sheet_name}   (header row {data_start - 1}{filter_summary})",
            f"{'─' * 70}",
        ]

        if numeric_cols:
            sheet_lines.append(
                f"  {'Column':<35} {'Count':>7} {'Sum':>14} {'Average':>12} {'Min':>12} {'Max':>12}"
            )
            sheet_lines.append(f"  {'─'*35} {'─'*7} {'─'*14} {'─'*12} {'─'*12} {'─'*12}")
            for col_num in sorted(numeric_cols):
                hdr = headers[col_num][:34]
                n   = col_counts[col_num]
                s   = col_sums[col_num]
                avg = s / n if n > 0 else 0.0
                mn  = col_mins[col_num]
                mx  = col_maxs[col_num]
                sheet_lines.append(
                    f"  {hdr:<35} {n:>7,} {_fmt_num(s):>14} {_fmt_num(avg):>12} {_fmt_num(mn):>12} {_fmt_num(mx):>12}"
                )
        else:
            no_data_msg = "(No numeric data in filtered rows)" if filter_col_num else "(No numeric columns found)"
            sheet_lines.append(f"  {no_data_msg}")

        if text_only_cols:
            sheet_lines.append(f"\n  Text-only columns: {', '.join(headers[c] for c in text_only_cols)}")

        report_parts.extend(sheet_lines)

    wb.close()

    if len(report_parts) <= 4:
        return "(No data found — check filter column name or sheet selection)"

    report_parts.append(f"\n{'=' * 70}")
    report_parts.append("Stats computed by Python (exact arithmetic — no GPT estimation).")
    report_parts.append("Tip: type a follow-up question and click Analyze Excel to get GPT interpretation.")
    return "\n".join(report_parts)


def compute_excel_grouped(file_path, group_col_name, target_sheet=None, col_filter=None):
    """Group all rows by unique values in group_col_name and sum every numeric column.

    col_filter : comma-separated partial header name patterns to restrict output columns
                 (e.g. "Received,Verified,Missing").  Leave None/empty to show all.
    Returns a formatted report string with one row per unique group value.
    """
    # Parse column filter patterns (lowercase)
    _col_patterns = [p.strip().lower() for p in col_filter.split(",") if p.strip()] if col_filter else []
    from collections import defaultdict

    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    group_col_lower = group_col_name.strip().lower()

    report_parts = [
        "EXCEL GROUPED SUMMARY REPORT",
        f"File: {os.path.basename(file_path)}",
        f"Grouped by: [{group_col_name}]",
    ]
    if _col_patterns:
        report_parts.append(f"Columns shown: {col_filter}")
    if target_sheet:
        report_parts.append(f"Sheet: {target_sheet} only")
    report_parts.append("=" * 70)

    sheet_names = wb.sheetnames
    if target_sheet:
        sheet_names = [s for s in sheet_names if s == target_sheet]

    for sheet_name in sheet_names:
        ws = wb[sheet_name]

        # ── Detect header row (same logic as compute_excel_stats) ─────────
        first_rows = []
        for row in ws.iter_rows(min_row=1, max_row=3, values_only=True):
            first_rows.append(row)
        if not first_rows:
            continue

        row1 = first_rows[0] if len(first_rows) > 0 else ()
        row2 = first_rows[1] if len(first_rows) > 1 else ()
        row3 = first_rows[2] if len(first_rows) > 2 else ()

        def _hdr_score(row):
            return sum(1 for v in row if v is not None and str(v).strip())

        candidates = [(row3, 4), (row2, 3), (row1, 2)]
        best_row, data_start = max(candidates, key=lambda x: _hdr_score(x[0]))

        headers = {}
        for c_idx, val in enumerate(best_row):
            col_num = c_idx + 1
            if val is not None and str(val).strip():
                headers[col_num] = str(val).strip()

        if not headers:
            continue

        # ── Find group column ──────────────────────────────────────────────
        group_col_num = None
        matched_group_header = None
        for col_num, hdr in headers.items():
            if group_col_lower in hdr.lower():
                group_col_num = col_num
                matched_group_header = hdr
                break
        if group_col_num is None:
            continue  # not in this sheet

        # ── Stream rows — accumulate per-group sums ────────────────────────
        group_sums   = defaultdict(lambda: defaultdict(float))
        group_counts = defaultdict(int)
        group_order  = []   # preserve insertion order (first-seen order)
        numeric_cols = set()

        for row_vals in ws.iter_rows(min_row=data_start, values_only=True):
            cell_raw = row_vals[group_col_num - 1] if (group_col_num - 1) < len(row_vals) else None
            grp = str(cell_raw).strip() if cell_raw is not None else ""
            if not grp:
                grp = "(blank)"
            if grp not in group_counts:
                group_order.append(grp)
            group_counts[grp] += 1

            for col_num, _hdr in headers.items():
                if col_num == group_col_num:
                    continue
                val = row_vals[col_num - 1] if (col_num - 1) < len(row_vals) else None
                if val is None or str(val).strip() == "":
                    continue
                try:
                    num = float(val)
                    group_sums[grp][col_num] += num
                    numeric_cols.add(col_num)
                except (TypeError, ValueError):
                    pass

        if not group_counts:
            continue

        numeric_cols = sorted(numeric_cols)
        # Apply column filter — keep only cols whose header matches any pattern
        if _col_patterns:
            numeric_cols = [
                c for c in numeric_cols
                if any(p in headers[c].lower() for p in _col_patterns)
            ]
        groups_sorted = sorted(group_order)  # alphabetical

        # ── Build output table ─────────────────────────────────────────────
        GRP_W = 32   # group name column width
        COL_W = 14   # numeric column width

        col_labels = [headers[c][:COL_W] for c in numeric_cols]

        hdr_line = f"  {'Group Value':<{GRP_W}} {'Rows':>6}"
        for lbl in col_labels:
            hdr_line += f"  {lbl:>{COL_W}}"

        sep_line = f"  {'─'*GRP_W} {'─'*6}" + (f"  {'─'*COL_W}") * len(numeric_cols)

        total_rows = sum(group_counts.values())
        sheet_lines = [
            f"\n{'─' * 70}",
            f"Sheet: {sheet_name}   (grouped by [{matched_group_header}],"
            f" {len(groups_sorted)} unique values, {total_rows:,} total rows)",
            f"{'─' * 70}",
            hdr_line,
            sep_line,
        ]

        for grp in groups_sorted:
            cnt   = group_counts[grp]
            rline = f"  {grp[:GRP_W]:<{GRP_W}} {cnt:>6,}"
            for col_num in numeric_cols:
                s = group_sums[grp][col_num]
                rline += f"  {_fmt_num(s):>{COL_W}}"
            sheet_lines.append(rline)

        # Total row
        sheet_lines.append(sep_line)
        tot_line = f"  {'TOTAL':<{GRP_W}} {total_rows:>6,}"
        for col_num in numeric_cols:
            grand = sum(group_sums[g][col_num] for g in groups_sorted)
            tot_line += f"  {_fmt_num(grand):>{COL_W}}"
        sheet_lines.append(tot_line)

        report_parts.extend(sheet_lines)

    wb.close()

    if len(report_parts) <= 4:
        return "(No data found — check group column name or sheet selection)"

    report_parts.append(f"\n{'=' * 70}")
    report_parts.append("Stats computed by Python (exact arithmetic — no GPT estimation).")
    return "\n".join(report_parts)


# ═══════════════════════════════════════════════════════════════════════════════
# ADVANCED ANALYTICS — Pandas / NumPy / SciPy
# ═══════════════════════════════════════════════════════════════════════════════

def _require_pandas():
    if not _PANDAS_AVAILABLE:
        raise ImportError(
            "Advanced analytics require pandas and numpy.\n"
            "Install them with:  pip install pandas numpy scipy"
        )


def _load_excel_df(file_path, target_sheet=None):
    """Load an Excel file into a dict of {sheet_name: DataFrame} using pandas."""
    _require_pandas()
    if target_sheet:
        df = pd.read_excel(file_path, sheet_name=target_sheet, header=None)
        return {target_sheet: df}
    return pd.read_excel(file_path, sheet_name=None, header=None)


def _detect_header_and_clean(df):
    """Auto-detect the header row (most non-null values in first 3 rows) and return cleaned df."""
    best_row, best_score = 0, 0
    for r in range(min(3, len(df))):
        score = df.iloc[r].notna().sum()
        if score > best_score:
            best_score, best_row = score, r
    df.columns = df.iloc[best_row].astype(str).str.strip()
    df = df.iloc[best_row + 1:].reset_index(drop=True)
    df = df.dropna(how="all")
    # Deduplicate column names
    seen = {}
    new_cols = []
    for c in df.columns:
        if c in seen:
            seen[c] += 1
            new_cols.append(f"{c}.{seen[c]}")
        else:
            seen[c] = 0
            new_cols.append(c)
    df.columns = new_cols
    return df


def compute_excel_advanced_stats(file_path, target_sheet=None, filter_col=None, filter_val=None):
    """Full NumPy/Pandas descriptive statistics: mean, median, mode, std, variance,
    skewness, kurtosis, percentiles (5/25/50/75/95/99), IQR, CV%, missing count/%, unique count.
    """
    _require_pandas()
    all_dfs = _load_excel_df(file_path, target_sheet)
    report_parts = [
        "ADVANCED STATISTICAL REPORT  (Pandas + NumPy)",
        f"File: {os.path.basename(file_path)}",
        "=" * 90,
    ]

    for sheet_name, raw_df in all_dfs.items():
        try:
            df = _detect_header_and_clean(raw_df)
        except Exception as exc:
            report_parts.append(f"\n[Sheet: {sheet_name}] Error reading: {exc}")
            continue

        # Apply filter
        if filter_col:
            matched_col = next((c for c in df.columns if filter_col.lower() in c.lower()), None)
            if matched_col:
                if filter_val:
                    mask = df[matched_col].astype(str).str.lower().str.contains(filter_val.lower(), na=False)
                    df = df[mask]
                else:
                    df = df[df[matched_col].notna() & (df[matched_col].astype(str).str.strip() != "")]

        numeric_df = df.select_dtypes(include="number")
        if numeric_df.empty:
            report_parts.append(f"\n[Sheet: {sheet_name}] No numeric columns found.")
            continue

        total_rows = len(df)
        report_parts.append(f"\n{'─' * 90}")
        report_parts.append(f"Sheet: {sheet_name}   ({total_rows:,} rows, {len(numeric_df.columns)} numeric columns)")
        report_parts.append(f"{'─' * 90}")

        COL_W = 13
        HDR_W = 30
        headers = ["Count", "Missing", "Miss%", "Unique", "Mean", "Median", "Mode",
                   "Std Dev", "Variance", "CV%", "Min", "P25", "P75", "P95", "P99", "Max", "IQR", "Skew", "Kurtosis"]
        hdr_line = f"  {'Column':<{HDR_W}}" + "".join(f"  {h:>{COL_W}}" for h in headers)
        sep_line = f"  {'─'*HDR_W}" + ("  " + "─" * COL_W) * len(headers)
        report_parts.extend([hdr_line, sep_line])

        for col in numeric_df.columns:
            s = numeric_df[col].dropna()
            n       = len(s)
            missing = total_rows - n
            miss_pct= (missing / total_rows * 100) if total_rows > 0 else 0.0
            unique  = numeric_df[col].nunique()
            if n == 0:
                row = f"  {col[:HDR_W-1]:<{HDR_W}}" + f"  {'0':>{COL_W}}" * len(headers)
                report_parts.append(row)
                continue
            mean_v  = s.mean()
            median_v= s.median()
            try:
                mode_v = s.mode().iloc[0]
                mode_s = _fmt_num(mode_v)
            except Exception:
                mode_s = "N/A"
            std_v   = s.std()
            var_v   = s.var()
            cv_v    = (std_v / mean_v * 100) if mean_v != 0 else float("nan")
            mn_v    = s.min()
            mx_v    = s.max()
            p25     = s.quantile(0.25)
            p75     = s.quantile(0.75)
            p95     = s.quantile(0.95)
            p99     = s.quantile(0.99)
            iqr_v   = p75 - p25
            skew_v  = s.skew()
            kurt_v  = s.kurt()

            def _f(v):
                try:
                    if abs(v) >= 1e6 or (abs(v) < 0.001 and v != 0):
                        return f"{v:.3e}"
                    return f"{v:,.3f}"
                except Exception:
                    return "N/A"

            vals = [
                f"{n:,}", f"{missing:,}", f"{miss_pct:.1f}%", f"{unique:,}",
                _f(mean_v), _f(median_v), mode_s,
                _f(std_v), _f(var_v), f"{cv_v:.1f}%" if not (cv_v != cv_v) else "N/A",
                _f(mn_v), _f(p25), _f(p75), _f(p95), _f(p99), _f(mx_v), _f(iqr_v),
                _f(skew_v), _f(kurt_v),
            ]
            row = f"  {col[:HDR_W-1]:<{HDR_W}}" + "".join(f"  {v:>{COL_W}}" for v in vals)
            report_parts.append(row)

        report_parts.append("")
        report_parts.append("  Skew interpretation: |skew| < 0.5 = symmetric, 0.5–1.0 = moderate, >1.0 = highly skewed")
        report_parts.append("  Kurtosis: >0 = heavy tails (leptokurtic), <0 = light tails (platykurtic)")
        report_parts.append("  CV% = Coefficient of Variation (std/mean*100) — lower = more uniform data")

    report_parts.append(f"\n{'=' * 90}")
    report_parts.append("Computed using pandas + numpy — exact arithmetic.")
    return "\n".join(report_parts)


def compute_excel_pivot(file_path, target_sheet=None, index_col=None, values_col=None,
                        agg_funcs=None, filter_col=None, filter_val=None):
    """Pandas-powered pivot table: group by index_col, aggregate values_col with multiple functions.

    agg_funcs: list of strings e.g. ['sum', 'mean', 'count', 'min', 'max', 'std', 'median']
    If values_col is None, applies to all numeric columns.
    """
    _require_pandas()
    if not index_col:
        return "Error: Please specify a Group/Index column for the pivot table."
    agg_funcs = agg_funcs or ["sum", "mean", "count", "min", "max", "std"]

    all_dfs = _load_excel_df(file_path, target_sheet)
    report_parts = [
        "PIVOT TABLE REPORT  (pandas.pivot_table)",
        f"File: {os.path.basename(file_path)}",
        f"Index (Group By): [{index_col}]",
        f"Values: [{values_col or 'All numeric'}]",
        f"Aggregations: {', '.join(agg_funcs)}",
        "=" * 90,
    ]

    for sheet_name, raw_df in all_dfs.items():
        try:
            df = _detect_header_and_clean(raw_df)
        except Exception as exc:
            report_parts.append(f"\n[Sheet: {sheet_name}] Error: {exc}")
            continue

        # Find index column (partial match)
        matched_idx = next((c for c in df.columns if index_col.lower() in c.lower()), None)
        if not matched_idx:
            report_parts.append(f"\n[Sheet: {sheet_name}] Column [{index_col}] not found.")
            continue

        # Apply filter
        if filter_col:
            matched_filter = next((c for c in df.columns if filter_col.lower() in c.lower()), None)
            if matched_filter:
                if filter_val:
                    mask = df[matched_filter].astype(str).str.lower().str.contains(filter_val.lower(), na=False)
                    df = df[mask]

        # Determine value columns
        numeric_cols = list(df.select_dtypes(include="number").columns)
        if values_col:
            matched_val = [c for c in numeric_cols if values_col.lower() in c.lower()]
            if not matched_val:
                report_parts.append(f"\n[Sheet: {sheet_name}] Values column [{values_col}] not found in numeric columns.")
                continue
            numeric_cols = matched_val

        if not numeric_cols:
            report_parts.append(f"\n[Sheet: {sheet_name}] No numeric columns to aggregate.")
            continue

        # Convert numeric columns
        for col in numeric_cols:
            df[col] = pd.to_numeric(df[col], errors="coerce")

        # Build pivot
        try:
            pivot = pd.pivot_table(
                df, index=matched_idx, values=numeric_cols,
                aggfunc=agg_funcs, margins=True, margins_name="TOTAL",
                observed=True,
            )
        except Exception as exc:
            report_parts.append(f"\n[Sheet: {sheet_name}] Pivot error: {exc}")
            continue

        report_parts.append(f"\n{'─' * 90}")
        report_parts.append(f"Sheet: {sheet_name}   ({len(df):,} rows matched)")
        report_parts.append(f"{'─' * 90}")

        # Format the pivot as text
        try:
            pivot_str = pivot.to_string(float_format=lambda x: f"{x:,.3f}" if x == x else "NaN")
            report_parts.append(pivot_str)
        except Exception:
            report_parts.append(str(pivot))

    report_parts.append(f"\n{'=' * 90}")
    report_parts.append("Pivot table computed using pandas — exact arithmetic.")
    return "\n".join(report_parts)


def compute_excel_correlation(file_path, target_sheet=None, method="pearson",
                              filter_col=None, filter_val=None):
    """Compute correlation matrix for all numeric columns.

    method: 'pearson' | 'spearman' | 'kendall'
    """
    _require_pandas()
    all_dfs = _load_excel_df(file_path, target_sheet)
    report_parts = [
        f"CORRELATION MATRIX  ({method.title()} method — pandas + numpy)",
        f"File: {os.path.basename(file_path)}",
        f"Method: {method.title()}",
        "=" * 90,
        "Interpretation: 1.0 = perfect positive, -1.0 = perfect negative, 0 = no linear relationship",
        "|r| ≥ 0.8 = strong   |r| 0.5–0.8 = moderate   |r| 0.3–0.5 = weak   |r| < 0.3 = negligible",
        "=" * 90,
    ]

    for sheet_name, raw_df in all_dfs.items():
        try:
            df = _detect_header_and_clean(raw_df)
        except Exception as exc:
            report_parts.append(f"\n[Sheet: {sheet_name}] Error: {exc}")
            continue

        if filter_col:
            matched_filter = next((c for c in df.columns if filter_col.lower() in c.lower()), None)
            if matched_filter and filter_val:
                mask = df[matched_filter].astype(str).str.lower().str.contains(filter_val.lower(), na=False)
                df = df[mask]

        numeric_df = df.select_dtypes(include="number").dropna(axis=1, how="all")
        if len(numeric_df.columns) < 2:
            report_parts.append(f"\n[Sheet: {sheet_name}] Need ≥ 2 numeric columns for correlation.")
            continue

        try:
            corr = numeric_df.corr(method=method)
        except Exception as exc:
            report_parts.append(f"\n[Sheet: {sheet_name}] Correlation error: {exc}")
            continue

        report_parts.append(f"\n{'─' * 90}")
        report_parts.append(f"Sheet: {sheet_name}   ({len(df):,} rows, {len(numeric_df.columns)} numeric columns)")
        report_parts.append(f"{'─' * 90}")

        col_names = list(corr.columns)
        W = max(12, max(len(c) for c in col_names) + 2)
        HDR_W = 28
        hdr = f"  {'Column':<{HDR_W}}" + "".join(f"  {c[:W]:>{W}}" for c in col_names)
        report_parts.append(hdr)
        report_parts.append(f"  {'─'*HDR_W}" + ("  " + "─" * W) * len(col_names))

        for row_col in col_names:
            row_str = f"  {row_col[:HDR_W-1]:<{HDR_W}}"
            for val_col in col_names:
                v = corr.loc[row_col, val_col]
                cell = f"{v:+.3f}" if v == v else "  NaN"
                row_str += f"  {cell:>{W}}"
            report_parts.append(row_str)

        # Highlight strongest correlations (excluding diagonal)
        strong = []
        for i, c1 in enumerate(col_names):
            for c2 in col_names[i + 1:]:
                r = corr.loc[c1, c2]
                if r == r and abs(r) >= 0.5:
                    strength = "STRONG" if abs(r) >= 0.8 else "MODERATE"
                    direction = "positive" if r > 0 else "negative"
                    strong.append(f"  {c1} ↔ {c2}: r={r:+.3f} ({strength} {direction})")
        if strong:
            report_parts.append("\n  Notable Correlations (|r| ≥ 0.5):")
            report_parts.extend(strong)

    report_parts.append(f"\n{'=' * 90}")
    report_parts.append(f"Computed using pandas.DataFrame.corr(method='{method}').")
    return "\n".join(report_parts)


def compute_excel_outliers(file_path, target_sheet=None, method="iqr", threshold=1.5,
                           filter_col=None, filter_val=None):
    """Detect outliers using IQR (fence method) or Z-score.

    method:    'iqr'     → points outside Q1 - threshold*IQR  or  Q3 + threshold*IQR
               'zscore'  → points where |z| > threshold (default 3.0 for this method)
    threshold: 1.5 (IQR standard) or 3.0 (Z-score standard)
    """
    _require_pandas()
    all_dfs = _load_excel_df(file_path, target_sheet)
    report_parts = [
        f"OUTLIER DETECTION REPORT  (Method: {method.upper()}, threshold={threshold})",
        f"File: {os.path.basename(file_path)}",
        "=" * 90,
        "IQR Fences: Lower = Q1 − threshold×IQR,  Upper = Q3 + threshold×IQR",
        "Z-Score: Points with |z| > threshold are flagged as outliers",
        "=" * 90,
    ]

    for sheet_name, raw_df in all_dfs.items():
        try:
            df = _detect_header_and_clean(raw_df)
        except Exception as exc:
            report_parts.append(f"\n[Sheet: {sheet_name}] Error: {exc}")
            continue

        if filter_col:
            matched_filter = next((c for c in df.columns if filter_col.lower() in c.lower()), None)
            if matched_filter and filter_val:
                mask = df[matched_filter].astype(str).str.lower().str.contains(filter_val.lower(), na=False)
                df = df[mask]

        numeric_df = df.select_dtypes(include="number")
        if numeric_df.empty:
            report_parts.append(f"\n[Sheet: {sheet_name}] No numeric columns found.")
            continue

        report_parts.append(f"\n{'─' * 90}")
        report_parts.append(f"Sheet: {sheet_name}   ({len(df):,} rows)")
        report_parts.append(f"{'─' * 90}")

        total_outliers = 0
        for col in numeric_df.columns:
            s = numeric_df[col].dropna()
            if len(s) < 4:
                continue

            if method == "iqr":
                q1, q3 = s.quantile(0.25), s.quantile(0.75)
                iqr = q3 - q1
                lower = q1 - threshold * iqr
                upper = q3 + threshold * iqr
                outlier_mask = (s < lower) | (s > upper)
                outliers = s[outlier_mask]
                fence_info = f"Fences: [{lower:,.3f}, {upper:,.3f}]  Q1={q1:,.3f}  Q3={q3:,.3f}  IQR={iqr:,.3f}"
            else:  # zscore
                z = (s - s.mean()) / s.std()
                outlier_mask = z.abs() > threshold
                outliers = s[outlier_mask]
                fence_info = f"Mean={s.mean():,.3f}  Std={s.std():,.3f}  |Z| threshold={threshold}"

            n_out = len(outliers)
            pct = n_out / len(s) * 100
            total_outliers += n_out

            status = "⚠ OUTLIERS FOUND" if n_out > 0 else "✓ Clean"
            report_parts.append(f"\n  [{col}]  {status}  — {n_out} outlier(s) / {len(s):,} values ({pct:.1f}%)")
            report_parts.append(f"    {fence_info}")
            if n_out > 0:
                sample = sorted(outliers.values.tolist())
                display = sample[:20]
                vals_str = ", ".join(_fmt_num(v) for v in display)
                if len(sample) > 20:
                    vals_str += f" ... +{len(sample)-20} more"
                report_parts.append(f"    Outlier values: {vals_str}")

        report_parts.append(f"\n  Total outliers across all columns: {total_outliers:,}")

    report_parts.append(f"\n{'=' * 90}")
    report_parts.append(f"Outlier detection using {method.upper()} method (threshold={threshold}).")
    return "\n".join(report_parts)


def compute_excel_data_quality(file_path, target_sheet=None):
    """Data quality report: missing%, dtype, unique count, duplicate rows, constant columns."""
    _require_pandas()
    all_dfs = _load_excel_df(file_path, target_sheet)
    report_parts = [
        "DATA QUALITY REPORT  (pandas)",
        f"File: {os.path.basename(file_path)}",
        "=" * 90,
    ]

    for sheet_name, raw_df in all_dfs.items():
        try:
            df = _detect_header_and_clean(raw_df)
        except Exception as exc:
            report_parts.append(f"\n[Sheet: {sheet_name}] Error: {exc}")
            continue

        n_rows = len(df)
        n_cols = len(df.columns)
        dup_rows = int(df.duplicated().sum())
        fully_empty_rows = int(df.isna().all(axis=1).sum())

        report_parts.append(f"\n{'─' * 90}")
        report_parts.append(
            f"Sheet: {sheet_name}   {n_rows:,} rows × {n_cols} columns  |  "
            f"Duplicate rows: {dup_rows:,} ({dup_rows/n_rows*100:.1f}%)  |  "
            f"Fully empty rows: {fully_empty_rows:,}"
        )
        report_parts.append(f"{'─' * 90}")

        COL_W = 10
        HDR_W = 32
        hdr = (f"  {'Column':<{HDR_W}}  {'Inferred Type':<14}  "
               f"{'Non-Null':>{COL_W}}  {'Missing':>{COL_W}}  {'Miss%':>{COL_W}}  "
               f"{'Unique':>{COL_W}}  {'Unique%':>{COL_W}}  {'Constant?':>{COL_W}}  {'Sample Values'}")
        report_parts.append(hdr)
        report_parts.append("  " + "─" * 120)

        for col in df.columns:
            s = df[col]
            n_nonnull = int(s.notna().sum())
            n_miss    = n_rows - n_nonnull
            miss_pct  = n_miss / n_rows * 100 if n_rows > 0 else 0.0
            n_unique  = int(s.nunique())
            unique_pct= n_unique / n_rows * 100 if n_rows > 0 else 0.0
            is_const  = "YES" if n_unique <= 1 else "no"

            # Infer type
            numeric_s = pd.to_numeric(s.dropna(), errors="coerce")
            if numeric_s.notna().sum() / max(n_nonnull, 1) >= 0.8:
                dtype_label = "Numeric"
            else:
                dt_sample = s.dropna().head(50)
                try:
                    pd.to_datetime(dt_sample, infer_datetime_format=True, errors="raise")
                    dtype_label = "DateTime"
                except Exception:
                    dtype_label = "Text/Category"

            # Sample values (first 3 unique non-null)
            sample_vals = [str(v) for v in s.dropna().unique()[:3]]
            sample_str = ", ".join(sample_vals)[:50]

            report_parts.append(
                f"  {col[:HDR_W-1]:<{HDR_W}}  {dtype_label:<14}  "
                f"{n_nonnull:>{COL_W},}  {n_miss:>{COL_W},}  {miss_pct:>{COL_W}.1f}%  "
                f"{n_unique:>{COL_W},}  {unique_pct:>{COL_W}.1f}%  {is_const:>{COL_W}}  {sample_str}"
            )

        # Recommendations
        report_parts.append("")
        high_miss = [col for col in df.columns if df[col].isna().mean() > 0.3]
        const_cols = [col for col in df.columns if df[col].nunique() <= 1]
        high_card  = [col for col in df.columns if df[col].nunique() > n_rows * 0.95 and n_rows > 10]
        if high_miss:
            report_parts.append(f"  ⚠ High missing (>30%): {', '.join(high_miss[:10])}")
        if const_cols:
            report_parts.append(f"  ⚠ Constant/empty columns: {', '.join(const_cols[:10])}")
        if high_card:
            report_parts.append(f"  ℹ High-cardinality (likely ID) columns: {', '.join(high_card[:10])}")
        if dup_rows > 0:
            report_parts.append(f"  ⚠ {dup_rows:,} duplicate rows detected — consider deduplication.")
        if not high_miss and not const_cols and dup_rows == 0:
            report_parts.append("  ✓ No major data quality issues detected.")

    report_parts.append(f"\n{'=' * 90}")
    report_parts.append("Data quality report computed using pandas.")
    return "\n".join(report_parts)


def compute_excel_frequency(file_path, target_sheet=None, col_name=None,
                            top_n=30, filter_col=None, filter_val=None):
    """Frequency distribution / value counts for a categorical or numeric column.

    Also computes histogram bins for numeric columns and shows cumulative %.
    """
    _require_pandas()
    if not col_name:
        return "Error: Please specify a column name for frequency distribution."

    all_dfs = _load_excel_df(file_path, target_sheet)
    report_parts = [
        f"FREQUENCY DISTRIBUTION  — Column: [{col_name}]",
        f"File: {os.path.basename(file_path)}",
        "=" * 80,
    ]

    for sheet_name, raw_df in all_dfs.items():
        try:
            df = _detect_header_and_clean(raw_df)
        except Exception as exc:
            report_parts.append(f"\n[Sheet: {sheet_name}] Error: {exc}")
            continue

        matched_col = next((c for c in df.columns if col_name.lower() in c.lower()), None)
        if not matched_col:
            continue

        if filter_col:
            matched_filter = next((c for c in df.columns if filter_col.lower() in c.lower()), None)
            if matched_filter and filter_val:
                mask = df[matched_filter].astype(str).str.lower().str.contains(filter_val.lower(), na=False)
                df = df[mask]

        series = df[matched_col].dropna()
        if series.empty:
            report_parts.append(f"\n[Sheet: {sheet_name}] No data in column [{matched_col}].")
            continue

        report_parts.append(f"\n{'─' * 80}")
        report_parts.append(f"Sheet: {sheet_name}   Column: [{matched_col}]   ({len(series):,} non-null values)")
        report_parts.append(f"{'─' * 80}")

        # Detect if numeric → histogram bins
        numeric_s = pd.to_numeric(series, errors="coerce")
        is_numeric = numeric_s.notna().sum() / len(series) >= 0.8

        if is_numeric:
            s = numeric_s.dropna()
            n_bins = min(20, max(5, int(len(s) ** 0.5)))
            counts, bin_edges = np.histogram(s, bins=n_bins)
            total = counts.sum()
            cumulative = 0
            report_parts.append(f"  Numeric histogram ({n_bins} bins):")
            report_parts.append(f"  {'Bin Range':<30} {'Count':>8} {'%':>8} {'Cumul%':>8}  Bar")
            report_parts.append(f"  {'─'*30} {'─'*8} {'─'*8} {'─'*8}  {'─'*30}")
            for i in range(len(counts)):
                lo, hi = bin_edges[i], bin_edges[i + 1]
                cnt = counts[i]
                pct = cnt / total * 100 if total > 0 else 0
                cumulative += pct
                bar = "█" * min(30, int(pct / 2))
                range_str = f"{lo:,.2f} – {hi:,.2f}"
                report_parts.append(f"  {range_str:<30} {cnt:>8,} {pct:>7.1f}% {cumulative:>7.1f}%  {bar}")
            report_parts.append(f"\n  Summary: min={s.min():,.3f}  max={s.max():,.3f}  "
                                 f"mean={s.mean():,.3f}  median={s.median():,.3f}  std={s.std():,.3f}")
        else:
            # Categorical value counts
            counts = series.astype(str).value_counts()
            total = counts.sum()
            cumulative = 0
            report_parts.append(f"  Top {top_n} values  (categorical):")
            report_parts.append(f"  {'Value':<35} {'Count':>8} {'%':>8} {'Cumul%':>8}  Bar")
            report_parts.append(f"  {'─'*35} {'─'*8} {'─'*8} {'─'*8}  {'─'*30}")
            for val, cnt in counts.head(top_n).items():
                pct = cnt / total * 100 if total > 0 else 0
                cumulative += pct
                bar = "█" * min(30, int(pct / 2))
                report_parts.append(f"  {str(val)[:34]:<35} {cnt:>8,} {pct:>7.1f}% {cumulative:>7.1f}%  {bar}")
            if len(counts) > top_n:
                report_parts.append(f"  ... and {len(counts) - top_n} more unique values")

    report_parts.append(f"\n{'=' * 80}")
    report_parts.append("Frequency distribution computed using pandas + numpy.")
    return "\n".join(report_parts)


def compute_excel_regression(file_path, target_sheet=None, x_col=None, y_col=None,
                             filter_col=None, filter_val=None):
    """Simple and multiple linear regression between columns using numpy/scipy.

    x_col: independent variable column name (partial match supported)
    y_col: dependent variable (target) column name
    """
    _require_pandas()
    if not x_col or not y_col:
        return "Error: Please specify both X (independent) and Y (dependent) column names."

    all_dfs = _load_excel_df(file_path, target_sheet)
    report_parts = [
        f"LINEAR REGRESSION REPORT  (numpy + scipy)",
        f"File: {os.path.basename(file_path)}",
        f"X (independent): [{x_col}]   →   Y (dependent): [{y_col}]",
        "=" * 80,
    ]

    for sheet_name, raw_df in all_dfs.items():
        try:
            df = _detect_header_and_clean(raw_df)
        except Exception as exc:
            report_parts.append(f"\n[Sheet: {sheet_name}] Error: {exc}")
            continue

        matched_x = next((c for c in df.columns if x_col.lower() in c.lower()), None)
        matched_y = next((c for c in df.columns if y_col.lower() in c.lower()), None)

        if not matched_x or not matched_y:
            report_parts.append(f"\n[Sheet: {sheet_name}] Column(s) not found (X={matched_x}, Y={matched_y}).")
            continue

        if filter_col:
            matched_filter = next((c for c in df.columns if filter_col.lower() in c.lower()), None)
            if matched_filter and filter_val:
                mask = df[matched_filter].astype(str).str.lower().str.contains(filter_val.lower(), na=False)
                df = df[mask]

        pair = df[[matched_x, matched_y]].apply(pd.to_numeric, errors="coerce").dropna()
        if len(pair) < 3:
            report_parts.append(f"\n[Sheet: {sheet_name}] Not enough data points ({len(pair)}) for regression.")
            continue

        x = pair[matched_x].values
        y = pair[matched_y].values

        if _SCIPY_AVAILABLE:
            result = scipy_stats.linregress(x, y)
            slope, intercept, r_value, p_value, std_err = (
                result.slope, result.intercept, result.rvalue, result.pvalue, result.stderr
            )
        else:
            # Fallback using numpy polyfit
            coeffs = np.polyfit(x, y, 1)
            slope, intercept = coeffs[0], coeffs[1]
            y_pred = slope * x + intercept
            ss_res = np.sum((y - y_pred) ** 2)
            ss_tot = np.sum((y - np.mean(y)) ** 2)
            r_value = np.sqrt(1 - ss_res / ss_tot) if ss_tot != 0 else 0.0
            p_value = float("nan")
            std_err = float("nan")

        r2 = r_value ** 2
        report_parts.append(f"\n{'─' * 80}")
        report_parts.append(f"Sheet: {sheet_name}   ({len(pair):,} data points)")
        report_parts.append(f"{'─' * 80}")
        report_parts.append(f"  Equation:       Y = {slope:+.6f} × X  {intercept:+.6f}")
        report_parts.append(f"  Slope:          {slope:.6f}  (change in Y per unit change in X)")
        report_parts.append(f"  Intercept:      {intercept:.6f}")
        report_parts.append(f"  R (correlation):{r_value:+.4f}")
        report_parts.append(f"  R² (fit):       {r2:.4f}  ({r2*100:.1f}% of variance explained)")
        report_parts.append(f"  Std Error:      {std_err:.6f}" if std_err == std_err else "  Std Error:      N/A")
        report_parts.append(f"  P-value:        {p_value:.6g}" if p_value == p_value else "  P-value:        N/A (install scipy)")

        if p_value == p_value:
            significance = "SIGNIFICANT (p < 0.05)" if p_value < 0.05 else "NOT significant (p ≥ 0.05)"
            report_parts.append(f"  Significance:   {significance}")

        # Predictions at key percentiles of X
        report_parts.append(f"\n  Predictions:")
        for pct in [0, 25, 50, 75, 100]:
            xv = np.percentile(x, pct)
            yv = slope * xv + intercept
            report_parts.append(f"    When X = {xv:,.3f} (P{pct:02d}):  Y ≈ {yv:,.3f}")

    report_parts.append(f"\n{'=' * 80}")
    report_parts.append("Computed using numpy.polyfit / scipy.stats.linregress.")
    return "\n".join(report_parts)


def compute_excel_moving_avg(file_path, target_sheet=None, value_col=None, window=7,
                             group_col=None, filter_col=None, filter_val=None):
    """Rolling / moving average, cumulative sum, and trend analysis.

    value_col: numeric column to analyze
    window:    rolling window size (e.g. 7 for 7-day rolling average)
    group_col: if set, show per-group rolling stats
    """
    _require_pandas()
    if not value_col:
        return "Error: Please specify a Value column for rolling/moving average."

    all_dfs = _load_excel_df(file_path, target_sheet)
    report_parts = [
        f"ROLLING / MOVING AVERAGE  (window={window})",
        f"File: {os.path.basename(file_path)}",
        f"Value column: [{value_col}]",
        "=" * 80,
    ]

    for sheet_name, raw_df in all_dfs.items():
        try:
            df = _detect_header_and_clean(raw_df)
        except Exception as exc:
            report_parts.append(f"\n[Sheet: {sheet_name}] Error: {exc}")
            continue

        matched_val = next((c for c in df.columns if value_col.lower() in c.lower()), None)
        if not matched_val:
            continue

        if filter_col:
            matched_filter = next((c for c in df.columns if filter_col.lower() in c.lower()), None)
            if matched_filter and filter_val:
                mask = df[matched_filter].astype(str).str.lower().str.contains(filter_val.lower(), na=False)
                df = df[mask]

        df[matched_val] = pd.to_numeric(df[matched_val], errors="coerce")

        report_parts.append(f"\n{'─' * 80}")
        report_parts.append(f"Sheet: {sheet_name}   Column: [{matched_val}]   Rows: {len(df):,}")
        report_parts.append(f"{'─' * 80}")

        def _analyze_series(s, label=""):
            s = s.dropna()
            if len(s) == 0:
                return [f"  {label} No data."]
            rolling_avg = s.rolling(window=window, min_periods=1).mean()
            cum_sum     = s.cumsum()
            lines = [
                f"  {label}Total rows analyzed: {len(s):,}",
                f"  {label}Sum:                 {s.sum():,.3f}",
                f"  {label}Cumulative (last):   {cum_sum.iloc[-1]:,.3f}",
                f"  {label}Rolling avg (last):  {rolling_avg.iloc[-1]:,.3f}  (window={window})",
                f"  {label}Rolling avg (mean):  {rolling_avg.mean():,.3f}",
                f"  {label}Rolling avg (min):   {rolling_avg.min():,.3f}",
                f"  {label}Rolling avg (max):   {rolling_avg.max():,.3f}",
            ]
            # Trend: compare first-half vs second-half mean
            mid = len(s) // 2
            if mid > 0:
                first_half = s.iloc[:mid].mean()
                second_half = s.iloc[mid:].mean()
                chg = second_half - first_half
                trend = "↑ INCREASING" if chg > 0 else ("↓ DECREASING" if chg < 0 else "→ STABLE")
                lines.append(f"  {label}Trend (1H→2H):       {trend}  (Δ{chg:+,.3f}   "
                              f"1H mean={first_half:,.3f}, 2H mean={second_half:,.3f})")

            # Show rolling avg sample (first 10 + last 10)
            lines.append(f"\n  {label}Rolling Average Sample (first 10 rows):")
            for idx, (raw_v, roll_v) in enumerate(zip(s.values[:10], rolling_avg.values[:10])):
                lines.append(f"    Row {idx+1:>4}: value={raw_v:>12,.3f}  rolling_avg={roll_v:>12,.3f}")
            if len(s) > 10:
                lines.append(f"    ... ({len(s) - 10:,} more rows) ...")
            return lines

        if group_col:
            matched_grp = next((c for c in df.columns if group_col.lower() in c.lower()), None)
            if matched_grp:
                for grp_val, grp_df in df.groupby(matched_grp, sort=True):
                    grp_label = f"[{matched_grp}={grp_val}]  "
                    report_parts.extend(_analyze_series(grp_df[matched_val], label=grp_label))
                    report_parts.append("")
            else:
                report_parts.extend(_analyze_series(df[matched_val]))
        else:
            report_parts.extend(_analyze_series(df[matched_val]))

    report_parts.append(f"\n{'=' * 80}")
    report_parts.append("Rolling stats computed using pandas.Series.rolling().")
    return "\n".join(report_parts)


# ── Advanced analytics dispatcher ───────────────────────────────────────────

def _run_advanced_analytics(file_path, target_sheet, mode, params, question=""):
    """Background-dispatch helper for all advanced analytics modes."""
    mode_labels = {
        "advanced_stats":  "Advanced Stats (NumPy/Pandas)",
        "pivot":           "Pivot Table",
        "correlation":     "Correlation Matrix",
        "outliers":        "Outlier Detection",
        "data_quality":    "Data Quality Report",
        "frequency":       "Frequency Distribution",
        "regression":      "Linear Regression",
        "moving_avg":      "Rolling / Moving Average",
    }
    label = mode_labels.get(mode, mode)

    def worker(_progress):
        _progress(f"Running {label}...")
        if mode == "advanced_stats":
            return compute_excel_advanced_stats(
                file_path, target_sheet,
                filter_col=params.get("filter_col"),
                filter_val=params.get("filter_val"),
            )
        elif mode == "pivot":
            return compute_excel_pivot(
                file_path, target_sheet,
                index_col=params.get("index_col"),
                values_col=params.get("values_col"),
                agg_funcs=[f.strip() for f in params.get("agg_funcs", "sum,mean,count").split(",") if f.strip()],
                filter_col=params.get("filter_col"),
                filter_val=params.get("filter_val"),
            )
        elif mode == "correlation":
            return compute_excel_correlation(
                file_path, target_sheet,
                method=params.get("corr_method", "pearson"),
                filter_col=params.get("filter_col"),
                filter_val=params.get("filter_val"),
            )
        elif mode == "outliers":
            return compute_excel_outliers(
                file_path, target_sheet,
                method=params.get("outlier_method", "iqr"),
                threshold=float(params.get("threshold", 1.5)),
                filter_col=params.get("filter_col"),
                filter_val=params.get("filter_val"),
            )
        elif mode == "data_quality":
            return compute_excel_data_quality(file_path, target_sheet)
        elif mode == "frequency":
            return compute_excel_frequency(
                file_path, target_sheet,
                col_name=params.get("col_name"),
                top_n=int(params.get("top_n", 30)),
                filter_col=params.get("filter_col"),
                filter_val=params.get("filter_val"),
            )
        elif mode == "regression":
            return compute_excel_regression(
                file_path, target_sheet,
                x_col=params.get("x_col"),
                y_col=params.get("y_col"),
                filter_col=params.get("filter_col"),
                filter_val=params.get("filter_val"),
            )
        elif mode == "moving_avg":
            return compute_excel_moving_avg(
                file_path, target_sheet,
                value_col=params.get("value_col"),
                window=int(params.get("window", 7)),
                group_col=params.get("group_col") or None,
                filter_col=params.get("filter_col"),
                filter_val=params.get("filter_val"),
            )
        raise ValueError(f"Unknown analytics mode: {mode}")

    def on_success(result_text):
        gpt_response.config(state=tk.NORMAL)
        gpt_response.delete(1.0, tk.END)
        gpt_response.insert(tk.END, result_text)
        gpt_response.config(state=tk.DISABLED)

        sb = globals().get("status_bar")
        base_msg = f"{label} ready — {os.path.basename(file_path)}"

        if question:
            if sb:
                sb.config(text=base_msg + " | Sending to GPT...", fg="#0044a9")

            def gpt_worker(_p):
                _p(f"Asking GPT to interpret {label}...")
                messages = [
                    {"role": "system", "content": SYSTEM_PROMPT},
                    {
                        "role": "user",
                        "content": (
                            f"The following is a Python-computed {label} for the Excel file: "
                            f"{os.path.basename(file_path)}\n\n"
                            f"{result_text}\n\n"
                            f"User question: {question}"
                        ),
                    },
                ]
                return request_gpt_content(messages)

            def gpt_on_success(gpt_answer):
                combined = (
                    f"[{label} — {os.path.basename(file_path)}]\n\n"
                    f"{result_text}\n\n"
                    f"{'─'*70}\n[GPT Interpretation]\n\n{gpt_answer}"
                )
                gpt_response.config(state=tk.NORMAL)
                gpt_response.delete(1.0, tk.END)
                gpt_response.insert(tk.END, combined)
                gpt_response.config(state=tk.DISABLED)
                append_conversation_turn(question, gpt_answer)
                sb2 = globals().get("status_bar")
                if sb2:
                    sb2.config(text=f"{label} + GPT ready — {os.path.basename(file_path)}", fg="#2e7d32")

            run_desktop_background_task(
                f"Asking GPT to interpret {label}...",
                gpt_worker, gpt_on_success, error_title="GPT Error"
            )
        else:
            if sb:
                sb.config(text=base_msg + " | Type a question and click Run to get GPT interpretation", fg="#2e7d32")

    run_desktop_background_task(
        f"Running {label}...", worker, on_success, error_title=f"{label} Error"
    )


def _run_grouped_stats(file_path, target_sheet, group_col, col_filter=None):
    """Internal: run compute_excel_grouped in background and display results."""
    sb = globals().get("status_bar")
    if sb:
        col_desc = f" | columns: {col_filter}" if col_filter else ""
        sb.config(text=f"Grouping by [{group_col}]{col_desc}...", fg="#0044a9")
    root.update_idletasks()

    def worker(_progress):
        _progress(f"Grouping rows by [{group_col}]...")
        return compute_excel_grouped(file_path, group_col, target_sheet=target_sheet, col_filter=col_filter)

    def on_success(stats_text):
        qw = globals().get("question_entry")
        question = qw.get(1.0, tk.END).strip() if qw else ""

        gpt_response.config(state=tk.NORMAL)
        gpt_response.delete(1.0, tk.END)
        gpt_response.insert(tk.END, stats_text)
        gpt_response.config(state=tk.DISABLED)

        sb2 = globals().get("status_bar")
        base_msg = f"Grouped by [{group_col}] — {os.path.basename(file_path)}"

        if question:
            if sb2:
                sb2.config(text=base_msg + " | Sending to GPT...", fg="#0044a9")

            def gpt_worker(_p):
                _p("Sending grouped stats + question to GPT...")
                messages = [
                    {"role": "system", "content": SYSTEM_PROMPT},
                    {
                        "role": "user",
                        "content": (
                            f"The following are exact Python-computed grouped statistics for: "
                            f"{os.path.basename(file_path)}\n\n"
                            f"{stats_text}\n\n"
                            f"User question: {question}"
                        ),
                    },
                ]
                return request_gpt_content(messages)

            def gpt_on_success(gpt_answer):
                combined = (
                    f"[Grouped stats — {os.path.basename(file_path)}]\n\n"
                    f"{stats_text}\n\n"
                    f"{'─'*70}\n[GPT Interpretation]\n\n{gpt_answer}"
                )
                gpt_response.config(state=tk.NORMAL)
                gpt_response.delete(1.0, tk.END)
                gpt_response.insert(tk.END, combined)
                gpt_response.config(state=tk.DISABLED)
                append_conversation_turn(question, gpt_answer)
                sb3 = globals().get("status_bar")
                if sb3:
                    sb3.config(text=f"Grouped stats + GPT ready — {os.path.basename(file_path)}", fg="#2e7d32")

            run_desktop_background_task("Asking GPT to interpret grouped stats...", gpt_worker, gpt_on_success, error_title="GPT Error")
        else:
            if sb2:
                sb2.config(text=base_msg + " | Type a question and click Analyze Excel for GPT interpretation", fg="#2e7d32")

    run_desktop_background_task(f"Grouping by [{group_col}]...", worker, on_success, error_title="Excel Group Stats Error")


def _run_stats_with_params(file_path, target_sheet, filter_col, filter_val):
    """Internal: run compute_excel_stats in background and display results."""
    status = globals().get("status_bar")
    if status:
        filter_desc = f" | filter [{filter_col}]=\"{filter_val}\"" if filter_col else ""
        sheet_desc  = f" | sheet: {target_sheet}" if target_sheet else ""
        status.config(text=f"Computing Excel stats{filter_desc}{sheet_desc}...", fg="#0044a9")
    root.update_idletasks()

    def worker(_progress):
        return compute_excel_stats(file_path, filter_col_name=filter_col, filter_value=filter_val, target_sheet=target_sheet)

    def on_success(stats_text):
        qw = globals().get("question_entry")
        question = qw.get(1.0, tk.END).strip() if qw else ""

        gpt_response.config(state=tk.NORMAL)
        gpt_response.delete(1.0, tk.END)
        gpt_response.insert(tk.END, stats_text)
        gpt_response.config(state=tk.DISABLED)

        sb = globals().get("status_bar")
        base_msg = f"Excel stats ready — {os.path.basename(file_path)}"
        if filter_col:
            base_msg += f" | filter: [{filter_col}]=\"{filter_val or '(any)'}\""

        if question:
            if sb:
                sb.config(text=base_msg + " | Sending to GPT...", fg="#0044a9")

            def gpt_worker(_p):
                _p("Sending stats + question to GPT...")
                messages = [
                    {"role": "system", "content": SYSTEM_PROMPT},
                    {
                        "role": "user",
                        "content": (
                            f"The following are exact Python-computed statistics for the Excel file: "
                            f"{os.path.basename(file_path)}\n\n"
                            f"{stats_text}\n\n"
                            f"User question: {question}"
                        ),
                    },
                ]
                return request_gpt_content(messages)

            def gpt_on_success(gpt_answer):
                combined = (
                    f"[Stats for {os.path.basename(file_path)}]\n\n"
                    f"{stats_text}\n\n"
                    f"{'─'*70}\n[GPT Interpretation]\n\n{gpt_answer}"
                )
                gpt_response.config(state=tk.NORMAL)
                gpt_response.delete(1.0, tk.END)
                gpt_response.insert(tk.END, combined)
                gpt_response.config(state=tk.DISABLED)
                append_conversation_turn(question, gpt_answer)
                sb2 = globals().get("status_bar")
                if sb2:
                    sb2.config(text=f"Excel stats + GPT ready — {os.path.basename(file_path)}", fg="#2e7d32")

            run_desktop_background_task("Asking GPT to interpret stats...", gpt_worker, gpt_on_success, error_title="GPT Error")
        else:
            if sb:
                sb.config(text=base_msg + " | Type a question and click Analyze Excel again for GPT interpretation", fg="#2e7d32")

    run_desktop_background_task("Computing Excel statistics...", worker, on_success, error_title="Excel Stats Error")


def run_excel_stats():
    """Comprehensive Excel Analytics dialog — Basic Stats, Advanced NumPy/Pandas, Pivot Table,
    Correlation Matrix, Outlier Detection, Data Quality Report, Frequency Distribution,
    Linear Regression, and Rolling/Moving Average.
    """
    excel_files = [
        e["path"] for e in loaded_source_files
        if e.get("extension", "") in (".xlsx", ".xls") and e.get("path", "")
    ]
    if not excel_files:
        messagebox.showwarning(
            "No Excel File",
            "No Excel file is currently loaded.\n\nPlease use 'Select File(s)' to load an .xlsx or .xls file first."
        )
        return

    file_path = excel_files[0]
    try:
        sheet_names = get_excel_sheet_names(file_path)
    except Exception:
        sheet_names = []

    pandas_ok = _PANDAS_AVAILABLE
    pandas_note = "" if pandas_ok else "  ⚠ pandas/numpy not installed — advanced modes unavailable"

    # ── Main dialog ─────────────────────────────────────────────────────────
    dlg = tk.Toplevel(root)
    dlg.title("📊 Excel Analytics Centre")
    dlg.geometry("660x720")
    dlg.configure(bg=BG_COLOR)
    dlg.transient(root)
    dlg.grab_set()
    dlg.attributes('-topmost', True)
    dlg.resizable(True, True)
    dlg.minsize(580, 640)

    # ── Header ──────────────────────────────────────────────────────────────
    hdr_frame = tk.Frame(dlg, bg="#004d7a")
    hdr_frame.pack(fill=tk.X)
    tk.Label(hdr_frame, text="📊  Excel Analytics Centre",
             font=("Segoe UI", 13, "bold"), bg="#004d7a", fg="white", pady=8).pack(side=tk.LEFT, padx=14)
    tk.Label(hdr_frame, text=os.path.basename(file_path),
             font=("Segoe UI", 9), bg="#004d7a", fg="#b3e5fc").pack(side=tk.LEFT)

    # ── Scrollable body ──────────────────────────────────────────────────────
    canvas = tk.Canvas(dlg, bg=BG_COLOR, highlightthickness=0)
    scrollbar = tk.Scrollbar(dlg, orient="vertical", command=canvas.yview)
    canvas.configure(yscrollcommand=scrollbar.set)
    scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    body = tk.Frame(canvas, bg=BG_COLOR)
    body_window = canvas.create_window((0, 0), window=body, anchor="nw")

    def _on_body_configure(event):
        canvas.configure(scrollregion=canvas.bbox("all"))
        canvas.itemconfig(body_window, width=canvas.winfo_width())
    body.bind("<Configure>", _on_body_configure)
    canvas.bind("<Configure>", lambda e: canvas.itemconfig(body_window, width=e.width))

    def _on_mousewheel(event):
        canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
    canvas.bind_all("<MouseWheel>", _on_mousewheel)

    P = {"padx": 16, "pady": 3}

    # ── Helper builders ──────────────────────────────────────────────────────
    def _section(parent, title, color="#004d7a"):
        f = tk.Frame(parent, bg=color, pady=2)
        f.pack(fill=tk.X, padx=10, pady=(10, 2))
        tk.Label(f, text=f"  {title}", font=("Segoe UI", 9, "bold"),
                 bg=color, fg="white").pack(side=tk.LEFT)
        return f

    def _row(parent, label, entry_var=None, hint="", width=28, initial=""):
        rf = tk.Frame(parent, bg=BG_COLOR)
        rf.pack(fill=tk.X, padx=20, pady=1)
        tk.Label(rf, text=label, font=("Segoe UI", 9), bg=BG_COLOR, fg="#37474f",
                 width=22, anchor="w").pack(side=tk.LEFT)
        if entry_var is not None:
            e = tk.Entry(rf, textvariable=entry_var, font=("Segoe UI", 9), width=width,
                         relief=tk.SOLID, highlightthickness=1, highlightbackground="#b0bec5")
            e.pack(side=tk.LEFT, padx=(4, 6))
            e.insert(0, initial)
        if hint:
            tk.Label(rf, text=hint, font=("Segoe UI", 8), bg=BG_COLOR,
                     fg="#888888").pack(side=tk.LEFT)
        return rf

    def _option(parent, label, var, options, width=24):
        rf = tk.Frame(parent, bg=BG_COLOR)
        rf.pack(fill=tk.X, padx=20, pady=1)
        tk.Label(rf, text=label, font=("Segoe UI", 9), bg=BG_COLOR, fg="#37474f",
                 width=22, anchor="w").pack(side=tk.LEFT)
        m = tk.OptionMenu(rf, var, *options)
        m.config(font=("Segoe UI", 9), bg="#ffffff", relief=tk.FLAT, width=width,
                 highlightthickness=1, highlightbackground="#b0bec5")
        m.pack(side=tk.LEFT, padx=(4, 0))
        return rf

    # ── Shared: Sheet + Filter ───────────────────────────────────────────────
    _section(body, "▸ Sheet & Row Filter  (applies to all modes)")
    sheet_var = tk.StringVar(value="All Sheets")
    _option(body, "Sheet:", sheet_var, ["All Sheets"] + sheet_names)
    filter_col_var = tk.StringVar()
    filter_val_var = tk.StringVar()
    _row(body, "Filter Column:", filter_col_var,
         hint='partial match — leave blank for all rows', initial="")
    _row(body, "Filter Value:", filter_val_var,
         hint='partial / case-insensitive', initial="")

    # ── Mode selector ────────────────────────────────────────────────────────
    _section(body, "▸ Analysis Mode")

    MODES = [
        ("basic_stats",     "📋  Basic Stats          (Sum, Count, Mean, Min, Max)"),
        ("group_by",        "📊  Group By             (Pivot-like row grouping + Sum)"),
        ("advanced_stats",  "🔬  Advanced Stats       (Median, Std, Variance, Skew, Kurtosis, Percentiles, IQR, CV%)"),
        ("pivot",           "🗂  Pivot Table          (pandas.pivot_table — multi-agg)"),
        ("correlation",     "🔗  Correlation Matrix   (Pearson / Spearman / Kendall)"),
        ("outliers",        "⚠   Outlier Detection    (IQR fences or Z-Score)"),
        ("data_quality",    "🧹  Data Quality Report  (Missing %, Duplicates, Types, Cardinality)"),
        ("frequency",       "📈  Frequency / Dist.    (Value counts + Histogram bins)"),
        ("regression",      "📉  Linear Regression    (numpy / scipy — slope, R², p-value)"),
        ("moving_avg",      "〰  Rolling / Moving Avg (Trend, Cumulative Sum, Window Stats)"),
    ]

    mode_var = tk.StringVar(value="basic_stats")
    for val, lbl in MODES:
        is_adv = val not in ("basic_stats", "group_by")
        state  = tk.NORMAL if (not is_adv or pandas_ok) else tk.DISABLED
        tk.Radiobutton(
            body, text=lbl, variable=mode_var, value=val,
            font=("Segoe UI", 9), bg=BG_COLOR, fg="#1a237e" if not is_adv else "#0d47a1",
            activebackground=BG_COLOR, selectcolor="#e3f2fd",
            state=state,
        ).pack(anchor="w", padx=28, pady=1)

    if not pandas_ok:
        tk.Label(body, text=pandas_note, font=("Segoe UI", 8, "italic"),
                 bg=BG_COLOR, fg="#c62828").pack(anchor="w", padx=28)

    # ── Basic / Group By options ─────────────────────────────────────────────
    _section(body, "▸ Basic Stats / Group By Options")
    group_col_var  = tk.StringVar()
    show_cols_var  = tk.StringVar()
    _row(body, "Group/Filter Col:", group_col_var,
         hint='Column to group by (Group By mode) or filter on (Basic Stats)', initial="")
    _row(body, "Show Columns:", show_cols_var,
         hint='Group By: comma-separated partial names to restrict columns (blank = all)', initial="")

    # ── Pivot Table options ────────────────────────────────────────────────
    _section(body, "▸ Pivot Table Options  (pandas.pivot_table)")
    pivot_idx_var  = tk.StringVar()
    pivot_val_var  = tk.StringVar()
    pivot_agg_var  = tk.StringVar(value="sum,mean,count,min,max,std")
    _row(body, "Index (Group By):", pivot_idx_var,  hint='e.g. Department', initial="")
    _row(body, "Values Column:",    pivot_val_var,  hint='blank = all numeric', initial="")
    _row(body, "Aggregations:",     pivot_agg_var,
         hint='comma-separated: sum,mean,count,min,max,std,median,var', initial="sum,mean,count,min,max,std")

    # ── Correlation options ────────────────────────────────────────────────
    _section(body, "▸ Correlation Matrix Options")
    corr_method_var = tk.StringVar(value="pearson")
    _option(body, "Method:", corr_method_var, ["pearson", "spearman", "kendall"])

    # ── Outlier Detection options ──────────────────────────────────────────
    _section(body, "▸ Outlier Detection Options")
    outlier_method_var = tk.StringVar(value="iqr")
    outlier_thresh_var = tk.StringVar(value="1.5")
    _option(body, "Method:", outlier_method_var, ["iqr", "zscore"])
    _row(body, "Threshold:", outlier_thresh_var,
         hint='IQR: 1.5 (standard), 3.0 (extreme only)   Z-Score: 3.0', initial="1.5")

    # ── Frequency Distribution options ────────────────────────────────────
    _section(body, "▸ Frequency Distribution Options")
    freq_col_var = tk.StringVar()
    freq_topn_var = tk.StringVar(value="30")
    _row(body, "Column:", freq_col_var, hint='column to analyze (partial match)', initial="")
    _row(body, "Top N values:", freq_topn_var, hint='for categorical (numeric auto-bins)', initial="30")

    # ── Linear Regression options ──────────────────────────────────────────
    _section(body, "▸ Linear Regression Options  (numpy / scipy)")
    reg_x_var = tk.StringVar()
    reg_y_var = tk.StringVar()
    _row(body, "X  (independent):", reg_x_var, hint='column name (partial match)', initial="")
    _row(body, "Y  (dependent):",   reg_y_var, hint='column name (partial match)', initial="")

    # ── Rolling / Moving Average options ──────────────────────────────────
    _section(body, "▸ Rolling / Moving Average Options")
    roll_col_var    = tk.StringVar()
    roll_window_var = tk.StringVar(value="7")
    roll_grp_var    = tk.StringVar()
    _row(body, "Value Column:",   roll_col_var,    hint='numeric column', initial="")
    _row(body, "Window Size:",    roll_window_var, hint='e.g. 7 for 7-point rolling average', initial="7")
    _row(body, "Group By Col:",   roll_grp_var,    hint='optional — show rolling stats per group', initial="")

    # ── Action buttons ─────────────────────────────────────────────────────
    tk.Frame(body, bg="#b0bec5", height=1).pack(fill=tk.X, padx=10, pady=(14, 4))
    btn_frame = tk.Frame(body, bg=BG_COLOR)
    btn_frame.pack(pady=10, padx=10)

    def _get_common():
        chosen = sheet_var.get()
        ts  = None if chosen == "All Sheets" else chosen
        fc  = filter_col_var.get().strip() or None
        fv  = filter_val_var.get().strip() or None
        qw  = globals().get("question_entry")
        q   = qw.get(1.0, tk.END).strip() if qw else ""
        return ts, fc, fv, q

    def do_run():
        ts, fc, fv, q = _get_common()
        mode = mode_var.get()
        dlg.destroy()

        if mode == "basic_stats":
            _run_stats_with_params(file_path, ts,
                                   filter_col=group_col_var.get().strip() or fc,
                                   filter_val=filter_val_var.get().strip() or fv)
            return

        if mode == "group_by":
            gc = group_col_var.get().strip()
            if not gc:
                messagebox.showwarning("Group By", "Please enter a column name in 'Group/Filter Col'.")
                return
            _run_grouped_stats(file_path, ts, gc,
                               col_filter=show_cols_var.get().strip() or None)
            return

        # All advanced modes via dispatcher
        params = {"filter_col": fc, "filter_val": fv}
        if mode == "pivot":
            params.update({
                "index_col":  pivot_idx_var.get().strip(),
                "values_col": pivot_val_var.get().strip() or None,
                "agg_funcs":  pivot_agg_var.get().strip() or "sum,mean,count",
            })
        elif mode == "correlation":
            params["corr_method"] = corr_method_var.get()
        elif mode == "outliers":
            params["outlier_method"] = outlier_method_var.get()
            params["threshold"]      = outlier_thresh_var.get().strip() or "1.5"
        elif mode == "frequency":
            params["col_name"] = freq_col_var.get().strip()
            params["top_n"]    = freq_topn_var.get().strip() or "30"
        elif mode == "regression":
            params["x_col"] = reg_x_var.get().strip()
            params["y_col"] = reg_y_var.get().strip()
        elif mode == "moving_avg":
            params["value_col"] = roll_col_var.get().strip()
            params["window"]    = roll_window_var.get().strip() or "7"
            params["group_col"] = roll_grp_var.get().strip() or ""

        _run_advanced_analytics(file_path, ts, mode, params, question=q)

    tk.Button(btn_frame, text="▶  Run Analysis", command=do_run,
              font=("Segoe UI", 11, "bold"), bg="#00695c", fg="white",
              activebackground="#004d40", relief=tk.FLAT, cursor="hand2",
              padx=20, pady=6).pack(side=tk.LEFT, padx=(0, 8))
    tk.Button(btn_frame, text="✕  Cancel", command=dlg.destroy,
              font=("Segoe UI", 10), bg="#78909c", fg="white",
              activebackground="#546e7a", relief=tk.FLAT, cursor="hand2",
              padx=14, pady=6).pack(side=tk.LEFT)

    # Mode descriptions
    mode_desc_label = tk.Label(body, text="", font=("Segoe UI", 8, "italic"),
                                bg=BG_COLOR, fg="#0277bd", wraplength=580, justify=tk.LEFT)
    mode_desc_label.pack(anchor="w", padx=20, pady=(4, 6))

    MODE_DESCRIPTIONS = {
        "basic_stats":    "Sum, Count, Mean, Min, Max per numeric column. Fastest mode — works without pandas.",
        "group_by":       "Group rows by a column's unique values and sum all numeric columns — like an Excel pivot without pandas.",
        "advanced_stats": "Full descriptive stats: Mean, Median, Mode, Std Dev, Variance, CV%, IQR, Skewness, Kurtosis, Percentiles (P5/P25/P50/P75/P95/P99), Missing%, Unique count.",
        "pivot":          "pandas.pivot_table with multiple aggregation functions (sum, mean, count, min, max, std, median, var) — R&D pivot-table replacement.",
        "correlation":    "Pearson / Spearman / Kendall correlation matrix with highlighted strong correlations — useful for feature selection and dependency analysis.",
        "outliers":       "Detect anomalies using IQR fence method (Q1±1.5×IQR) or Z-Score (|Z|>3). Shows outlier values and counts per column.",
        "data_quality":   "Missing %, duplicate rows, inferred data types, constant/high-cardinality columns — essential for R&D data validation and SW test data QA.",
        "frequency":      "Categorical value-counts with cumulative % and bar chart, or numeric histogram bins with distribution statistics.",
        "regression":     "Simple linear regression (Y = aX + b) using numpy/scipy: slope, intercept, R, R², p-value, std error, and predictions at key percentiles.",
        "moving_avg":     "Rolling/moving average, cumulative sum, and trend direction (1st half vs 2nd half mean). Optional group-by for per-category rolling stats.",
    }

    def _update_desc(*_):
        mode_desc_label.config(text=MODE_DESCRIPTIONS.get(mode_var.get(), ""))
    mode_var.trace_add("write", _update_desc)
    _update_desc()


def build_excel_sheet_comparison(file_paths):
    first_path, second_path = file_paths
    first_name = os.path.basename(first_path)
    second_name = os.path.basename(second_path)
    first_sheets = get_excel_sheet_names(first_path)
    second_sheets = get_excel_sheet_names(second_path)

    first_set = set(first_sheets)
    second_set = set(second_sheets)
    common_sheets = sorted(first_set & second_set)
    only_first = sorted(first_set - second_set)
    only_second = sorted(second_set - first_set)

    lines = [
        "=" * 60,
        "EXCEL SHEET NAME COMPARISON",
        "=" * 60,
        f"File 1: {first_name}",
        f"File 2: {second_name}",
        "",
        f"Total sheets in {first_name}: {len(first_sheets)}",
        f"Total sheets in {second_name}: {len(second_sheets)}",
        "",
        f"Common sheets ({len(common_sheets)}):",
    ]

    if common_sheets:
        lines.extend(f"- {sheet_name}" for sheet_name in common_sheets)
    else:
        lines.append("- None")

    lines.append("")
    lines.append(f"Only in {first_name} ({len(only_first)}):")
    if only_first:
        lines.extend(f"- {sheet_name}" for sheet_name in only_first)
    else:
        lines.append("- None")

    lines.append("")
    lines.append(f"Only in {second_name} ({len(only_second)}):")
    if only_second:
        lines.extend(f"- {sheet_name}" for sheet_name in only_second)
    else:
        lines.append("- None")

    if not only_first and not only_second:
        lines.append("")
        lines.append("Result: Both Excel files contain the same sheet names.")

    return "\n".join(lines)


def build_excel_comparison_corpus(file_paths):
    comparison_summary = build_excel_sheet_comparison(file_paths)
    workbook_content, _ = load_selected_files(file_paths)
    if workbook_content is None:
        return comparison_summary, f"Compared sheets: {os.path.basename(file_paths[0])} vs {os.path.basename(file_paths[1])}"

    instructions = [
        "",
        "=" * 60,
        "EXCEL COMPARISON CONTEXT",
        "=" * 60,
        "The workbook contents for both files are loaded below.",
        "You can compare specific sheets across the two files and extract row-level or field-level deviations when asked.",
        "Always refer to the exact workbook name and sheet name in the comparison request.",
        "",
    ]
    combined = comparison_summary + "\n" + "\n".join(instructions) + workbook_content
    label = f"Excel comparison ready: {os.path.basename(file_paths[0])} vs {os.path.basename(file_paths[1])}"
    return combined, label


def load_selected_files(file_paths):
    global loaded_image_base64, loaded_image_mime, folder_images, pdf_visual_entries

    loaded_image_base64 = None
    loaded_image_mime = None
    folder_images = []
    pdf_visual_entries = []

    if len(file_paths) == 1:
        content = extract_text_from_file(file_paths[0])
        if content is None:
            return None, None
        return content, f"Loaded: {os.path.basename(file_paths[0])}"

    all_text = []
    loaded_docs = 0
    loaded_images = 0
    skipped = []

    for file_path in file_paths:
        ext = os.path.splitext(file_path)[1].lower()
        file_name = os.path.basename(file_path)

        if ext in IMAGE_EXTENSIONS:
            img_b64, img_mime = encode_image_from_path(file_path)
            if img_b64:
                loaded_images += 1
                folder_images.append({"name": file_name, "base64": img_b64, "mime": img_mime, "source": file_name})
                all_text.append(f"\n{'=' * 60}\n📷 IMAGE: {file_name}\n{'=' * 60}\n[Image loaded for GPT Vision analysis]")
            else:
                skipped.append(file_name)
            continue

        try:
            old_img_b64 = loaded_image_base64
            old_img_mime = loaded_image_mime
            content = extract_text_from_file(file_path)
            loaded_image_base64 = old_img_b64
            loaded_image_mime = old_img_mime
        except Exception:
            content = None

        if ext == '.pdf':
            pdf_visual_entries.extend(build_pdf_visual_entries_from_path(file_path))

        if content:
            loaded_docs += 1
            if len(content) > MAX_FILE_CHARS:
                content = content[:MAX_FILE_CHARS] + f"\n[TRUNCATED — file too large, showing first {MAX_FILE_CHARS:,} of {len(content):,} chars]"
            all_text.append(f"\n{'=' * 60}\n📄 FILE: {file_name}\n{'=' * 60}\n{content}")
        else:
            skipped.append(file_name)

    if not all_text and not folder_images:
        return None, None

    summary = [
        f"Selected files: {len(file_paths)}",
        f"Documents loaded: {loaded_docs}",
        f"Images loaded: {loaded_images}",
    ]
    if skipped:
        summary.append(f"Skipped: {len(skipped)}")

    combined = "\n".join(summary) + f"\n{'=' * 60}" + "".join(all_text)
    label = f"Loaded {len(file_paths)} files ({loaded_docs} docs, {loaded_images} images)"
    if skipped:
        label += f" | Skipped {len(skipped)}"
    return combined, label


def select_file():
    file_paths = filedialog.askopenfilenames(filetypes=[
        ("All Supported", "*.txt *.pdf *.docx *.pptx *.xlsx *.xls *.msg *.log *.har *.xml *.evtx *.ini *.svclog *.gfh *.ggfh *.nfo *.json *.yaml *.yml *.png *.jpg *.jpeg *.bmp *.tiff *.tif *.gif *.webp"),
        ("Documents", "*.txt *.pdf *.docx *.pptx *.xlsx *.xls *.msg"),
        ("Log & Diagnostic Files", "*.log *.har *.xml *.evtx *.ini *.svclog *.gfh *.ggfh *.nfo"),
        ("API Spec Files", "*.json *.yaml *.yml"),
        ("Images", "*.png *.jpg *.jpeg *.bmp *.tiff *.tif *.gif *.webp"),
    ])
    if not file_paths:
        return

    file_paths = list(file_paths)
    is_excel_comparison = len(file_paths) == 2 and all(
        os.path.splitext(path)[1].lower() in EXCEL_EXTENSIONS for path in file_paths
    )

    try:
        if is_excel_comparison:
            content, label_text = build_excel_comparison_corpus(file_paths)
        else:
            content, label_text = load_selected_files(file_paths)
    except Exception as exc:
        messagebox.showerror("File Load Error", str(exc))
        return

    if content is not None:
        set_loaded_source_files(file_paths)
        set_loaded_corpus_entries(_build_corpus_entries_from_text(content, label_text))
        reset_conversation_history()
        document_text.delete(1.0, tk.END)
        document_text.insert(tk.END, content)
        file_label.config(text=label_text, fg="#2e7d32")

def encode_image_from_path(file_path):
    """Encode an image file to base64 for GPT Vision API."""
    try:
        img = Image.open(file_path)
        img_base64, img_mime, _ = encode_pil_image(img)
        return img_base64, img_mime
    except Exception as e:
        print(f"Error encoding image {file_path}: {e}")
        return None, None

def scan_folder():
    """Scan all supported files in a folder and combine their text."""
    global loaded_image_base64, loaded_image_mime, folder_images, pdf_visual_entries
    set_loaded_source_files([])
    folder_path = filedialog.askdirectory(title="Select Folder to Scan")
    if not folder_path:
        return

    def worker(progress):
        global loaded_image_base64, loaded_image_mime, folder_images, pdf_visual_entries
        loaded_image_base64 = None
        loaded_image_mime = None
        folder_images = []
        pdf_visual_entries = []
        all_text = []
        file_count = 0
        skipped = []
        image_count = 0

        for root_dir, dirs, files in os.walk(folder_path):
            for filename in sorted(files):
                ext = os.path.splitext(filename)[1].lower()
                if ext not in SUPPORTED_EXTENSIONS:
                    continue
                file_path = os.path.join(root_dir, filename)
                rel_path = os.path.relpath(file_path, folder_path)
                progress(f"Scanning {rel_path}...")

                if ext in IMAGE_EXTENSIONS:
                    img_b64, img_mime = encode_image_from_path(file_path)
                    if img_b64:
                        image_count += 1
                        folder_images.append({"name": rel_path, "base64": img_b64, "mime": img_mime, "source": rel_path})
                        ocr_text = extract_text_from_image_path(file_path)
                        image_note = "[Image loaded for GPT Vision analysis]"
                        if ocr_text:
                            image_note += f"\n\n--- OCR EXTRACT ---\n{ocr_text}"
                        all_text.append(f"\n{'='*60}\n📷 IMAGE: {rel_path}\n{'='*60}\n{image_note}")
                    else:
                        skipped.append(f"{rel_path} (image encode error)")
                    continue

                try:
                    old_img_b64 = loaded_image_base64
                    old_img_mime = loaded_image_mime
                    content = extract_text_from_file(file_path)
                    loaded_image_base64 = old_img_b64
                    loaded_image_mime = old_img_mime

                    if ext == '.pdf':
                        pdf_visual_entries.extend(build_pdf_visual_entries_from_path(file_path))

                    if content:
                        file_count += 1
                        if len(content) > MAX_FILE_CHARS:
                            content = content[:MAX_FILE_CHARS] + f"\n[TRUNCATED — file too large, showing first {MAX_FILE_CHARS:,} of {len(content):,} chars]"
                        all_text.append(f"\n{'='*60}\n📄 FILE: {rel_path}\n{'='*60}\n{content}")
                    else:
                        skipped.append(rel_path)
                except Exception as exc:
                    skipped.append(f"{rel_path} (Error: {exc})")

        summary = f"📁 FOLDER SCAN: {folder_path}\n"
        summary += f"✅ {file_count} document(s) loaded"
        if image_count:
            summary += f" | 📷 {image_count} image(s) loaded for analysis"
        if skipped:
            summary += f" | ⚠️ {len(skipped)} file(s) skipped"
        summary += "\n" + "="*60

        return {
            "combined": summary + "\n".join(all_text),
            "file_count": file_count,
            "image_count": image_count,
            "skipped": skipped,
            "folder_name": os.path.basename(folder_path),
            "folder_path": folder_path,
        }

    def on_success(result):
        combined = result["combined"]
        if not combined.strip() or (result["file_count"] == 0 and result["image_count"] == 0):
            messagebox.showinfo("No Files Found", f"No supported files found in:\n{folder_path}")
            status_bar.config(text="No supported files found in selected folder", fg="#888888")
            return

        total_chars = len(combined)
        if total_chars > MAX_CONTEXT_CHARS:
            messagebox.showinfo(
                "Large Folder Scan",
                f"Scanned {total_chars:,} characters from {result['file_count'] + result['image_count']} files.\n\n"
                f"This is larger than the direct context window ({MAX_CONTEXT_CHARS:,} chars).\n"
                "The app will summarize the folder in batches when you send a question, which is slower but more reliable than raw truncation.",
            )

        reset_conversation_history()
        set_loaded_corpus_entries(_build_corpus_entries_from_text(combined, result["folder_name"] or "Folder Scan"))
        document_text.delete(1.0, tk.END)
        document_text.insert(tk.END, combined)
        total = result["file_count"] + result["image_count"]
        char_info = f" | {total_chars:,} chars"
        if total_chars > MAX_CONTEXT_CHARS:
            char_info += " | batched summary on send"
        file_label.config(text=f"Folder: {result['folder_name']} ({total} files: {result['file_count']} docs, {result['image_count']} images{char_info})", fg="#2e7d32")
        status_bar.config(text=f"✅ Folder scan complete: {result['folder_name']}", fg="#2e7d32")
        refresh_suggested_prompts()

    run_desktop_background_task(f"Scanning folder: {folder_path}", worker, on_success, error_title="Folder Scan Error")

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


def get_sharepoint_session(site_url, navigate_url=None):
    """Open Edge via Selenium, let SSO auto-login to SharePoint,
    extract cookies, and return a requests session.

    navigate_url: if provided, Edge will open this URL (e.g. the full
    sharing link pasted by the user) so the user sees the actual folder.
    site_url is still used to verify SSO completion.
    """
    import time
    try:
        from selenium import webdriver
        from selenium.webdriver.edge.options import Options as EdgeOptions
    except ImportError:
        return None, "selenium is not installed. Run: pip install selenium"

    driver = None
    try:
        from urllib.parse import urlparse
        # Extract site path (e.g. /sites/ManoscanProduct) to distinguish
        # the target site from Edge's default homepage (InsideMDT)
        target_path = urlparse(site_url).path.rstrip('/').lower()

        options = EdgeOptions()
        options.add_argument("--disable-blink-features=AutomationControlled")
        options.add_argument("--no-first-run")
        options.add_argument("--no-default-browser-check")
        options.add_experimental_option("excludeSwitches", ["enable-automation"])

        driver = webdriver.Edge(options=options)
        # Navigate to the full link the user pasted (shows the actual folder),
        # or fall back to site root if no specific URL was given.
        driver.get(navigate_url or site_url)

        # Wait for SSO to complete — URL must contain the TARGET site path,
        # not just any sharepoint.com page (Edge default page is InsideMDT)
        for _ in range(60):
            current = driver.current_url
            current_path = urlparse(current).path.rstrip('/').lower()
            if (target_path in current_path
                    and "login.microsoftonline" not in current
                    and "login.live.com" not in current):
                time.sleep(2)  # let page fully settle
                break
            time.sleep(1)

        cookies = driver.get_cookies()
        driver.quit()
        driver = None

        if not cookies:
            return None, "No cookies obtained from SharePoint login."

        session = requests.Session()
        session.verify = False  # Medtronic internal CA
        session.headers.update({"Accept": "application/json;odata=verbose"})
        for c in cookies:
            session.cookies.set(c['name'], c['value'],
                                domain=c.get('domain', ''),
                                path=c.get('path', '/'))
        return session, None

    except Exception as e:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass
        return None, str(e)


def _sp_list_files_recursive(session, site_url, folder_server_rel_url, errors=None, _depth=0):
    """Recursively list all files in a SharePoint folder via REST API.
    Limited to 5 levels of subfolder depth to avoid infinite recursion on large sites.
    """
    from urllib.parse import quote
    all_files = []
    if errors is None:
        errors = []

    # Hard limit: do not recurse beyond 5 folder levels
    MAX_DEPTH = 5
    if _depth > MAX_DEPTH:
        errors.append(f"Depth limit ({MAX_DEPTH}) reached at: {folder_server_rel_url} — subfolders skipped")
        return all_files

    encoded = quote(folder_server_rel_url, safe='/')

    # Get files in this folder
    files_url = f"{site_url}/_api/web/GetFolderByServerRelativeUrl('{encoded}')/Files"
    try:
        resp = session.get(files_url, timeout=30)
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
        resp = session.get(folders_url, timeout=30)
        if resp.status_code == 200:
            for folder in resp.json().get("d", {}).get("results", []):
                name = folder.get("Name", "")
                if name.startswith("_") or name == "Forms":
                    continue
                sub_url = folder.get("ServerRelativeUrl", "")
                if sub_url:
                    all_files.extend(_sp_list_files_recursive(
                        session, site_url, sub_url, errors, _depth=_depth + 1))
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
            resp = session.get(libs_url, timeout=30)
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
            resp = session.get(url, timeout=30)
            if resp.status_code == 200:
                return path
        except Exception:
            pass
    return unique[0]  # fallback to first candidate


def _sp_search_files(session, site_url, query_text, folder_scope_url=None, max_results=20):
    """Search SharePoint for files matching query_text using the Search REST API.
    Much faster than recursive listing — finds only relevant documents.

    folder_scope_url: full https:// URL to restrict results to a specific folder path.
    Returns (list_of_file_dicts, error_string_or_None).
    Each dict has keys: Name, ServerRelativeUrl.
    """
    from urllib.parse import urlparse

    # Sanitize query — strip characters that break KQL syntax
    safe_query = query_text.strip().replace("'", " ").replace('"', ' ').strip()
    if not safe_query:
        return [], "Empty query text"

    site_path_lower = urlparse(site_url).path.lower()

    def _run_search(querytext):
        """Execute a single search request. Returns (files_or_None, error_or_None)."""
        try:
            # Use requests params dict — it handles URL-encoding correctly.
            # SharePoint OData format wraps querytext in single quotes: querytext='term'
            resp = session.get(
                f"{site_url}/_api/search/query",
                params={
                    "querytext": f"'{querytext}'",
                    "selectproperties": "'Title,Path,FileExtension,Filename'",
                    "rowlimit": max_results,
                    "trimduplicates": "true",
                },
                timeout=30,
            )
            if resp.status_code != 200:
                return None, f"Search API returned {resp.status_code}"

            data = resp.json()
            rows = (
                data.get("d", {})
                    .get("query", {})
                    .get("PrimaryQueryResult", {})
                    .get("RelevantResults", {})
                    .get("Table", {})
                    .get("Rows", {})
                    .get("results", [])
            )

            files = []
            for row in rows:
                cells = {
                    cell["Key"]: cell["Value"]
                    for cell in row.get("Cells", {}).get("results", [])
                }
                path = cells.get("Path", "")
                filename = cells.get("Filename", "") or os.path.basename(path)
                ext = os.path.splitext(filename)[1].lower()
                if not path or ext not in SUPPORTED_EXTENSIONS:
                    continue
                parsed = urlparse(path)
                # Only include results from this SharePoint site
                if site_path_lower not in parsed.path.lower():
                    continue
                files.append({
                    "Name": filename,
                    "ServerRelativeUrl": parsed.path,
                })
            return files, None
        except Exception as e:
            return None, str(e)

    # Attempt 1: search scoped to the specific folder path
    if folder_scope_url:
        # Encode spaces in the URL for the path: KQL operator
        encoded_scope = folder_scope_url.replace(' ', '%20')
        files, err = _run_search(f'{safe_query} path:"{encoded_scope}"')
        if files is not None and files:
            return files, None
        # Scoped search failed or returned 0 results — fall through to site-wide search

    # Attempt 2: site-wide search (no folder scope) — always finds something if indexed
    files, err = _run_search(safe_query)
    if files is not None:
        return files, err
    return [], err or "Search failed"


def scan_sharepoint_dialog():
    """Open a dialog to get SharePoint link, extract browser cookies, scan, and answer."""
    global loaded_image_base64, loaded_image_mime, folder_images
    set_loaded_source_files([])

    # Capture any question already typed before the dialog opens
    qw = globals().get("question_entry")
    pending_question = qw.get(1.0, tk.END).strip() if qw else ""

    # Create a dialog window
    sp_win = tk.Toplevel(root)
    sp_win.title("SharePoint Connection")
    sp_win.geometry("560x300")
    sp_win.configure(bg=BG_COLOR)
    sp_win.transient(root)
    sp_win.grab_set()
    sp_win.attributes('-topmost', True)

    tk.Label(sp_win, text="🌐 SharePoint Connection", font=("Segoe UI", 12, "bold"),
             bg=BG_COLOR, fg=HEADER_BG).pack(pady=(10, 4))

    # Instruction banner — changes depending on whether a question is already typed
    instr_frame = tk.Frame(sp_win, bg="#e8f5e9", bd=1, relief=tk.SOLID)
    instr_frame.pack(fill=tk.X, padx=20, pady=(0, 8))
    if pending_question:
        instr_text = (
            f"Query: \"{pending_question[:80]}{'...' if len(pending_question) > 80 else ''}\"\n"
            "Paste a SharePoint link. SharePoint will be searched for relevant docs and your query answered instantly."
        )
        instr_color = "#1565c0"
        instr_bg = "#e3f2fd"
    else:
        instr_text = (
            "Tip: type your question in the main window first, then paste a SharePoint link here.\n"
            "SharePoint Search will find only the most relevant documents for your query — fast!"
        )
        instr_color = "#2e7d32"
        instr_bg = "#e8f5e9"
    tk.Label(instr_frame, text=instr_text,
             font=("Segoe UI", 9), bg=instr_bg, fg=instr_color,
             justify=tk.LEFT, wraplength=500).pack(padx=8, pady=6)

    fields_frame = tk.Frame(sp_win, bg=BG_COLOR)
    fields_frame.pack(fill=tk.X, padx=20)

    tk.Label(fields_frame, text="SharePoint Link (paste from browser):",
             font=("Segoe UI", 9), bg=BG_COLOR, anchor=tk.W).pack(fill=tk.X)
    sp_link_entry = tk.Entry(fields_frame, font=("Segoe UI", 9), width=65)
    sp_link_entry.pack(fill=tk.X, pady=(0, 4))
    # Start empty so nothing is pre-filled — user must paste their link
    sp_link_entry.focus_set()

    # Live preview label
    preview_label = tk.Label(fields_frame, text="", font=("Segoe UI", 8),
                             bg=BG_COLOR, fg="#546e7a", anchor=tk.W, wraplength=500)
    preview_label.pack(fill=tk.X, pady=(0, 4))

    def _update_preview(*_):
        link = sp_link_entry.get().strip()
        if link:
            s, f = parse_sharepoint_link(link)
            preview_label.config(text=f"Site: {s}   |   Folder: {f}")
        else:
            preview_label.config(text="")

    sp_link_entry.bind("<KeyRelease>", _update_preview)
    sp_link_entry.bind("<FocusOut>", _update_preview)

    def do_scan():
        raw_link = sp_link_entry.get().strip()
        if not raw_link:
            messagebox.showerror("Missing Info", "Please paste a SharePoint link.")
            return

        site_url, folder_name = parse_sharepoint_link(raw_link)
        if not site_url:
            messagebox.showerror("Invalid Link", "Could not parse a valid SharePoint site URL from the link.")
            return

        sp_win.destroy()

        file_label.config(text="Opening Edge for SharePoint SSO login...", fg="#e65100")
        root.update()

        # Step 1: SSO via Selenium — runs on UI thread (user interacts with browser).
        # This is intentional; Edge must be visible for SSO to complete.
        # Note: if already logged in, Edge opens and closes in ~3 seconds automatically.
        session, err = get_sharepoint_session(site_url, navigate_url=raw_link)
        if err:
            messagebox.showerror("SharePoint Error",
                f"Could not get SharePoint session:\n\n{err}")
            file_label.config(text="SharePoint session failed", fg="#c62828")
            return

        # SSO succeeded — update label so user knows Edge closing was expected
        file_label.config(
            text="SharePoint connected ✓ — scanning files in background...",
            fg="#0044a9")
        root.update()

        # Reset busy flag in case a previous scan was interrupted
        global _background_task_running
        _background_task_running = False

        from urllib.parse import urlparse as _urlparse
        site_path = _urlparse(site_url).path.rstrip('/')

        # Build the full folder URL for scoping the SharePoint search
        folder_scope_url = f"{site_url}/{folder_name.lstrip('/')}" if folder_name else site_url

        # Step 2: All REST API calls + file downloads run in a background thread
        # so the UI stays responsive during the (potentially long) scan.
        def worker(progress):
            global pdf_visual_entries

            # Verify session works
            progress("Verifying SharePoint access...")
            test_url = f"{site_url}/_api/web/title"
            test_resp = session.get(test_url, timeout=30)
            if test_resp.status_code != 200:
                raise RuntimeError(
                    "Cannot access SharePoint with browser cookies.\n"
                    "Please open SharePoint in Edge or Chrome,\n"
                    "make sure you are fully logged in, then try again."
                )

            scan_errors = []

            if pending_question:
                # ── FAST PATH: Use SharePoint Search API to find relevant docs ──
                # This searches only for files matching the user's query text,
                # returning the top 20 most relevant results instantly.
                progress(f"Searching SharePoint for: \"{pending_question[:60]}\"...")
                all_sp_files, search_err = _sp_search_files(
                    session, site_url, pending_question,
                    folder_scope_url=folder_scope_url, max_results=10
                )
                if search_err:
                    scan_errors.append(f"Search API: {search_err}")
                folder_server_rel_url = folder_name
                progress(f"Found {len(all_sp_files)} relevant file(s) — downloading...")
            else:
                # ── FULL SCAN PATH: List all files in the folder (used when no query) ──
                progress("Resolving folder path...")
                folder_server_rel_url = _sp_resolve_folder_path(session, site_url, site_path, folder_name)
                progress("Scanning SharePoint folder structure...")
                all_sp_files = _sp_list_files_recursive(session, site_url, folder_server_rel_url, scan_errors)

            from urllib.parse import quote
            _folder_images = []
            _pdf_visual_entries = []
            all_text = []
            file_count = 0
            image_count = 0
            skipped_count = 0

            for sp_file in all_sp_files:
                name = sp_file.get("Name", "")
                server_rel_url = sp_file.get("ServerRelativeUrl", "")
                ext = os.path.splitext(name)[1].lower()
                if ext not in SUPPORTED_EXTENSIONS:
                    continue

                progress(f"Loading: {name}")
                encoded = quote(server_rel_url, safe='/')
                download_url = f"{site_url}/_api/web/GetFileByServerRelativeUrl('{encoded}')/$value"

                try:
                    file_resp = session.get(download_url, timeout=60)
                    if file_resp.status_code != 200:
                        skipped_count += 1
                        continue
                    file_content = io.BytesIO(file_resp.content)
                except Exception:
                    skipped_count += 1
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
                        _folder_images.append({"name": name, "base64": img_b64, "mime": "image/jpeg", "source": name})
                        ocr_text = extract_text_from_image(img)
                        image_note = "[Image loaded for GPT Vision analysis]"
                        if ocr_text:
                            image_note += f"\n\n--- OCR EXTRACT ---\n{ocr_text}"
                        all_text.append(f"\n{'='*60}\n📷 IMAGE: {name}\n{'='*60}\n{image_note}")
                    except Exception:
                        skipped_count += 1
                    continue

                try:
                    content = None
                    if ext == '.txt':
                        content = file_content.read().decode('utf-8', errors='ignore')
                    elif ext in LOG_EXTENSIONS:
                        content = file_content.read().decode('utf-8', errors='ignore')
                    elif ext == '.pdf':
                        _pdf_visual_entries.extend(build_pdf_visual_entries_from_bytes(name, file_resp.content))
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
                        skipped_count += 1
                except Exception:
                    skipped_count += 1

            return {
                "site_url": site_url,
                "folder_name": folder_name,
                "folder_server_rel_url": folder_server_rel_url,
                "all_sp_files": all_sp_files,
                "scan_errors": scan_errors,
                "folder_images": _folder_images,
                "pdf_visual_entries": _pdf_visual_entries,
                "all_text": all_text,
                "file_count": file_count,
                "image_count": image_count,
                "skipped_count": skipped_count,
            }

        def on_success(result):
            global loaded_image_base64, loaded_image_mime, folder_images, pdf_visual_entries
            folder_images = result["folder_images"]
            pdf_visual_entries = result["pdf_visual_entries"]
            loaded_image_base64 = None
            loaded_image_mime = None

            file_count = result["file_count"]
            image_count = result["image_count"]
            skipped_count = result["skipped_count"]
            all_text = result["all_text"]
            folder_name_r = result["folder_name"]
            site_url_r = result["site_url"]
            all_sp_files = result["all_sp_files"]
            scan_errors = result["scan_errors"]
            folder_server_rel_url = result["folder_server_rel_url"]

            if file_count == 0 and image_count == 0:
                diag = f"No supported files found in SharePoint folder:\n{folder_name_r}\n"
                diag += f"\nResolved path: {folder_server_rel_url}"
                diag += f"\nTotal files from API: {len(all_sp_files)}"
                if all_sp_files:
                    exts = set(os.path.splitext(f.get('Name', ''))[1].lower() for f in all_sp_files)
                    diag += f"\nExtensions found: {', '.join(sorted(exts))}"
                    diag += f"\nSupported: {', '.join(sorted(SUPPORTED_EXTENSIONS))}"
                if scan_errors:
                    diag += f"\n\nAPI Errors ({len(scan_errors)}):\n" + "\n".join(scan_errors[:5])
                messagebox.showinfo("No Files", diag)
                file_label.config(text="No files found on SharePoint", fg="#888888")
                return

            summary = f"🌐 SHAREPOINT SCAN: {site_url_r}\n"
            summary += f"📁 Folder: {folder_name_r}\n"
            summary += f"✅ {file_count} document(s) + {image_count} image(s) loaded"
            if skipped_count:
                summary += f" | ⚠️ {skipped_count} file(s) skipped"
            summary += "\n" + "="*60

            combined = summary + "\n".join(all_text)
            total_chars = len(combined)

            if total_chars > MAX_CONTEXT_CHARS:
                messagebox.showwarning("Large Content",
                    f"Scanned {total_chars:,} characters from {file_count + image_count} files.\n\n"
                    f"This exceeds the model's context limit ({MAX_CONTEXT_CHARS:,} chars).\n"
                    f"The app will summarize the folder in batches when you send a question, "
                    f"which is slower but more reliable than raw truncation.\n\n"
                    f"Tip: Scan a smaller subfolder for faster results.")

            document_text.delete(1.0, tk.END)
            reset_conversation_history()
            set_loaded_corpus_entries(_build_corpus_entries_from_text(combined, folder_name_r or "SharePoint Scan"))
            document_text.insert(tk.END, combined)
            total = file_count + image_count
            char_info = f" | {total_chars:,} chars"
            if total_chars > MAX_CONTEXT_CHARS:
                char_info += " | batched summary on send"
            file_label.config(
                text=f"SharePoint: {folder_name_r} ({total} files: {file_count} docs, {image_count} images{char_info})",
                fg="#2e7d32")
            refresh_suggested_prompts()

            if pending_question:
                root.after(200, send_to_gpt)

        run_desktop_background_task(
            "Connecting to SharePoint REST API...", worker, on_success,
            error_title="SharePoint Error"
        )

    btn_label = "🔍 Scan & Answer" if pending_question else "🔍 Scan SharePoint"
    btn_frame = tk.Frame(sp_win, bg=BG_COLOR)
    btn_frame.pack(pady=10)
    tk.Button(btn_frame, text=btn_label, command=do_scan,
             font=("Segoe UI", 10, "bold"), bg="#0044a9", fg="white",
             relief=tk.FLAT, cursor="hand2", padx=15, pady=4).pack(side=tk.LEFT, padx=5)
    tk.Button(btn_frame, text="Cancel", command=sp_win.destroy,
             font=("Segoe UI", 10), bg="#888888", fg="white",
             relief=tk.FLAT, cursor="hand2", padx=15, pady=4).pack(side=tk.LEFT, padx=5)

    tk.Label(sp_win, text="🛈 Edge browser will open for automatic SSO login.",
             font=("Segoe UI", 8), bg=BG_COLOR, fg="#888888").pack(pady=(0, 8))


# ---- Polarion ALM Integration (SOAP API) ----
def _polarion_soap_login():
    """Login to Polarion via SOAP SessionWebService and return (http_session, session_id, error)."""
    http_session = requests.Session()
    http_session.verify = False  # Medtronic internal CA

    login_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<soapenv:Envelope xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/"'
        '  xmlns:ses="http://ws.polarion.com/SessionWebService-impl">'
        '<soapenv:Body>'
        '<ses:logIn>'
        f'<ses:userName>{POLARION_USERNAME}</ses:userName>'
        f'<ses:password>{POLARION_PASSWORD}</ses:password>'
        '</ses:logIn>'
        '</soapenv:Body>'
        '</soapenv:Envelope>'
    )
    try:
        resp = http_session.post(
            POLARION_URL + '/ws/services/SessionWebService',
            data=login_xml,
            headers={'Content-Type': 'text/xml; charset=utf-8', 'SOAPAction': '""'},
            timeout=20
        )
        if resp.status_code != 200:
            return None, None, f"Login HTTP {resp.status_code}"
        import re as _re
        m = _re.search(r'<[^>]*sessionID[^>]*>([^<]+)</[^>]*sessionID>', resp.text)
        if not m:
            return None, None, "Login succeeded but no session ID returned"
        return http_session, m.group(1), None
    except Exception as e:
        return None, None, str(e)


def _polarion_soap_request(http_session, session_id, service, body_xml):
    """Send a SOAP request with session header. Returns (response_text, error)."""
    import xml.etree.ElementTree as ET

    soap_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<soapenv:Envelope xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/"'
        f'  xmlns:svc="http://ws.polarion.com/{service}-impl"'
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
        fault = None
        try:
            response_root = ET.fromstring(resp.text)
            for element in response_root.iter():
                if element.tag.rsplit('}', 1)[-1] == 'Fault':
                    fault = next(
                        (''.join(detail.itertext()).strip()
                         for detail in element.iter()
                         if detail.tag.rsplit('}', 1)[-1] in ('faultstring', 'Text')
                         and ''.join(detail.itertext()).strip()),
                        'Unknown SOAP fault'
                    )
                    break
        except ET.ParseError:
            pass
        if fault:
            fault = fault.replace(session_id, '[redacted]') if session_id else fault
            prefix = f"HTTP {resp.status_code}: " if resp.status_code != 200 else ''
            return None, prefix + fault
        if resp.status_code != 200:
            return None, f"HTTP {resp.status_code}: {service} request failed without a SOAP fault."
        return resp.text, None
    except Exception as e:
        return None, str(e)


def _polarion_list_projects(http_session, session_id):
    """List all Polarion projects via SOAP ProjectWebService."""
    import re as _re
    # Get root project group — URI comes as an attribute, not a child element
    body = '<svc:getRootProjectGroup/>'
    resp_text, err = _polarion_soap_request(http_session, session_id, 'ProjectWebService', body)
    if err:
        return None, f"getRootProjectGroup: {err}"

    # Extract URI from attribute: uri="subterra:..."
    grp_match = _re.search(r'getRootProjectGroupReturn[^>]*uri="([^"]+)"', resp_text)
    if not grp_match:
        # Fallback: try as child element
        grp_match = _re.search(r'<groupURI[^>]*>([^<]+)</groupURI>', resp_text)
    if not grp_match:
        return None, "Could not find root project group URI"
    group_uri = grp_match.group(1)

    # Get deep contained projects
    body2 = f'<svc:getDeepContainedProjects><svc:projectGroupURI>{group_uri}</svc:projectGroupURI></svc:getDeepContainedProjects>'
    resp_text2, err2 = _polarion_soap_request(http_session, session_id, 'ProjectWebService', body2)
    if err2:
        return None, f"getDeepContainedProjects: {err2}"

    # Namespace-aware regex: elements may be <ns2:id>, <ns4:name>, etc.
    _ns = r'(?:\w+:)?'  # optional namespace prefix

    # Each project is a <getDeepContainedProjectsReturn> block
    proj_blocks = _re.findall(
        r'<getDeepContainedProjectsReturn[^>]*>(.*?)</getDeepContainedProjectsReturn>',
        resp_text2, _re.DOTALL
    )
    projects = []
    for block in proj_blocks:
        id_m = _re.search(rf'<{_ns}id[^>]*>([^<]+)</{_ns}id>', block)
        # Project name is the LAST <name> in the block (first <name> is the lead's name)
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
    # First, try the input directly — query a single project to see if it exists
    body = (
        '<svc:getProject>'
        f'<svc:projectID>{user_input}</svc:projectID>'
        '</svc:getProject>'
    )
    resp_text, err = _polarion_soap_request(http_session, session_id, 'ProjectWebService', body)
    if resp_text and 'unresolvable' not in resp_text:
        # Project ID is valid
        return user_input, None, None

    # Not a valid ID — try to resolve by display name
    projects, err = _polarion_list_projects(http_session, session_id)
    if err:
        return user_input, None, None  # Can't resolve, let the query try anyway

    input_lower = user_input.lower()
    # Exact name match first
    for pid, pname in projects:
        if pname.lower() == input_lower:
            return pid, pname, None
    # Starts-with match
    for pid, pname in projects:
        if pname.lower().startswith(input_lower):
            return pid, pname, None
    # Contains match
    for pid, pname in projects:
        if input_lower in pname.lower():
            return pid, pname, None

    # No match found — return original input so the query runs (and likely returns 0 results)
    return user_input, None, None


def _polarion_query_workitems(http_session, session_id, project_id, query, max_items=50):
    """Query work items via SOAP TrackerWebService.
    The query uses Polarion Lucene syntax, e.g. 'type:productRequirement'.
    This builds the full query as: 'project.id:<project> AND <user_query>'.
    Returns list of work item dicts.
    """
    import re as _re
    from html import unescape
    _ns = r'(?:\w+:)?'  # namespace prefix pattern

    full_query = f"project.id:{project_id}"
    if query and query.strip():
        full_query += f" AND {query.strip()}"

    # WSDL signature: queryWorkItemsLimited(query, sort, fields[], resultsLimit)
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

    # Parse work items from SOAP XML
    items = []

    # Each work item is a <queryWorkItemsLimitedReturn> block
    #   — also capture the uri="..." attribute for later test-steps lookup
    wi_blocks_raw = _re.findall(
        r'<queryWorkItemsLimitedReturn([^>]*)>(.*?)</queryWorkItemsLimitedReturn>',
        resp_text, _re.DOTALL
    )
    wi_blocks = [(attrs, body) for attrs, body in wi_blocks_raw]

    if not wi_blocks:
        return [], None  # No items found (not an error)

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
        #    does not accidentally match a nested <id> (e.g. author's <id>
        #    appearing before the work-item's own top-level <id>).
        clean_block = work_block
        for field in ['type', 'status', 'severity', 'priority', 'author']:
            m = _re.search(
                rf'<{_ns}{field}[^>]*>.*?<{_ns}id[^>]*>([^<]+)</{_ns}id>.*?</{_ns}{field}>',
                work_block, _re.DOTALL
            )
            if m:
                wi[field] = unescape(m.group(1))
            # Strip the whole nested block (even if we didn't capture an id)
            clean_block = _re.sub(
                rf'<{_ns}{field}[^>]*>.*?</{_ns}{field}>',
                '', clean_block, count=1, flags=_re.DOTALL
            )
            # Also strip self-closing variant  <ns:field ... />
            clean_block = _re.sub(
                rf'<{_ns}{field}[^/]*/>', '', clean_block, count=1
            )

        # ── Step 2: Extract SIMPLE (text-only) fields from cleaned block
        for field in ['id', 'title', 'created', 'updated', 'resolution']:
            m = _re.search(rf'<{_ns}{field}[^>]*>([^<]*)</{_ns}{field}>', clean_block)
            if m:
                wi[field] = unescape(m.group(1))

        # ── Step 3: Fallback — if type is still missing, try simple text
        if 'type' not in wi:
            type_simple = _re.search(rf'<{_ns}type[^>]*>([^<]+)</{_ns}type>', block)
            if type_simple:
                wi['type'] = unescape(type_simple.group(1))

        # ── Step 4: Extract description (may contain HTML/CDATA)
        desc_m = _re.search(rf'<{_ns}description[^>]*>(.*?)</{_ns}description>', block, _re.DOTALL)
        if desc_m:
            desc = desc_m.group(1)
            # Strip CDATA wrapper if present
            cdata_m = _re.search(r'<!\[CDATA\[(.*?)\]\]>', desc, _re.DOTALL)
            if cdata_m:
                desc = cdata_m.group(1)
            # Check for nested <value> or <content>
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

        # ── Step 6: Extract author name (fallback to <name> inside <author>)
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
            steps, _ = _polarion_get_test_steps(http_session, session_id, wi['_uri'])
            if steps:
                wi['testSteps'] = steps

    return items, None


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
        f'<svc:workitemURI>{workitem_uri}</svc:workitemURI>'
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
        # Include test steps if present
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
    'designSpec': 'Design Specifications',
    'useCondition': 'Use Conditions',
    'hwTestReport': 'HW Test Reports',
    'userStory': 'User Stories',
    'heading': 'Headings',
}


def _polarion_export_to_word(items, project_id, query_desc, export_root=None):
    """Export Polarion work items to a formatted Word document.

    Saves to: <export_root>/Export/Polarion/<project_id>/<TypeFolder>/<filename>.docx
    If items contain mixed types, groups them into separate files per type.
    Returns list of saved file paths, or (None, error).
    """
    from docx.shared import Pt, Inches, RGBColor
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

        # Create Word document
        doc = Document()

        # Title
        title_para = doc.add_heading(f'Polarion Work Items — {folder_name}', level=0)
        title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Metadata paragraph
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

        doc.add_paragraph()  # spacer

        # Summary table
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

        # Detailed section for each work item
        doc.add_heading('Detailed Work Items', level=1)

        for i, wi in enumerate(type_items, 1):
            wi_id = wi.get('id', '?')
            title = wi.get('title', '(no title)')

            doc.add_heading(f'{wi_id} — {title}', level=2)

            # Fields table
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
                    # Bold the label
                    for run in row_cells[0].paragraphs[0].runs:
                        run.font.bold = True
                        run.font.size = Pt(9)
                    for run in row_cells[1].paragraphs[0].runs:
                        run.font.size = Pt(9)

            # Description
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

            # Add a small spacer between items
            if i < len(type_items):
                doc.add_paragraph()
                doc.add_paragraph('─' * 60)

        # Save file
        timestamp = _time.strftime('%Y%m%d_%H%M%S')
        filename = f"{project_id}_{wi_type}_{timestamp}.docx"
        filepath = os.path.join(export_dir, filename)
        doc.save(filepath)
        saved_files.append(filepath)

    return saved_files, None


def scan_polarion_dialog():
    """Open a dialog to query Polarion work items and load them for GPT analysis."""
    global loaded_image_base64, loaded_image_mime, folder_images

    if not POLARION_USERNAME or not POLARION_PASSWORD:
        messagebox.showerror("Polarion Error",
            "Polarion credentials not configured.\n\n"
            "Add to your .env file:\n"
            "POLARION_URL=https://polarion.ent.core.medtronic.com/polarion\n"
            "POLARION_USERNAME=your_username\n"
            "POLARION_PASSWORD=your_password")
        return

    # Create dialog window
    pol_win = tk.Toplevel(root)
    pol_win.title("Polarion ALM Connection")
    pol_win.geometry("580x440")
    pol_win.configure(bg=BG_COLOR)
    pol_win.transient(root)
    pol_win.grab_set()
    pol_win.attributes('-topmost', True)

    tk.Label(pol_win, text="🔗 Polarion ALM Connection (SOAP)", font=("Segoe UI", 12, "bold"),
             bg=BG_COLOR, fg="#1565c0").pack(pady=(10, 4))

    # Instruction banner
    instr_frame = tk.Frame(pol_win, bg="#e3f2fd", bd=1, relief=tk.SOLID)
    instr_frame.pack(fill=tk.X, padx=20, pady=(0, 8))
    tk.Label(instr_frame,
             text="Connect to Polarion to load Work Items (Requirements, Test Cases,\n"
                  "Defects, etc.) for GPT analysis. Enter Project ID and Query below.\n"
                  "Click 'List Projects' to discover available Project IDs.",
             font=("Segoe UI", 9), bg="#e3f2fd", fg="#1565c0",
             justify=tk.LEFT).pack(padx=8, pady=6)

    fields_frame = tk.Frame(pol_win, bg=BG_COLOR)
    fields_frame.pack(fill=tk.X, padx=20)

    tk.Label(fields_frame, text="Polarion URL:", font=("Segoe UI", 9), bg=BG_COLOR, anchor=tk.W).pack(fill=tk.X)
    pol_url_entry = tk.Entry(fields_frame, font=("Segoe UI", 9), width=60)
    pol_url_entry.pack(fill=tk.X, pady=(0, 6))
    pol_url_entry.insert(0, POLARION_URL)

    tk.Label(fields_frame, text="Project ID:", font=("Segoe UI", 9), bg=BG_COLOR, anchor=tk.W).pack(fill=tk.X)
    pol_project_entry = tk.Entry(fields_frame, font=("Segoe UI", 9), width=60)
    pol_project_entry.pack(fill=tk.X, pady=(0, 6))
    pol_project_entry.insert(0, "")

    tk.Label(fields_frame, text="Query (Polarion Lucene syntax — leave blank for all items):",
             font=("Segoe UI", 9), bg=BG_COLOR, anchor=tk.W).pack(fill=tk.X)
    pol_query_entry = tk.Entry(fields_frame, font=("Segoe UI", 9), width=60)
    pol_query_entry.pack(fill=tk.X, pady=(0, 6))
    pol_query_entry.insert(0, "")

    tk.Label(fields_frame, text="Max Items:", font=("Segoe UI", 9), bg=BG_COLOR, anchor=tk.W).pack(fill=tk.X)
    pol_max_entry = tk.Entry(fields_frame, font=("Segoe UI", 9), width=10)
    pol_max_entry.pack(anchor=tk.W, pady=(0, 6))
    pol_max_entry.insert(0, "50")

    # Quick-select buttons for common queries
    quick_frame = tk.Frame(pol_win, bg=BG_COLOR)
    quick_frame.pack(fill=tk.X, padx=20, pady=(0, 5))
    tk.Label(quick_frame, text="Quick:", font=("Segoe UI", 8), bg=BG_COLOR, fg="#888888").pack(side=tk.LEFT)
    for label, query in [("Product Req", "type:productRequirement"),
                         ("System Req", "type:systemRequirement"),
                         ("SW Req", "type:swRequirement"),
                         ("HW Req", "type:hwRequirement"),
                         ("Design Spec", "type:designSpec"),
                         ("SW Test Case", "type:swTestCase"),
                         ("Defects", "type:defect"),
                         ("All Items", "")]:
        tk.Button(quick_frame, text=label, font=("Segoe UI", 8),
                  bg="#e3f2fd", fg="#1565c0", relief=tk.FLAT, cursor="hand2",
                  command=lambda q=query: (pol_query_entry.delete(0, tk.END),
                                           pol_query_entry.insert(0, q))
                  ).pack(side=tk.LEFT, padx=3)

    def _discover_types_in_project():
        """Query the current project without a type filter and list all distinct type IDs found."""
        proj = pol_project_entry.get().strip()
        if not proj:
            messagebox.showwarning("No Project", "Enter a Project ID first.")
            return
        status_label.config(text="Logging in to Polarion...", fg="#e65100")
        pol_win.update()
        http_session, session_id, err = _polarion_soap_login()
        if err:
            status_label.config(text=f"Login failed: {err[:80]}", fg="#c62828")
            messagebox.showerror("Polarion Error", f"Could not log in:\n\n{err}")
            return
        status_label.config(text=f"Discovering types in '{proj}' (sampling up to 2000 items)...", fg="#e65100")
        pol_win.update()
        all_items, diag_err = _polarion_query_workitems(http_session, session_id, proj, "", max_items=2000)
        if diag_err:
            messagebox.showerror("Query Error", f"Could not query project:\n\n{diag_err[:300]}")
            status_label.config(text="Type discovery failed.", fg="#c62828")
            return
        if not all_items:
            messagebox.showinfo("No Items", f"Project '{proj}' returned 0 items.\n\nCheck the Project ID or your access rights.")
            status_label.config(text="No items found.", fg="#888888")
            return
        type_counts = {}
        for wi in all_items:
            t = wi.get('type', '(unknown)')
            type_counts[t] = type_counts.get(t, 0) + 1
        lines = [f"Project '{proj}' — {len(all_items)} items sampled\n",
                 "Work item types found:\n",
                 "─" * 40]
        for t, c in sorted(type_counts.items()):
            lines.append(f"  {t:<35}  ({c} item{'s' if c != 1 else ''})")
        lines += ["", "To load a type, click its Quick button or type:", "  type:<typeName>  in the Query field above."]
        # Show result in scrollable dialog
        _win = tk.Toplevel(pol_win)
        _win.title(f"Available Types — {proj}")
        _win.configure(bg=BG_COLOR)
        _win.geometry("480x360")
        _txt = tk.Text(_win, font=("Consolas", 10), bg="#1e1e1e", fg="#d4d4d4",
                       relief=tk.FLAT, wrap=tk.NONE, padx=10, pady=8)
        _txt.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        _txt.insert(tk.END, "\n".join(lines))
        _txt.config(state=tk.DISABLED)
        tk.Button(_win, text="Close", command=_win.destroy,
                  bg="#424242", fg="white", relief=tk.FLAT, padx=14
                  ).pack(pady=(0, 10))
        status_label.config(text=f"Found {len(type_counts)} type(s) in '{proj}'.", fg="#2e7d32")

    tk.Button(quick_frame, text="🔍 List Types", font=("Segoe UI", 8),
              bg="#fff8e1", fg="#e65100", relief=tk.FLAT, cursor="hand2",
              command=_discover_types_in_project
              ).pack(side=tk.LEFT, padx=(8, 3))

    status_label = tk.Label(pol_win, text="", font=("Segoe UI", 9), bg=BG_COLOR, fg="#888888")
    status_label.pack(fill=tk.X, padx=20)

    def do_list_projects():
        """List available projects in a searchable, scrollable window."""
        status_label.config(text="Logging in to Polarion...", fg="#e65100")
        pol_win.update()

        http_session, session_id, err = _polarion_soap_login()
        if err:
            status_label.config(text=f"Login failed: {err[:80]}", fg="#c62828")
            messagebox.showerror("Polarion Error", f"Could not log in:\n\n{err}")
            return

        status_label.config(text="Fetching project list...", fg="#e65100")
        pol_win.update()

        projects, err = _polarion_list_projects(http_session, session_id)
        if err:
            status_label.config(text=f"Error: {err[:80]}", fg="#c62828")
            messagebox.showerror("Polarion Error", f"Could not list projects:\n\n{err}")
            return
        if not projects:
            status_label.config(text="No projects found", fg="#888888")
            messagebox.showinfo("Polarion", "No projects found (or no access).")
            return

        status_label.config(text=f"Found {len(projects)} projects", fg="#2e7d32")

        # ── Open a searchable project browser window ──
        proj_win = tk.Toplevel(pol_win)
        proj_win.title(f"Polarion Projects ({len(projects)} found)")
        proj_win.geometry("640x480")
        proj_win.configure(bg=BG_COLOR)
        proj_win.transient(pol_win)
        proj_win.grab_set()

        tk.Label(proj_win, text=f"Polarion Projects — {len(projects)} found",
                 font=("Segoe UI", 11, "bold"), bg=BG_COLOR, fg="#1565c0").pack(pady=(10, 4))

        # Search bar
        search_frame = tk.Frame(proj_win, bg=BG_COLOR)
        search_frame.pack(fill=tk.X, padx=16, pady=(0, 6))
        tk.Label(search_frame, text="Search:", font=("Segoe UI", 9),
                 bg=BG_COLOR).pack(side=tk.LEFT, padx=(0, 6))
        search_var = tk.StringVar()
        search_entry = tk.Entry(search_frame, textvariable=search_var,
                                font=("Segoe UI", 9), width=40)
        search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        match_label = tk.Label(search_frame, text="", font=("Segoe UI", 8),
                               bg=BG_COLOR, fg="#888888")
        match_label.pack(side=tk.LEFT, padx=(8, 0))

        # Listbox with scrollbar
        list_frame = tk.Frame(proj_win, bg="white", bd=1, relief=tk.SOLID)
        list_frame.pack(fill=tk.BOTH, expand=True, padx=16, pady=(0, 6))

        scrollbar = tk.Scrollbar(list_frame, orient=tk.VERTICAL)
        listbox = tk.Listbox(list_frame, font=("Courier New", 9),
                             yscrollcommand=scrollbar.set,
                             selectmode=tk.SINGLE,
                             activestyle="dotbox",
                             bg="white", fg="#1a1a1a",
                             selectbackground="#1565c0", selectforeground="white")
        scrollbar.config(command=listbox.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Populate listbox and handle live search
        all_lines = [(f"{pid:<30}  {name}", pid) for pid, name in projects]

        def _refresh_list(*_):
            term = search_var.get().strip().lower()
            listbox.delete(0, tk.END)
            matches = [(line, pid) for line, pid in all_lines
                       if term in line.lower()] if term else all_lines
            for line, _ in matches:
                listbox.insert(tk.END, line)
            match_label.config(text=f"{len(matches)} match(es)" if term else "")

        search_var.trace_add("write", _refresh_list)
        _refresh_list()
        search_entry.focus_set()
        # Pre-fill search with any text already in the project ID field
        existing = pol_project_entry.get().strip()
        if existing:
            search_var.set(existing)

        def _use_selected():
            sel = listbox.curselection()
            if not sel:
                messagebox.showwarning("No Selection", "Click a project row first.")
                return
            line = listbox.get(sel[0])
            pid = line.split()[0].strip()
            pol_project_entry.delete(0, tk.END)
            pol_project_entry.insert(0, pid)
            proj_win.destroy()

        def _save_to_file():
            import tkinter.filedialog as _fd
            path = _fd.asksaveasfilename(
                title="Save Project List",
                defaultextension=".txt",
                initialfile="polarion_projects.txt",
                filetypes=[("Text File", "*.txt"), ("CSV", "*.csv")],
            )
            if not path:
                return
            with open(path, "w", encoding="utf-8") as f:
                f.write(f"Polarion Projects — {len(projects)} total\n")
                f.write("=" * 60 + "\n")
                for pid, name in projects:
                    f.write(f"{pid:<30}  {name}\n")
            messagebox.showinfo("Saved", f"Project list saved to:\n{path}")

        # Double-click to use
        listbox.bind("<Double-Button-1>", lambda _e: _use_selected())

        btn_frame2 = tk.Frame(proj_win, bg=BG_COLOR)
        btn_frame2.pack(pady=(0, 10))
        tk.Button(btn_frame2, text="✔ Use Selected ID",
                  command=_use_selected,
                  font=("Segoe UI", 9, "bold"), bg="#1565c0", fg="white",
                  relief=tk.FLAT, cursor="hand2", padx=12, pady=3
                  ).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame2, text="💾 Save List to File",
                  command=_save_to_file,
                  font=("Segoe UI", 9), bg="#2e7d32", fg="white",
                  relief=tk.FLAT, cursor="hand2", padx=12, pady=3
                  ).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame2, text="Close",
                  command=proj_win.destroy,
                  font=("Segoe UI", 9), bg="#888888", fg="white",
                  relief=tk.FLAT, cursor="hand2", padx=12, pady=3
                  ).pack(side=tk.LEFT, padx=5)

    def do_scan():
        global loaded_image_base64, loaded_image_mime, folder_images
        project_id = pol_project_entry.get().strip()
        query = pol_query_entry.get().strip()
        try:
            max_items = int(pol_max_entry.get().strip())
        except ValueError:
            max_items = 50

        if not project_id:
            messagebox.showerror("Missing Info",
                "Please enter a Project ID.\n\n"
                "Click 'List Projects' to see available projects.")
            return

        status_label.config(text="Logging in to Polarion...", fg="#e65100")
        pol_win.update()

        http_session, session_id, err = _polarion_soap_login()
        if err:
            messagebox.showerror("Polarion Error", f"Login failed:\n\n{err}")
            status_label.config(text="Login failed", fg="#c62828")
            return

        status_label.config(text="Resolving project...", fg="#e65100")
        pol_win.update()

        # Auto-resolve display name to project short code
        resolved_id, resolved_name, _ = _polarion_resolve_project_id(
            http_session, session_id, project_id)
        if resolved_id != project_id:
            status_label.config(
                text=f"Resolved '{project_id}' → '{resolved_id}' ({resolved_name})",
                fg="#2e7d32")
            pol_win.update()
            project_id = resolved_id

        status_label.config(text="Querying work items...", fg="#e65100")
        pol_win.update()

        items, err = _polarion_query_workitems(http_session, session_id, project_id, query, max_items=max_items)
        if err:
            messagebox.showerror("Polarion Error",
                f"Could not query work items:\n\n{err}")
            status_label.config(text="Query failed", fg="#c62828")
            return

        item_count = len(items)
        if item_count == 0:
            query_desc = query if query else "(all items)"
            # ── Diagnostic fallback: probe whether the project is accessible at all ──
            diag_hint = ""
            if query.strip():
                status_label.config(text="Diagnosing — discovering all work item types in project...", fg="#e65100")
                pol_win.update()
                # Use a large sample to catch all type names (projects can have thousands of items)
                all_items, _diag_err = _polarion_query_workitems(
                    http_session, session_id, project_id, "", max_items=2000)
                if _diag_err:
                    diag_hint = f"\n\nDiagnostic query error: {_diag_err[:200]}"
                elif all_items:
                    type_counts = {}
                    for wi in all_items:
                        t = wi.get('type', '?')
                        type_counts[t] = type_counts.get(t, 0) + 1
                    type_list = "\n".join(
                        f"    • {t}  ({c} item{'s' if c != 1 else ''})"
                        for t, c in sorted(type_counts.items())
                    ) or "    (none detected)"
                    total = sum(type_counts.values())
                    diag_hint = (
                        f"\n\n✅ Diagnostic: Project '{project_id}' IS accessible.\n"
                        f"   Sampled {total} item(s) — types found:\n"
                        f"{type_list}\n\n"
                        f"   ➜ Your query '{query}' matched 0 items.\n"
                        f"   Use one of the type names above in your query, e.g.  type:swRequirement"
                    )
                else:
                    diag_hint = (
                        f"\n\n⚠️ Diagnostic: Project '{project_id}' returned 0 items even "
                        f"without a type filter.\n"
                        f"   This usually means your account ({POLARION_USERNAME}) does not "
                        f"have SOAP API read access to this project,\n"
                        f"   or the project ID is wrong. Try 'List Projects' to confirm."
                    )
            if not diag_hint:
                diag_hint = (
                    f"\n\nPossible causes:\n"
                    f"• Your account ({POLARION_USERNAME}) may not have\n"
                    f"  SOAP API read access to this project.\n"
                    f"  (The project may show as 'unresolvable' via API.)\n"
                    f"• The work item type name may be different\n"
                    f"  (e.g. 'productRequirement' not 'requirement').\n\n"
                    f"Try:\n"
                    f"• Click 'All Items' to search without type filter\n"
                    f"• Click 'List Projects' to see accessible projects\n"
                    f"• Ask your Polarion admin to grant API access"
                )
            messagebox.showinfo("No Results",
                f"No work items found for:\n"
                f"  Project: {project_id}\n"
                f"  Query: {query_desc}"
                f"{diag_hint}")
            status_label.config(text="No results — see dialog for diagnostics", fg="#888888")
            return

        # ---- Show preview list window ----
        query_desc = query if query else "(all items)"
        _show_workitem_preview(pol_win, items, project_id, query_desc)

    def _show_workitem_preview(parent_win, items, project_id, query_desc):
        """Show a scrollable list of work items with checkboxes for selection."""
        global loaded_image_base64, loaded_image_mime, folder_images

        preview_win = tk.Toplevel(root)
        preview_win.title(f"Polarion Work Items — {project_id}")
        preview_win.geometry("820x520")
        preview_win.configure(bg=BG_COLOR)
        preview_win.transient(root)
        preview_win.grab_set()
        preview_win.attributes('-topmost', True)

        item_count = len(items)
        tk.Label(preview_win,
                 text=f"📋 {item_count} Work Item(s) Found — Project: {project_id}",
                 font=("Segoe UI", 12, "bold"), bg=BG_COLOR, fg="#1565c0"
                 ).pack(pady=(10, 2))
        tk.Label(preview_win,
                 text=f"Query: {query_desc}",
                 font=("Segoe UI", 9), bg=BG_COLOR, fg="#888888"
                 ).pack(pady=(0, 6))

        # Select All / Deselect All buttons
        sel_frame = tk.Frame(preview_win, bg=BG_COLOR)
        sel_frame.pack(fill=tk.X, padx=15, pady=(0, 4))

        check_vars = []  # list of BooleanVar for each row

        def select_all():
            for v in check_vars:
                v.set(True)

        def deselect_all():
            for v in check_vars:
                v.set(False)

        tk.Button(sel_frame, text="✅ Select All", font=("Segoe UI", 8),
                  bg="#e8f5e9", fg="#2e7d32", relief=tk.FLAT, cursor="hand2",
                  command=select_all).pack(side=tk.LEFT, padx=4)
        tk.Button(sel_frame, text="⬜ Deselect All", font=("Segoe UI", 8),
                  bg="#fce4ec", fg="#c62828", relief=tk.FLAT, cursor="hand2",
                  command=deselect_all).pack(side=tk.LEFT, padx=4)
        tk.Label(sel_frame, text=f"  {item_count} item(s)",
                 font=("Segoe UI", 8), bg=BG_COLOR, fg="#888888").pack(side=tk.LEFT, padx=8)

        # Scrollable frame for work item list
        list_outer = tk.Frame(preview_win, bg="white", bd=1, relief=tk.SOLID)
        list_outer.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 8))

        canvas = tk.Canvas(list_outer, bg="white", highlightthickness=0)
        scrollbar = tk.Scrollbar(list_outer, orient=tk.VERTICAL, command=canvas.yview)
        scroll_frame = tk.Frame(canvas, bg="white")

        scroll_frame.bind("<Configure>",
                          lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scroll_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Mouse wheel scrolling
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        canvas.bind_all("<MouseWheel>", _on_mousewheel)

        # Header row
        hdr_frame = tk.Frame(scroll_frame, bg="#e3f2fd")
        hdr_frame.pack(fill=tk.X, padx=2, pady=(2, 0))
        tk.Label(hdr_frame, text="  ", width=3, bg="#e3f2fd",
                 font=("Segoe UI", 8, "bold")).pack(side=tk.LEFT)
        tk.Label(hdr_frame, text="ID", width=14, anchor=tk.W, bg="#e3f2fd",
                 font=("Segoe UI", 8, "bold")).pack(side=tk.LEFT)
        tk.Label(hdr_frame, text="Type", width=20, anchor=tk.W, bg="#e3f2fd",
                 font=("Segoe UI", 8, "bold")).pack(side=tk.LEFT)
        tk.Label(hdr_frame, text="Status", width=12, anchor=tk.W, bg="#e3f2fd",
                 font=("Segoe UI", 8, "bold")).pack(side=tk.LEFT)
        tk.Label(hdr_frame, text="Title", anchor=tk.W, bg="#e3f2fd",
                 font=("Segoe UI", 8, "bold")).pack(side=tk.LEFT, fill=tk.X, expand=True)

        # Data rows
        for i, wi in enumerate(items):
            row_bg = "#ffffff" if i % 2 == 0 else "#f5f5f5"
            row_frame = tk.Frame(scroll_frame, bg=row_bg)
            row_frame.pack(fill=tk.X, padx=2)

            var = tk.BooleanVar(value=True)  # selected by default
            check_vars.append(var)
            tk.Checkbutton(row_frame, variable=var, bg=row_bg,
                           activebackground=row_bg).pack(side=tk.LEFT, padx=(4, 0))
            tk.Label(row_frame, text=wi.get('id', '?'), width=14, anchor=tk.W,
                     bg=row_bg, font=("Segoe UI", 8), fg="#1565c0"
                     ).pack(side=tk.LEFT)
            tk.Label(row_frame, text=wi.get('type', '?'), width=20, anchor=tk.W,
                     bg=row_bg, font=("Segoe UI", 8)
                     ).pack(side=tk.LEFT)
            tk.Label(row_frame, text=wi.get('status', '?'), width=12, anchor=tk.W,
                     bg=row_bg, font=("Segoe UI", 8)
                     ).pack(side=tk.LEFT)
            tk.Label(row_frame, text=wi.get('title', '(no title)'), anchor=tk.W,
                     bg=row_bg, font=("Segoe UI", 8), wraplength=350
                     ).pack(side=tk.LEFT, fill=tk.X, expand=True)

        def do_load_selected():
            global loaded_image_base64, loaded_image_mime, folder_images
            set_loaded_source_files([])
            selected_items = [wi for wi, var in zip(items, check_vars) if var.get()]
            if not selected_items:
                messagebox.showwarning("No Selection", "Please select at least one work item to load.")
                return

            # Unbind mousewheel before closing
            canvas.unbind_all("<MouseWheel>")
            preview_win.destroy()
            parent_win.destroy()

            # Format and load into document panel
            formatted = _polarion_format_workitems(selected_items)
            loaded_image_base64 = None
            loaded_image_mime = None
            folder_images = []

            selected_count = len(selected_items)
            header = (f"🔗 POLARION ALM: {POLARION_URL}\n"
                      f"📋 Project: {project_id}\n"
                      f"🔍 Query: {query_desc}\n"
                      f"✅ {selected_count} work item(s) loaded"
                      f" (from {item_count} found)\n"
                      f"{'='*60}\n\n")
            combined = header + formatted

            # Check if Polarion content is already in the panel — append if so, replace if not
            existing_text = document_text.get(1.0, tk.END).strip()
            is_polarion_content = existing_text.startswith("🔗 POLARION ALM:")

            if is_polarion_content:
                # Append with a clear separator so the two loads are distinct
                separator = f"\n\n{'='*60}\n➕ APPENDED: {query_desc} ({selected_count} items)\n{'='*60}\n\n"
                document_text.config(state=tk.NORMAL)
                document_text.insert(tk.END, separator + formatted)
                # Append to corpus entries rather than replacing
                new_entry = {
                    "name": f"Polarion {project_id} — {query_desc}",
                    "path": project_id,
                    "content": formatted,
                }
                set_loaded_corpus_entries(loaded_corpus_entries + [new_entry])
                existing_label = file_label.cget("text")
                file_label.config(
                    text=existing_label + f" + {query_desc} ({selected_count})",
                    fg="#1565c0")
                status_bar.config(
                    text=f"✅ Appended {selected_count} Polarion work items ({query_desc}) — now click Polarion Draft for full analysis",
                    fg="#2e7d32")
            else:
                # First load — replace any non-Polarion content
                reset_conversation_history()
                set_loaded_corpus_entries([{
                    "name": f"Polarion {project_id} — {query_desc}",
                    "path": project_id,
                    "content": formatted,
                }])
                document_text.delete(1.0, tk.END)
                document_text.insert(tk.END, combined)
                file_label.config(
                    text=f"Polarion: {project_id} ({selected_count} items) | Query: {query_desc}",
                    fg="#1565c0")
                status_bar.config(
                    text=f"✅ Loaded {selected_count} Polarion work items — load more types or click Polarion Draft",
                    fg="#2e7d32")

        def do_cancel_preview():
            canvas.unbind_all("<MouseWheel>")
            preview_win.destroy()

        def do_export_to_word():
            selected_items = [wi for wi, var in zip(items, check_vars) if var.get()]
            if not selected_items:
                messagebox.showwarning("No Selection", "Please select at least one work item to export.")
                return

            saved_files, err = _polarion_export_to_word(
                selected_items, project_id, query_desc)
            if err:
                messagebox.showerror("Export Error", f"Could not export:\n\n{err}")
                return

            # Show success with file paths and open folder
            file_list = "\n".join(f"  📄 {os.path.basename(f)}" for f in saved_files)
            folder_paths = set(os.path.dirname(f) for f in saved_files)
            folder_list = "\n".join(f"  📁 {p}" for p in folder_paths)

            messagebox.showinfo("Export Complete",
                f"Exported {len(selected_items)} work item(s) to Word:\n\n"
                f"{file_list}\n\n"
                f"Saved to:\n{folder_list}")

            # Open the export folder in Windows Explorer
            for folder in folder_paths:
                os.startfile(folder)

        # Bottom buttons
        btn_frame2 = tk.Frame(preview_win, bg=BG_COLOR)
        btn_frame2.pack(pady=(0, 10))
        tk.Button(btn_frame2, text="📥 Load Selected",
                  command=do_load_selected,
                  font=("Segoe UI", 10, "bold"), bg="#1565c0", fg="white",
                  relief=tk.FLAT, cursor="hand2", padx=15, pady=4
                  ).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame2, text="📄 Export to Word",
                  command=do_export_to_word,
                  font=("Segoe UI", 10, "bold"), bg="#2e7d32", fg="white",
                  relief=tk.FLAT, cursor="hand2", padx=15, pady=4
                  ).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame2, text="Cancel",
                  command=do_cancel_preview,
                  font=("Segoe UI", 10), bg="#888888", fg="white",
                  relief=tk.FLAT, cursor="hand2", padx=15, pady=4
                  ).pack(side=tk.LEFT, padx=5)

    btn_frame = tk.Frame(pol_win, bg=BG_COLOR)
    btn_frame.pack(pady=8)
    tk.Button(btn_frame, text="📋 List Projects", command=do_list_projects,
             font=("Segoe UI", 10), bg="#78909c", fg="white",
             relief=tk.FLAT, cursor="hand2", padx=12, pady=4).pack(side=tk.LEFT, padx=5)
    tk.Button(btn_frame, text="🔍 Load Work Items", command=do_scan,
             font=("Segoe UI", 10, "bold"), bg="#1565c0", fg="white",
             relief=tk.FLAT, cursor="hand2", padx=12, pady=4).pack(side=tk.LEFT, padx=5)
    tk.Button(btn_frame, text="Cancel", command=pol_win.destroy,
             font=("Segoe UI", 10), bg="#888888", fg="white",
             relief=tk.FLAT, cursor="hand2", padx=12, pady=4).pack(side=tk.LEFT, padx=5)


def display_gpt_result(response):
    """Parse and display the GPT API response."""
    try:
        result = response.json()
        # Extract the actual message content from the OpenAI-style response
        if "choices" in result and len(result["choices"]) > 0:
            content = result["choices"][0].get("message", {}).get("content", "")
            if not content:
                content = str(result)
        else:
            content = str(result)

        gpt_response.config(state=tk.NORMAL)
        gpt_response.delete(1.0, tk.END)
        gpt_response.insert(tk.END, content)
        gpt_response.config(state=tk.DISABLED)
        return content
    except Exception as e:
        gpt_response.config(state=tk.NORMAL)
        gpt_response.delete(1.0, tk.END)
        content = f"Error parsing response: {e}\n\nRaw: {response.text[:1000]}"
        gpt_response.insert(tk.END, content)
        gpt_response.config(state=tk.DISABLED)
        return content


def save_gpt_response():
    """Save the current GPT response to DOCX, XLSX, PPTX, or TXT."""
    response_text = gpt_response.get(1.0, tk.END).strip()
    if not response_text:
        messagebox.showerror("No Response", "There is no GPT response to save yet.")
        return

    suggested_name = build_export_filename("gpt_response", ".docx")
    output_path = filedialog.asksaveasfilename(
        title="Save GPT Response",
        defaultextension=".docx",
        initialfile=suggested_name,
        filetypes=[
            ("Word Document", "*.docx"),
            ("Excel Workbook", "*.xlsx"),
            ("PowerPoint Presentation", "*.pptx"),
            ("Text File", "*.txt"),
        ],
    )
    if not output_path:
        return

    try:
        save_response_to_file(
            output_path,
            response_text,
            question=question_entry.get(1.0, tk.END).strip(),
            model_name=MODEL_NAME,
        )
        status_bar.config(text=f"Saved GPT response to: {output_path}", fg="#2e7d32")
        messagebox.showinfo("Export Complete", f"GPT response saved to:\n\n{output_path}")
    except Exception as exc:
        messagebox.showerror("Export Error", str(exc))
        status_bar.config(text="Failed to save GPT response", fg="#c62828")

def export_drawing_diff_report():
    """Export the current drawing comparison response as a dedicated DOCX report."""
    response_text = gpt_response.get(1.0, tk.END).strip()
    if not response_text:
        messagebox.showerror("Drawing Diff Export", "There is no GPT response to export yet.")
        return

    if not is_drawing_diff_response(response_text):
        messagebox.showerror(
            "Drawing Diff Export",
            "The current response is not a drawing difference report. Run Image Verify on two drawing revisions first.",
        )
        return

    suggested_name = build_export_filename("drawing_diff_report", ".docx")
    output_path = filedialog.asksaveasfilename(
        title="Save Drawing Difference Report",
        defaultextension=".docx",
        initialfile=suggested_name,
        filetypes=[("Word Document", "*.docx")],
    )
    if not output_path:
        return

    try:
        save_drawing_diff_report_to_file(
            output_path,
            response_text,
            question=question_entry.get(1.0, tk.END).strip(),
            model_name=MODEL_NAME,
        )
        status_bar.config(text=f"Saved drawing diff report to: {output_path}", fg="#2e7d32")
        messagebox.showinfo("Export Complete", f"Drawing diff report saved to:\n\n{output_path}")
    except Exception as exc:
        messagebox.showerror("Export Error", str(exc))
        status_bar.config(text="Failed to save drawing diff report", fg="#c62828")


def export_vv_traceability_workbook():
    """Export the current V&V response to an Excel-ready traceability workbook after explicit user confirmation."""
    if current_response_analysis_type != "vv":
        messagebox.showerror("V&V Export", "The current response is not a V&V analysis.")
        return

    response_text = gpt_response.get(1.0, tk.END).strip()
    if not response_text:
        messagebox.showerror("V&V Export", "There is no V&V analysis response to export.")
        return

    confirmed = messagebox.askyesno(
        "V&V Traceability Export",
        "Do you want to create the stricter Excel-ready V&V traceability workbook now?",
    )
    if not confirmed:
        return

    suggested_name = build_export_filename("vv_traceability", ".xlsx")
    output_path = filedialog.asksaveasfilename(
        title="Save V&V Traceability Workbook",
        defaultextension=".xlsx",
        initialfile=suggested_name,
        filetypes=[("Excel Workbook", "*.xlsx")],
    )
    if not output_path:
        return

    try:
        save_vv_traceability_to_file(
            output_path,
            response_text,
            question=question_entry.get(1.0, tk.END).strip(),
            model_name=MODEL_NAME,
        )
        status_bar.config(text=f"Saved V&V traceability workbook to: {output_path}", fg="#2e7d32")
        messagebox.showinfo("Export Complete", f"V&V traceability workbook saved to:\n\n{output_path}")
    except Exception as exc:
        messagebox.showerror("Export Error", str(exc))
        status_bar.config(text="Failed to save V&V traceability workbook", fg="#c62828")

def refresh_api_token(interactive=True):
    """Refresh the API token. Returns True on success, False on failure."""
    global current_api_token, current_refresh_token
    headers = {
        "api-token": current_api_token,
        "refresh-token": current_refresh_token,
        "subscription-key": SUBSCRIPTION_KEY,
        "api-version": "3.0"
    }
    try:
        response = requests.post(REFRESH_URL, headers=headers, timeout=REQUEST_TIMEOUT_SECONDS)
        if response.status_code == 200:
            tokens = response.json()
            current_api_token = tokens.get("apiToken", current_api_token)
            current_refresh_token = tokens.get("refreshToken", current_refresh_token)
            if interactive:
                messagebox.showinfo("Token Refreshed", "API token refreshed successfully!")
            return True
        else:
            if interactive:
                if response.status_code == 401:
                    messagebox.showerror(
                        "Tokens Expired — Action Required",
                        "Both your API Token and Refresh Token have expired.\n\n"
                        "To get new tokens:\n"
                        "  1. Go to: https://gpt.medtronic.com/apps/api-management/getting-started\n"
                        "  2. Log in and generate a new API Token + Refresh Token\n"
                        "  3. Open your .env file (Notepad) and update:\n"
                        "       API_TOKEN=<new token>\n"
                        "       REFRESH_TOKEN=<new refresh token>\n"
                        "  4. Save the file and restart this app\n\n"
                        f"Server response: {response.text[:200]}"
                    )
                else:
                    messagebox.showerror("Token Error", f"Status code: {response.status_code}\nResponse: {response.text[:300]}")
            return False
    except Exception as e:
        if interactive:
            messagebox.showerror("Connection Error", str(e))
        return False


def request_gpt_content(messages):
    """Send a prepared message list to GPT and return the assistant content."""
    global current_api_token
    headers = {
        "subscription-key": SUBSCRIPTION_KEY,
        "api-token": current_api_token,
        "api-version": "3.0"
    }
    payload = {
        "model": MODEL_NAME,
        "messages": messages,
        "temperature": 0,
        "max_tokens": 16000,
        "top_p": 1,
        "n": 1
    }
    api_url = BASE_URL.rstrip('/') + '/' + ENDPOINT.lstrip('/')

    last_exc = None
    for attempt in range(3):
        try:
            response = requests.post(api_url, json=payload, headers=headers, timeout=(30, 90))
            if response.status_code == 200:
                result = response.json()
                choices = result.get("choices", [])
                if choices:
                    return choices[0].get("message", {}).get("content", "") or str(result)
                return str(result)
            if response.status_code == 401:
                if refresh_api_token(interactive=False):
                    headers["api-token"] = current_api_token
                    response = requests.post(api_url, json=payload, headers=headers, timeout=(30, 90))
                    if response.status_code == 200:
                        result = response.json()
                        choices = result.get("choices", [])
                        if choices:
                            return choices[0].get("message", {}).get("content", "") or str(result)
                        return str(result)
                    raise RuntimeError(f"API Error {response.status_code}: {response.text[:500]}")
                raise RuntimeError(
                    "API Token expired and automatic refresh also failed (Refresh Token is also expired).\n\n"
                    "Action required:\n"
                    "  1. Go to: https://gpt.medtronic.com/apps/api-management/getting-started\n"
                    "  2. Generate a new API Token + Refresh Token\n"
                    "  3. Update API_TOKEN and REFRESH_TOKEN in your .env file\n"
                    "  4. Restart this application"
                )
            if response.status_code == 429:
                # Rate limited — wait and retry
                retry_after = int(response.headers.get("Retry-After", 10))
                import time as _time
                if progress_callback := None:
                    pass
                print(f"[RATE LIMIT] 429 received — waiting {retry_after}s before retry...")
                _time.sleep(retry_after)
                continue
            if response.status_code == 404:
                raise RuntimeError(f"404 Not Found: Check BASE_URL and ENDPOINT. URL: {api_url}")
            if response.status_code == 500 and attempt == 0:
                raw_error = response.text[:300]
                if refresh_api_token(interactive=False):
                    headers["api-token"] = current_api_token
                    continue
                raise RuntimeError(
                    f"API Error 500 — Gateway connection closed.\n\n"
                    f"Most likely causes:\n"
                    f"  1. API tokens have expired → click 'Refresh Token' button\n"
                    f"  2. Not connected to Medtronic VPN\n"
                    f"  3. Model name '{MODEL_NAME}' is unavailable\n\n"
                    f"Gateway response: {raw_error}"
                )
            raise RuntimeError(f"API Error {response.status_code}: {response.text[:500]}")
        except (requests.exceptions.Timeout, requests.exceptions.ReadTimeout) as exc:
            last_exc = exc
            import time as _time
            _time.sleep(5)
            continue
        except requests.exceptions.ConnectionError as exc:
            raise RuntimeError(f"Cannot reach {api_url}. Check your network or VPN.") from exc
    raise RuntimeError(f"API timed out after 3 attempts (90s each). Try again or check VPN.") from last_exc


def _display_analysis_answer(question, answer, metadata, profile_name):
    note = build_analysis_note(metadata)
    content = note + answer if note else answer
    gpt_response.config(state=tk.NORMAL)
    gpt_response.delete(1.0, tk.END)
    gpt_response.insert(tk.END, content)
    gpt_response.config(state=tk.DISABLED)
    set_current_response_analysis_type(profile_name)
    append_conversation_turn(question, content)


def _run_specialized_analysis(profile_name, missing_message, progress_prefix, success_message, failure_message, prepare_document=None, direct_limit=180_000, chunk_limit=120_000, collapse_limit=160_000, prepend_context=None):
    print(f"[DEBUG] _run_specialized_analysis: profile={profile_name}, busy={_background_task_running}")
    # If a background task is already running, show a clear message and bail early.
    if _background_task_running:
        print("[DEBUG] Blocked: background task running")
        messagebox.showwarning(
            "Task In Progress",
            "Another operation is currently running.\n\nPlease wait for it to finish, then try again."
        )
        return

    try:
        text = document_text.get(1.0, tk.END).strip()
        prepared_text = prepare_document(text) if prepare_document else text
        print(f"[DEBUG] text={len(text)} chars, prepared={len(prepared_text)} chars")
        if not prepared_text:
            messagebox.showerror("No Documents", missing_message)
            return

        profile = get_analysis_profile(profile_name)
        final_question = profile["question"]
        if prepend_context:
            final_question = prepend_context.strip() + "\n\n" + final_question
        question_entry.delete(1.0, tk.END)
        question_entry.insert(tk.END, final_question)

        # Show immediate feedback in the response panel so user knows analysis started
        gpt_response.config(state=tk.NORMAL)
        gpt_response.delete(1.0, tk.END)
        gpt_response.insert(
            tk.END,
            f"⏳ {profile['label']} is running...\n\n"
            f"Sending {len(prepared_text):,} characters to GPT. This may take 1–3 minutes "
            f"for large documents.\n\nPlease wait — the response will appear here automatically."
        )
        gpt_response.config(state=tk.DISABLED)
        status_bar.config(text=f"⏳ {progress_prefix}", fg="#e65100")
        root.update_idletasks()
    except Exception as exc:
        messagebox.showerror("Analysis Error", f"Failed to prepare analysis:\n\n{exc}")
        return

    def worker(progress):
        answer, metadata = run_analysis(
            profile_name,
            prepared_text,
            request_gpt_content,
            progress_callback=progress,
            direct_limit=direct_limit,
            chunk_limit=chunk_limit,
            collapse_limit=collapse_limit,
        )
        return answer, metadata

    def on_success(result):
        answer, metadata = result
        _display_analysis_answer(final_question, answer, metadata, profile_name)
        log_interaction(
            question=final_question,
            answer=answer,
            source_files=get_loaded_source_names(),
            model_name=MODEL_NAME,
            analysis_type=profile_name,
            cache_hits=metadata.get("cached_steps", 0),
        )
        # Auto-save analysis result as a timestamped .docx so the user always
        # has a copy without needing to click Export manually.
        try:
            auto_filename = build_export_filename(f"analysis_{profile_name}", ".docx")
            auto_export_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Export", "Analysis")
            os.makedirs(auto_export_dir, exist_ok=True)
            auto_path = os.path.join(auto_export_dir, auto_filename)
            save_response_to_file(auto_path, answer, question=final_question, model_name=MODEL_NAME)
            status_bar.config(
                text=f"{success_message}  •  Auto-saved → {auto_filename}",
                fg="#2e7d32",
            )
        except Exception:
            status_bar.config(text=success_message, fg="#2e7d32")

    def _on_analysis_progress(message):
        resp = globals().get("gpt_response")
        if resp is not None:
            try:
                resp.config(state=tk.NORMAL)
                resp.delete(1.0, tk.END)
                resp.insert(tk.END,
                    f"⏳ {message}\n\n"
                    f"Processing document in chunks — please wait.\n"
                    f"Do NOT close the application.\n\n"
                    f"The full analysis will appear here automatically when complete."
                )
                resp.config(state=tk.DISABLED)
            except Exception:
                pass

    run_desktop_background_task(progress_prefix, worker, on_success, error_title="Analysis Error", on_progress=_on_analysis_progress)


SYSTEM_PROMPT = """You are an expert medical device assistant specializing in Medtronic products including Endoscopy, Energy Devices, Robotics (Hugo), Cardiac & Vascular Group (CVG), and Neuro Modulation.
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

def send_to_gpt():
    text = document_text.get(1.0, tk.END).strip()
    question = question_entry.get(1.0, tk.END).strip()
    if not question:
        messagebox.showerror("Error", "Please enter a question!")
        return

    set_current_response_analysis_type(None)

    def worker(progress):
        working_text = text
        info = {"retrieval_hits": 0, "chunking_meta": None}

        if loaded_corpus_id and question and len(working_text) > RETRIEVAL_TRIGGER_CHARS:
            progress("Searching indexed knowledge base for relevant document sections...")
            retrieved_text, retrieval_hits, retrieval_sources = retrieve_context(
                loaded_corpus_id,
                question,
                top_k=RETRIEVAL_TOP_K,
                char_budget=RETRIEVAL_CHAR_BUDGET,
            )
            if retrieval_hits:
                working_text = retrieved_text
                info["retrieval_hits"] = retrieval_hits
                info["retrieval_sources"] = retrieval_sources

        original_len = len(working_text)
        if working_text and len(working_text) > MAX_CONTEXT_CHARS:
            try:
                working_text, chunking_meta = condense_large_document(
                    working_text,
                    question,
                    request_gpt_content,
                    MAX_CONTEXT_CHARS,
                    batch_chars=CHUNK_SUMMARY_BATCH_CHARS,
                    target_chars=CHUNK_SUMMARY_TARGET_CHARS,
                    progress_callback=progress,
                )
                info["chunking_meta"] = chunking_meta
            except Exception:
                # Fallback: hard-truncate to CHUNK_SUMMARY_TARGET_CHARS (not MAX_CONTEXT_CHARS)
                # to keep the final API request body well under the gateway's payload limit.
                safe_limit = CHUNK_SUMMARY_TARGET_CHARS  # ~180K chars
                working_text = working_text[:safe_limit]
                last_sep = working_text.rfind("\n" + "=" * 60)
                if last_sep > safe_limit // 2:
                    working_text = working_text[:last_sep]
                progress(f"⚠️ Text truncated: {original_len:,} → {len(working_text):,} chars (gateway payload limit)")

        history_messages = get_recent_conversation_history()
        source_names = get_loaded_source_names()
        comparison_mode = len(source_names) == 2 and is_comparison_request(question)
        system_prompt = build_comparison_system_prompt(source_names) if comparison_mode else SYSTEM_PROMPT
        comparison_user_text = build_comparison_user_text(
            question,
            source_names,
            text_context=working_text if comparison_mode and not folder_images and not loaded_image_base64 else None,
        )

        comparison_visual_entries = []
        if comparison_mode:
            comparison_visual_entries.extend(folder_images)
            comparison_visual_entries.extend(pdf_visual_entries)
            if loaded_image_base64:
                comparison_visual_entries.append({
                    "name": source_names[0] if len(source_names) == 1 else "Loaded image",
                    "base64": loaded_image_base64,
                    "mime": loaded_image_mime or "image/jpeg",
                })

        if folder_images or (comparison_mode and pdf_visual_entries):
            user_content = []
            if comparison_mode:
                user_content.append({"type": "text", "text": build_comparison_user_text(question, source_names, text_context=working_text if working_text else None)})
            elif working_text:
                user_content.append({"type": "text", "text": f"Documents context:\n{working_text}\n\nQuestion: {question}"})
            else:
                user_content.append({"type": "text", "text": question})
            for img_info in comparison_visual_entries if comparison_mode else folder_images:
                user_content.append({"type": "image_url", "image_url": {"url": f"data:{img_info['mime']};base64,{img_info['base64']}"}})
            messages = [
                {"role": "system", "content": system_prompt},
                *history_messages,
                {"role": "user", "content": user_content},
            ]
        elif loaded_image_base64:
            messages = [
                {"role": "system", "content": system_prompt},
                *history_messages,
                {"role": "user", "content": [
                    {"type": "text", "text": comparison_user_text if comparison_mode else question},
                    {"type": "image_url", "image_url": {"url": f"data:{loaded_image_mime};base64,{loaded_image_base64}"}},
                ]},
            ]
        elif working_text:
            messages = [
                {"role": "system", "content": system_prompt + "\n\n--- DOCUMENT START ---\n" + working_text + "\n--- DOCUMENT END ---"},
                *history_messages,
                {"role": "user", "content": comparison_user_text if comparison_mode else question},
            ]
        else:
            messages = [
                {"role": "system", "content": GENERAL_PROMPT},
                *history_messages,
                {"role": "user", "content": question},
            ]

        info["answer"] = request_gpt_content(messages)
        return info

    def on_success(result):
        answer = result["answer"]
        retrieval_sources = result.get("retrieval_sources", [])
        retrieval_hits = result.get("retrieval_hits", 0)
        if retrieval_sources:
            source_list = ", ".join(retrieval_sources)
            answer = answer.rstrip() + f"\n\n---\n\U0001f4ce Sources Used: {source_list}"
        gpt_response.config(state=tk.NORMAL)
        gpt_response.delete(1.0, tk.END)
        gpt_response.insert(tk.END, answer)
        gpt_response.config(state=tk.DISABLED)
        append_conversation_turn(question, answer)
        log_interaction(
            question=question,
            answer=answer,
            source_files=retrieval_sources or get_loaded_source_names(),
            model_name=MODEL_NAME,
            analysis_type="",
            retrieval_hits=retrieval_hits,
        )

        chunking_meta = result.get("chunking_meta") or {}
        if chunking_meta.get("used_chunking"):
            cache_note = ""
            if chunking_meta.get("cache_hits"):
                cache_note = f" | reused {chunking_meta['cache_hits']} cached file summaries"
            retrieval_note = f" | retrieved {retrieval_hits} indexed chunks" if retrieval_hits else ""
            status_bar.config(
                text=(
                    f"✅ Answer ready: condensed {chunking_meta['original_chars']:,} → {chunking_meta['final_chars']:,} chars"
                    f"{retrieval_note}{cache_note}"
                ),
                fg="#2e7d32",
            )
        elif retrieval_hits:
            status_bar.config(text=f"✅ Answer ready using {retrieval_hits} indexed knowledge chunks", fg="#2e7d32")
        else:
            status_bar.config(text="✅ Answer ready", fg="#2e7d32")

    run_desktop_background_task("Sending question to GPT...", worker, on_success, error_title="Connection Error")


def run_vv_analysis():
    """Run V&V Traceability Analysis on loaded documents."""
    _run_specialized_analysis(
        "vv",
        "Please load documents first!\n\n"
        "Scan a folder or SharePoint site containing:\n"
        "  • Design Document\n"
        "  • Requirements Document\n"
        "  • V&V Protocol",
        "🔍 Running V&V Traceability Analysis...",
        "✅ V&V Traceability Analysis complete",
        "❌ V&V Analysis failed",
    )


def run_fo_analysis():
    """Run Field Observation / Customer Complaint Analysis on loaded documents."""
    _run_specialized_analysis(
        "fo",
        "Please load documents first!\n\n"
        "Scan a folder or SharePoint site containing:\n"
        "  • Field Observation reports\n"
        "  • Customer Complaints\n"
        "  • Service Reports\n"
        "  • NCRs or CAPAs",
        "🔍 Analyzing Field Observations...",
        "✅ Field Observation Analysis complete",
        "❌ FO Analysis failed",
    )


def run_log_analysis():
    """Run log categorization analysis on loaded text-heavy documents."""
    _run_specialized_analysis(
        "logs",
        "Please load documents or logs first!\n\n"
        "Scan a folder, SharePoint site, or load files containing:\n"
        "  • Marketing logs\n"
        "  • Sales notes\n"
        "  • Field observations\n"
        "  • Support or complaint narratives",
        "🔍 Categorizing large log data...",
        "✅ Log categorization analysis complete",
        "❌ Log categorization analysis failed",
    )


def run_structured_log_analysis():
    """Run structured log analysis with rule-based preprocessing."""
    _run_specialized_analysis(
        "structured_logs",
        "Please load logs or records first!\n\n"
        "Load or scan files containing:\n"
        "  - Device or application logs\n"
        "  - Support traces\n"
        "  - Complaint narratives with timestamps\n"
        "  - Transport or protocol event records",
        "🔍 Running structured log analysis...",
        "✅ Structured log analysis complete",
        "❌ Structured log analysis failed",
        prepare_document=prepare_structured_log_corpus,
    )


def run_build_warnings_analysis():
    """Show a dialog to choose between local pre-built reports or GPT live analysis."""
    import subprocess
    import sys

    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

    SCRIPTS = {
        "Manoscan MVS": {
            "script": os.path.join(BASE_DIR, "manoscan_warning_report.py"),
            "output": os.path.join(BASE_DIR, "Manoscan_Build_Warning_Analysis.docx"),
            "desc":   "Manoscan MVS build — 822 warnings (BCC32, RAD Studio 23.0)\nGenerates: Manoscan_Build_Warning_Analysis.docx",
        },
        "Manoview MVSAP": {
            "script": os.path.join(BASE_DIR, "mvsap_warning_report.py"),
            "output": os.path.join(BASE_DIR, "Manoview_MVSAP_Build_Warning_Analysis.docx"),
            "desc":   "Manoview MVSAP build — 35 warnings (BCC32, RAD Studio 23.0)\nGenerates: Manoview_MVSAP_Build_Warning_Analysis.docx",
        },
    }

    # ── build the choice dialog ───────────────────────────────────────────
    dlg = tk.Toplevel(root)
    dlg.title("🔨 Build Warnings — Choose Report")
    dlg.resizable(False, False)
    dlg.grab_set()
    dlg.configure(bg="#1e1e2e")

    # centre over main window
    root.update_idletasks()
    x = root.winfo_x() + (root.winfo_width() - 520) // 2
    y = root.winfo_y() + (root.winfo_height() - 340) // 2
    dlg.geometry(f"520x340+{x}+{y}")

    tk.Label(dlg, text="🔨 Build Warning Report", font=("Segoe UI", 13, "bold"),
             bg="#1e1e2e", fg="#f9a825").pack(pady=(18, 4))
    tk.Label(dlg,
             text="Select a pre-built local report (instant, complete Word doc)\nor run a live GPT analysis on a loaded log file.",
             font=("Segoe UI", 9), bg="#1e1e2e", fg="#cdd6f4", justify=tk.CENTER).pack(pady=(0, 14))

    separator = tk.Frame(dlg, bg="#45475a", height=1)
    separator.pack(fill=tk.X, padx=20, pady=(0, 12))

    tk.Label(dlg, text="⚡  Instant Local Reports  (Python script — no GPT, 100% complete)",
             font=("Segoe UI", 9, "bold"), bg="#1e1e2e", fg="#a6e3a1").pack(anchor="w", padx=24)

    def _run_script(key):
        info = SCRIPTS[key]
        script_path = info["script"]
        output_path = info["output"]
        if not os.path.exists(script_path):
            messagebox.showerror("Script Not Found",
                                 f"Script not found:\n{script_path}\n\nPlease ensure the file exists in the project folder.")
            return
        dlg.destroy()

        def _worker(progress=None):
            result = subprocess.run(
                [sys.executable, script_path],
                capture_output=True, text=True
            )
            return result

        def _on_success(result):
            if result.returncode != 0:
                messagebox.showerror("Script Error",
                                     f"Script failed:\n\n{result.stderr[:600]}")
                return
            msg = f"✅ Report generated successfully!\n\nSaved to:\n{output_path}"
            if messagebox.askyesno("Report Ready", msg + "\n\nOpen the Word document now?"):
                os.startfile(output_path)

        run_desktop_background_task(
            f"⏳ Generating {key} build warning report...",
            _worker,
            _on_success,
            error_title="Report Generation Error",
        )

    for key, info in SCRIPTS.items():
        btn = tk.Button(
            dlg, text=f"  📄  {key}",
            font=("Segoe UI", 10, "bold"),
            bg="#313244", fg="#cdd6f4",
            activebackground="#45475a", activeforeground="#cdd6f4",
            relief=tk.FLAT, cursor="hand2", anchor="w", padx=16, pady=6,
            command=lambda k=key: _run_script(k),
        )
        btn.pack(fill=tk.X, padx=24, pady=3)
        tk.Label(dlg, text=f"     {info['desc']}",
                 font=("Segoe UI", 8), bg="#1e1e2e", fg="#6c7086",
                 justify=tk.LEFT, anchor="w").pack(fill=tk.X, padx=24, pady=(0, 4))

    sep2 = tk.Frame(dlg, bg="#45475a", height=1)
    sep2.pack(fill=tk.X, padx=20, pady=(6, 10))

    tk.Label(dlg, text="🤖  GPT Live Analysis  (requires loaded build log file)",
             font=("Segoe UI", 9, "bold"), bg="#1e1e2e", fg="#89b4fa").pack(anchor="w", padx=24)

    def _run_gpt():
        dlg.destroy()
        _run_specialized_analysis(
            "build_warnings",
            "Please load a build log first!\n\n"
            "Scan a folder or select a file containing a compiler build log, e.g.:\n"
            "  • Manoview_Build_Logs.txt  (RAD Studio / bcc32 — W8xxx)\n"
            "  • Any MSVC .log or output.txt  (C4xxx)\n"
            "  • GCC / Clang build output  (Wxxxx / -Wflag)",
            "🔍 Analysing build warnings...",
            "✅ Build warning analysis complete",
            "❌ Build warning analysis failed",
        )

    btn_gpt = tk.Button(
        dlg, text="  🔍  Analyze Loaded Log via GPT",
        font=("Segoe UI", 10),
        bg="#313244", fg="#cdd6f4",
        activebackground="#45475a", activeforeground="#cdd6f4",
        relief=tk.FLAT, cursor="hand2", anchor="w", padx=16, pady=6,
        command=_run_gpt,
    )
    btn_gpt.pack(fill=tk.X, padx=24, pady=3)

    tk.Button(dlg, text="Cancel", font=("Segoe UI", 9),
              bg="#45475a", fg="#cdd6f4", activebackground="#585b70",
              relief=tk.FLAT, cursor="hand2", padx=12, pady=4,
              command=dlg.destroy).pack(pady=(10, 0))


def run_polarion_test_draft_assistance():
    """Context-aware Polarion analysis based on dominant work item type.

    SW/System/Product Requirements  → generate ALL possible test cases per requirement
    SW Test Cases + SW Requirements → full bi-directional traceability + coverage review
    SW Test Cases only              → limited review (warns user, checks internal Req references only)
    Defects                         → root-cause analysis + regression test case proposals
    """
    print(f"[DEBUG] Polarion Draft clicked. _background_task_running={_background_task_running}")

    # Detect work item types from the loaded document text
    text = document_text.get(1.0, tk.END)
    testcase_count = text.count("Type: swTestCase")
    req_count = sum(text.count(f"Type: {t}") for t in ("swRequirement", "productRequirement", "systemRequirement"))
    defect_count = text.count("Type: defect")
    design_spec_count = text.count("Type: designSpec")

    print(f"[DEBUG] Detected: swTestCase={testcase_count}, req={req_count}, defect={defect_count}, designSpec={design_spec_count}")

    traceability_direct_limit = 180_000  # default; overridden below for full traceability profile

    # ── Defects: root-cause + regression ──
    if defect_count > 0 and defect_count >= testcase_count and defect_count >= req_count:
        profile = "polarion_defect_review"
        progress_prefix = "🔍 Analysing defects: root causes, patterns, regression tests..."
        success_msg = "✅ Defect root-cause & regression review complete"
        failure_msg = "❌ Defect review failed"

    # ── SW Test Cases WITH SW Requirements: full traceability ──
    elif testcase_count > 0 and req_count > 0:
        profile = "polarion_testcase_review"
        progress_prefix = f"🔍 Full traceability review — {testcase_count} test cases vs {req_count} requirements..."
        success_msg = "✅ SW Test Case full traceability & coverage review complete"
        failure_msg = "❌ SW Test Case review failed"
        # Use a large direct_limit so all items fit in ONE GPT call (no chunking/sampling)
        traceability_direct_limit = 350_000

    # ── SW Test Cases WITH Design Specs (no SW Requirements yet) ──
    elif testcase_count > 0 and design_spec_count > 0 and req_count == 0:
        profile = "polarion_testcase_review"
        progress_prefix = f"🔍 Traceability review — {testcase_count} test cases vs {design_spec_count} design specs..."
        success_msg = "✅ Design Spec & Test Case traceability review complete"
        failure_msg = "❌ Traceability review failed"
        traceability_direct_limit = 350_000

    # ── SW Test Cases WITHOUT SW Requirements: limited review with warning ──
    elif testcase_count > 0 and req_count == 0:
        answer = messagebox.askyesno(
            "SW Requirements Not Loaded",
            f"⚠️  {testcase_count} SW Test Case(s) are loaded, but NO SW Requirements were loaded.\n\n"
            "Without SW Requirements, GPT cannot verify whether test case mappings are correct — it can\n"
            "only check if the test case text itself mentions a Requirement ID.\n\n"
            "For a FULL traceability review:\n"
            "  1. Cancel this dialog\n"
            "  2. Re-open the Polarion loader\n"
            "  3. Query and load SW Requirements\n"
            "  4. Then click Polarion Draft again — both types will be analysed together\n\n"
            "Continue anyway with the LIMITED review (coverage categories only + internal Req ID references)?",
        )
        if not answer:
            status_bar.config(
                text="Cancelled. Load SW Requirements alongside SW Test Cases for full traceability.",
                fg="#e65100",
            )
            return
        profile = "polarion_testcase_review_partial"
        progress_prefix = "🔍 Limited SW Test Case review (SW Requirements not loaded)..."
        success_msg = "✅ Limited SW Test Case review complete — load SW Reqs for full traceability"
        failure_msg = "❌ SW Test Case review failed"

    # ── Design Specifications (with or without other types) ──
    elif design_spec_count > 0 and testcase_count == 0 and req_count == 0:
        # Design specs only — route to V&V analysis which understands design elements
        messagebox.showinfo(
            "Design Specifications Detected",
            f"✅  {design_spec_count} Design Specification(s) detected.\n\n"
            "This will run a V&V Traceability Analysis on the Design Specifications.\n\n"
            "For the BEST analysis, also load:\n"
            "  • SW Requirements (SRS) — to trace design to requirements\n"
            "  • SW Test Cases — to verify design coverage\n\n"
            "Proceeding with Design Specifications only.\n"
            "Use 'Scan Folder' to load multiple document types together."
        )
        profile = "vv"
        progress_prefix = f"🔍 Analysing {design_spec_count} Design Specification(s) — V&V traceability..."
        success_msg = "✅ Design Specification V&V analysis complete"
        failure_msg = "❌ Design Specification analysis failed"
        traceability_direct_limit = 350_000

    # ── Requirements only (or Design Specs mixed with requirements): generate test cases ──
    else:
        profile = "polarion_draft"
        progress_prefix = "🔍 Generating all possible test cases from requirements..."
        success_msg = "✅ Test case generation from requirements complete"
        failure_msg = "❌ Requirements test case generation failed"

    print(f"[DEBUG] → profile={profile}")

    _run_specialized_analysis(
        profile,
        "Please load Polarion work items first!\n\n"
        "Use the Polarion loader to load SW Requirements, SW Test Cases, or Defects,\n"
        "then click this button for a context-aware GPT analysis.",
        progress_prefix,
        success_msg,
        failure_msg,
        prepare_document=prepare_polarion_test_draft_corpus,
        direct_limit=traceability_direct_limit if profile == "polarion_testcase_review" else 180_000,
    )


def run_mcp_roadmap_assistance():
    """Generate a staged roadmap toward MCP, Figma, and git automation."""
    _run_specialized_analysis(
        "roadmap",
        "No project context is loaded yet.",
        "🔍 Building MCP/Figma/git automation roadmap...",
        "✅ Automation roadmap generated",
        "❌ Automation roadmap generation failed",
        prepare_document=prepare_mcp_roadmap_corpus,
    )


def run_sdlc_ba_test_pipeline():
    """Combined SDLC BA & Test Pipeline: requirements traceability + Tricentis-compatible test outlines."""
    _run_specialized_analysis(
        "sdlc_ba_test",
        "Please load documents first!\n\n"
        "For best results, load:\n"
        "  \u2022 SDLC BA project documents (DOCX, PPTX)\n"
        "  \u2022 Solution options / design docs\n"
        "  \u2022 Polarion work items (use Polarion loader tab)\n"
        "  \u2022 Jira exports or meeting notes (TXT, DOCX)\n"
        "Then click SDLC BA+Test Pipeline.",
        "\U0001f50d Running SDLC BA & Test Pipeline analysis...",
        "\u2705 SDLC BA & Test Pipeline complete",
        "\u274c SDLC BA & Test Pipeline failed",
        prepare_document=prepare_sdlc_ba_test_corpus,
    )


def run_req_decomposition():
    """Decompose a high-level requirement into sub-system requirements, GUI design spec, and full test cases."""
    _run_specialized_analysis(
        "req_decomposition",
        "Please load or paste your high-level requirement first!\n\n"
        "  \u2022 Load a TXT or DOCX file containing the requirement, OR\n"
        "  \u2022 Type the requirement into the chat box and click Send,\n"
        "    then re-click the Decompose button.",
        "\U0001f9e9 Decomposing requirement \u2192 SRS \u2192 GUI design \u2192 test cases...",
        "\u2705 Requirement decomposition complete",
        "\u274c Requirement decomposition failed",
        prepare_document=prepare_req_decomposition_corpus,
    )


def run_api_test_gen():
    """Generate test cases and automation code from a loaded OpenAPI spec."""
    _run_specialized_analysis(
        "api_test_gen",
        "Please load your OpenAPI specification first!\n\n"
        "  \u2022 Load a JSON or YAML OpenAPI spec file, OR\n"
        "  \u2022 Paste the spec text into the chat box\n"
        "  \u2022 Optionally also load existing test files for deduplication",
        "\U0001f9ea Generating test cases and automation code from API spec...",
        "\u2705 API Test Generation complete",
        "\u274c API Test Generation failed",
        prepare_document=prepare_api_test_gen_corpus,
    )


def run_sfmea_review():
    """Run Software FMEA (SFMEA) review — IEC 62304 safety class, SW anomaly, SOUP analysis."""
    _run_specialized_analysis(
        "sfmea_review",
        "Please load your Software FMEA or SW Hazard Analysis document first!\n\n"
        "  \u2022 Load an SFMEA spreadsheet, SW Hazard Analysis, or SRS/SDD\n"
        "  \u2022 SOUP list, SV\u0026V report, or peer review evidence also supported",
        "\U0001f4bb Running Software FMEA (SFMEA) Review...",
        "\u2705 SFMEA Review complete",
        "\u274c SFMEA Review failed",
        prepare_document=prepare_sfmea_review_corpus,
    )


def run_dfmea_review():
    """Run DFMEA / Risk Review analysis on loaded FMEA or risk documents."""
    _run_specialized_analysis(
        "dfmea_review",
        "Please load your DFMEA or risk document first!\n\n"
        "  \u2022 Load a DFMEA Excel/Word/PDF file, OR\n"
        "  \u2022 Load an ISO 14971 Risk Management File",
        "\U0001f9ec Running DFMEA & Risk Review...",
        "\u2705 DFMEA Review complete",
        "\u274c DFMEA Review failed",
        prepare_document=prepare_dfmea_review_corpus,
    )


def run_capa_intelligence():
    """Run CAPA Intelligence Engine on loaded CAPA / NCR records."""
    _run_specialized_analysis(
        "capa_intelligence",
        "Please load your CAPA records first!\n\n"
        "  \u2022 Load CAPA / NCR / deviation records\n"
        "  \u2022 Word, PDF, or exported spreadsheets accepted",
        "\U0001f501 Running CAPA Intelligence analysis...",
        "\u2705 CAPA Intelligence complete",
        "\u274c CAPA Intelligence failed",
        prepare_document=prepare_capa_intelligence_corpus,
    )


def run_complaint_mdr():
    """Run Complaint & MDR Trending analysis on loaded complaint records."""
    _run_specialized_analysis(
        "complaint_mdr",
        "Please load your complaint or MDR records first!\n\n"
        "  \u2022 Load complaint files, MDR reports, or Vigilance reports\n"
        "  \u2022 Word, PDF, or CSV exports accepted",
        "\U0001f4ca Running Complaint & MDR Trending analysis...",
        "\u2705 Complaint & MDR Trending complete",
        "\u274c Complaint & MDR Trending failed",
        prepare_document=prepare_complaint_mdr_corpus,
    )


def _launch_regression_with_prompt():
    """Show a change-description dialog before running Regression Impact Analysis."""

    prompt_win = tk.Toplevel(root)
    prompt_win.title("🔄 Describe the Change")
    prompt_win.resizable(False, False)
    prompt_win.configure(bg="#1e2a1e")
    prompt_win.grab_set()
    root.update_idletasks()
    x = root.winfo_x() + (root.winfo_width() - 540) // 2
    y = root.winfo_y() + (root.winfo_height() - 440) // 2
    prompt_win.geometry(f"540x440+{x}+{y}")

    tk.Label(prompt_win, text="🔄  Regression Impact Analysis",
             font=("Segoe UI", 13, "bold"), bg="#1e2a1e", fg="#a6e3a1").pack(pady=(16, 2))
    tk.Label(prompt_win, text="Describe what is changing so GPT can focus the regression analysis.",
             font=("Segoe UI", 9), bg="#1e2a1e", fg="#cdd6f4").pack(pady=(0, 10))
    tk.Frame(prompt_win, bg="#2d4a2d", height=1).pack(fill=tk.X, padx=20, pady=(0, 10))

    # ── Change type ──
    tk.Label(prompt_win, text="Change Type:", font=("Segoe UI", 9, "bold"),
             bg="#1e2a1e", fg="#a6e3a1", anchor="w").pack(fill=tk.X, padx=24)

    change_type_var = tk.StringVar(value="modify")
    type_frame = tk.Frame(prompt_win, bg="#1e2a1e")
    type_frame.pack(fill=tk.X, padx=24, pady=(4, 10))
    tk.Radiobutton(type_frame, text="✏️  Modifying an existing requirement",
                   variable=change_type_var, value="modify",
                   font=("Segoe UI", 9), bg="#1e2a1e", fg="#cdd6f4",
                   selectcolor="#2d4a2d", activebackground="#1e2a1e",
                   activeforeground="#a6e3a1").pack(anchor="w", pady=2)
    tk.Radiobutton(type_frame, text="➕  Adding a new requirement",
                   variable=change_type_var, value="new",
                   font=("Segoe UI", 9), bg="#1e2a1e", fg="#cdd6f4",
                   selectcolor="#2d4a2d", activebackground="#1e2a1e",
                   activeforeground="#a6e3a1").pack(anchor="w", pady=2)
    tk.Radiobutton(type_frame, text="🗑️  Deleting / removing a requirement",
                   variable=change_type_var, value="delete",
                   font=("Segoe UI", 9), bg="#1e2a1e", fg="#cdd6f4",
                   selectcolor="#2d4a2d", activebackground="#1e2a1e",
                   activeforeground="#a6e3a1").pack(anchor="w", pady=2)

    # ── Change description ──
    tk.Label(prompt_win, text="Describe the specific change  (requirement ID, what changed, new value):",
             font=("Segoe UI", 9, "bold"), bg="#1e2a1e", fg="#a6e3a1", anchor="w").pack(fill=tk.X, padx=24, pady=(0, 4))
    desc_text = tk.Text(prompt_win, font=("Segoe UI", 9), bg="#162616", fg="#d4d4d4",
                        insertbackground="white", relief=tk.FLAT, height=6, wrap=tk.WORD,
                        padx=8, pady=6)
    desc_text.pack(fill=tk.X, padx=24, pady=(0, 4))
    placeholder = "e.g.  MANS-123: The timeout value for inactivity warning is changing from 5 min to 10 min."
    desc_text.insert(tk.END, placeholder)
    desc_text.config(fg="#666666")

    def _on_focus_in(event):
        if desc_text.get("1.0", tk.END).strip() == placeholder:
            desc_text.delete("1.0", tk.END)
            desc_text.config(fg="#d4d4d4")

    def _on_focus_out(event):
        if not desc_text.get("1.0", tk.END).strip():
            desc_text.insert(tk.END, placeholder)
            desc_text.config(fg="#666666")

    desc_text.bind("<FocusIn>", _on_focus_in)
    desc_text.bind("<FocusOut>", _on_focus_out)

    err_label = tk.Label(prompt_win, text="", font=("Segoe UI", 8), bg="#1e2a1e", fg="#f38ba8")
    err_label.pack()

    def _run():
        desc = desc_text.get("1.0", tk.END).strip()
        if not desc or desc == placeholder:
            err_label.config(text="⚠️  Please describe the change before running the analysis.")
            return
        ctype_labels = {"modify": "MODIFYING EXISTING REQUIREMENT", "new": "NEW REQUIREMENT ADDITION", "delete": "REQUIREMENT DELETION"}
        ctype_str = ctype_labels.get(change_type_var.get(), "CHANGE")
        context = (
            f"CHANGE DESCRIPTION PROVIDED BY THE USER:\n"
            f"Change Type: {ctype_str}\n"
            f"Details: {desc}\n\n"
            f"Use the above change as the focal point for the entire regression analysis below."
        )
        prompt_win.destroy()
        _run_specialized_analysis(
            "regression_impact",
            "Please load your DHF files first!\n\n"
            "  1. Click 'Scan Folder' (top toolbar, purple button)\n"
            "  2. Select the folder containing your DHF documents:\n"
            "       • SW Requirements Specification (SRS)\n"
            "       • Design Document (SDD / Architecture)\n"
            "       • Test Protocols / V&V Plans / Test Cases\n"
            "       • SFMEA / DFMEA files\n"
            "       • Source code files (optional)\n"
            "  3. Wait for 'X files loaded' in the status bar\n"
            "  4. Then click Regression Impact Analysis again.",
            f"🔄 [{ctype_str}] Tracing regression impact through DHF layers...",
            "✅ Regression Impact Analysis complete",
            "❌ Regression Impact Analysis failed",
            prepend_context=context,
        )

    btn_frame = tk.Frame(prompt_win, bg="#1e2a1e")
    btn_frame.pack(pady=(4, 14))
    tk.Button(btn_frame, text="  🔄  Run Regression Analysis  ",
              font=("Segoe UI", 10, "bold"), bg="#1b5e20", fg="#ffffff",
              activebackground="#2e7d32", relief=tk.FLAT, cursor="hand2",
              padx=10, pady=6, command=_run).pack(side=tk.LEFT, padx=6)
    tk.Button(btn_frame, text="Cancel", font=("Segoe UI", 9),
              bg="#45475a", fg="#cdd6f4", relief=tk.FLAT, cursor="hand2",
              padx=10, pady=6, command=prompt_win.destroy).pack(side=tk.LEFT, padx=6)


def run_design_change_impact():
    """Show a dialog: Design Change (regulatory) OR Regression Impact Analysis (engineering)."""

    dlg = tk.Toplevel(root)
    dlg.title("⚙️ Change & Regression Analysis")
    dlg.resizable(False, False)
    dlg.grab_set()
    dlg.configure(bg="#1e1e2e")

    root.update_idletasks()
    x = root.winfo_x() + (root.winfo_width() - 560) // 2
    y = root.winfo_y() + (root.winfo_height() - 480) // 2
    dlg.geometry(f"560x480+{x}+{y}")

    tk.Label(dlg, text="⚙️ Change & Regression Analysis",
             font=("Segoe UI", 13, "bold"), bg="#1e1e2e", fg="#f9a825").pack(pady=(18, 4))
    tk.Label(dlg,
             text="Step 1: Click 'Scan Folder' (top toolbar) → select the folder with your DHF files.\nStep 2: Choose the analysis below.",
             font=("Segoe UI", 9), bg="#1e1e2e", fg="#f9a825", justify=tk.CENTER).pack(pady=(0, 12))

    tk.Frame(dlg, bg="#45475a", height=1).pack(fill=tk.X, padx=20, pady=(0, 10))

    # ── Option 1: Regression Impact ────────────────────────────────────────
    frm1 = tk.Frame(dlg, bg="#1e2a1e", bd=1, relief=tk.SOLID)
    frm1.pack(fill=tk.X, padx=20, pady=(0, 10))
    tk.Label(frm1, text="🔄  Regression Impact Analysis",
             font=("Segoe UI", 10, "bold"), bg="#1e2a1e", fg="#a6e3a1", anchor="w").pack(fill=tk.X, padx=12, pady=(10, 2))
    tk.Label(frm1,
             text="When a SW requirement changes:\n"
                  "  • Traces the change through source code, test protocols, SFMEA/DFMEA\n"
                  "  • Identifies which test cases must RE-EXECUTE or UPDATE+RE-EXECUTE\n"
                  "  • Finds indirect regression risks in other requirements\n"
                  "  • Produces minimum regression test scope (MUST/SHOULD/OPTIONAL)\n"
                  "  • Checks all DHF layers: SRS → SDD → Test Protocol → FMEA → Code\n\n"
                  "Load: SRS + Test Protocols + SDD + SFMEA + source code (any combination)",
             font=("Segoe UI", 8), bg="#1e2a1e", fg="#cdd6f4", justify=tk.LEFT, anchor="w").pack(fill=tk.X, padx=12, pady=(0, 6))
    tk.Button(frm1, text="  🔄  Run Regression Impact Analysis",
              font=("Segoe UI", 10, "bold"), bg="#1b5e20", fg="#ffffff",
              activebackground="#2e7d32", activeforeground="#ffffff",
              relief=tk.FLAT, cursor="hand2", padx=10, pady=6, anchor="w",
              command=lambda: [dlg.destroy(), _launch_regression_with_prompt()]
              ).pack(fill=tk.X, padx=12, pady=(0, 10))

    # ── Option 2: Design Change (Regulatory) ──────────────────────────────
    frm2 = tk.Frame(dlg, bg="#1e1e2e", bd=1, relief=tk.SOLID)
    frm2.pack(fill=tk.X, padx=20, pady=(0, 10))
    tk.Label(frm2, text="⚙️  Design Change Impact  (Regulatory)",
             font=("Segoe UI", 10, "bold"), bg="#1e1e2e", fg="#89b4fa", anchor="w").pack(fill=tk.X, padx=12, pady=(10, 2))
    tk.Label(frm2,
             text="Formal EC/ECO-based regulatory analysis:\n"
                  "  • Requirement + DFMEA + Test re-execution plan\n"
                  "  • Regulatory filing assessment (510(k) / EU MDR supplement)\n"
                  "  • DHF update checklist for change control closure\n\n"
                  "Load: EC document + SRS + DFMEA + V&V Protocol",
             font=("Segoe UI", 8), bg="#1e1e2e", fg="#cdd6f4", justify=tk.LEFT, anchor="w").pack(fill=tk.X, padx=12, pady=(0, 6))
    tk.Button(frm2, text="  ⚙️  Run Design Change Impact Analysis",
              font=("Segoe UI", 10), bg="#1565c0", fg="#ffffff",
              activebackground="#0d47a1", activeforeground="#ffffff",
              relief=tk.FLAT, cursor="hand2", padx=10, pady=6, anchor="w",
              command=lambda: [dlg.destroy(), _run_specialized_analysis(
                  "design_change_impact",
                  "Please load your engineering change documents first!\n\n"
                  "  • Load EC/ECO, design change requests, or updated specs\n"
                  "  • Include baseline requirements for impact tracing",
                  "⚙️ Running Design Change Impact Analysis...",
                  "✅ Design Change Impact complete",
                  "❌ Design Change Impact failed",
                  prepare_document=prepare_design_change_corpus,
              )]).pack(fill=tk.X, padx=12, pady=(0, 10))

    tk.Button(dlg, text="Cancel", font=("Segoe UI", 9),
              bg="#45475a", fg="#cdd6f4", activebackground="#585b70",
              relief=tk.FLAT, cursor="hand2", padx=12, pady=4,
              command=dlg.destroy).pack(pady=(4, 14))


def run_test_exec_report():
    """Auto-generate a Test Execution Report from loaded protocol and results."""
    _run_specialized_analysis(
        "test_exec_report",
        "Please load your test protocol and execution results first!\n\n"
        "  \u2022 Load the test protocol (Word/PDF)\n"
        "  \u2022 Also load or paste test execution results / raw data",
        "\U0001f4cb Generating Test Execution Report...",
        "\u2705 Test Execution Report complete",
        "\u274c Test Execution Report failed",
        prepare_document=prepare_test_exec_report_corpus,
    )


def run_risk_mgmt_audit():
    """Run ISO 14971 Risk Management File audit on loaded risk docs."""
    _run_specialized_analysis(
        "risk_mgmt_audit",
        "Please load your Risk Management File first!\n\n"
        "  \u2022 Load Hazard Analysis, FMEA, or Risk Management Report\n"
        "  \u2022 ISO 14971 compliance will be assessed",
        "\u2696\ufe0f Running ISO 14971 Risk Management Audit...",
        "\u2705 Risk Management Audit complete",
        "\u274c Risk Management Audit failed",
        prepare_document=prepare_risk_mgmt_audit_corpus,
    )


def run_drm_analysis():
    """Run DRM (Design Review Meeting) analysis — VOX, Requirements Flow, Pugh Matrix, Robust Design, DFMEA linkage."""
    _run_specialized_analysis(
        "drm",
        "Please load your DRM presentation or document package first!\n\n"
        "  \u2022 Load the DRM PPTX, PDF, or Word file\n"
        "  \u2022 Include supporting documents (VOX data, requirements, DFMEA) for richer analysis\n"
        "  \u2022 Works with single large PPTX or a scanned folder",
        "\U0001f4d0 Running DRM Analysis (VOX \u2192 Req \u2192 Pugh \u2192 Robust Design)...",
        "\u2705 DRM Analysis complete",
        "\u274c DRM Analysis failed",
        direct_limit=0,          # Always use multi-pass chunked path — never direct (avoids gateway overload)
        chunk_limit=15_000,      # Larger chunks = fewer API calls; gateway can handle ~5K tokens input
        collapse_limit=15_000,   # Compress chunk reports before final synthesis
    )


# DISABLED — 510(k)/Tech File Gap Check not required at present. Uncomment to re-enable.
# def run_submission_gap():
#     """Run 510(k) / Technical File gap check on loaded submission documents."""
#     _run_specialized_analysis(
#         "submission_gap",
#         "Please load your submission documents first!\n\n"
#         "  \u2022 Load 510(k) submission package, Technical File, or PMA sections\n"
#         "  \u2022 EU MDR Technical Documentation also supported",
#         "\U0001f4c1 Running Regulatory Submission Gap Check...",
#         "\u2705 Submission Gap Check complete",
#         "\u274c Submission Gap Check failed",
#         prepare_document=prepare_submission_gap_corpus,
#     )


def run_release_notes():
    """Generate Release Notes from loaded change records and commit history."""
    _run_specialized_analysis(
        "release_notes",
        "Please load your change records first!\n\n"
        "  \u2022 Load JIRA export, change control records, or commit log\n"
        "  \u2022 Word, PDF, CSV, or plain text accepted",
        "\U0001f680 Generating Release Notes...",
        "\u2705 Release Notes complete",
        "\u274c Release Notes generation failed",
        prepare_document=prepare_release_notes_corpus,
    )


def run_code_review():
    """Run IEC 62304-aligned code review on loaded source code files."""
    _run_specialized_analysis(
        "code_review",
        "Please load your source code files first!\n\n"
        "  \u2022 Load Python, C/C++, Java, or other source files\n"
        "  \u2022 Text or code files, not compiled binaries",
        "\U0001f4bb Running Code Review / IEC 62304 Check...",
        "\u2705 Code Review complete",
        "\u274c Code Review failed",
        prepare_document=prepare_code_review_corpus,
    )


# DISABLED — OQ/PQ Protocol Generator not required at present. Uncomment to re-enable.
# def run_oq_pq_gen():
#     """Generate OQ/PQ test protocols from loaded URS/SRS requirements."""
#     _run_specialized_analysis(
#         "oq_pq_gen",
#         "Please load your requirements document first!\n\n"
#         "  \u2022 Load URS, SRS, or functional specifications\n"
#         "  \u2022 'Shall' statements will be converted to OQ/PQ test steps",
#         "\U0001f9ea Generating OQ/PQ Protocol...",
#         "\u2705 OQ/PQ Protocol generation complete",
#         "\u274c OQ/PQ Protocol generation failed",
#         prepare_document=prepare_oq_pq_gen_corpus,
#     )


def run_image_verification_analysis():
    """Verify loaded images against extracted expectations using GPT vision support."""
    images = []
    if folder_images:
        images = folder_images
    elif pdf_visual_entries:
        images = pdf_visual_entries
    elif loaded_image_base64:
        images = [{"name": "Loaded image", "base64": loaded_image_base64, "mime": loaded_image_mime or "image/jpeg"}]

    if not images:
        messagebox.showerror(
            "No Images",
            "Please load an image, a PDF, or scan a folder / SharePoint location containing image evidence first.",
        )
        return

    source_names = get_visual_source_names(images, fallback_names=get_loaded_source_names())
    use_drawing_comparison = len(source_names) == 2

    text = document_text.get(1.0, tk.END).strip()
    analysis_question = DRAWING_COMPARISON_QUESTION if use_drawing_comparison else IMAGE_VERIFICATION_QUESTION
    question_entry.delete(1.0, tk.END)
    question_entry.insert(tk.END, analysis_question)

    def worker(_progress):
        if use_drawing_comparison:
            messages = build_drawing_comparison_messages(text, images, source_names=source_names)
        else:
            messages = build_image_verification_messages(text, images)
        return request_gpt_content(messages)

    def on_success(answer):
        _display_analysis_answer(analysis_question, answer, {"chunk_count": 1, "collapse_rounds": 0}, "image_verify")
        status_bar.config(
            text="✅ Drawing comparison analysis complete" if use_drawing_comparison else "✅ Image verification analysis complete",
            fg="#2e7d32",
        )

    run_desktop_background_task(
        "🔍 Comparing loaded drawings..." if use_drawing_comparison else "🔍 Verifying loaded image evidence...",
        worker,
        on_success,
        error_title="Image Verification Error",
    )


# ---- Agile PLM Integration ----

def _agile_get_session(site_url, username, password):
    """Log in to Agile PLM via Selenium (handles form-based CMS login).
    Returns (requests.Session, error_string).
    """
    import time
    try:
        from selenium import webdriver
        from selenium.webdriver.edge.options import Options as EdgeOptions
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC
        from selenium.webdriver.common.keys import Keys
    except ImportError:
        return None, "selenium is not installed. Run: pip install selenium"

    login_url = site_url.rstrip('/') + '/default/login-cms.jsp'
    driver = None
    try:
        options = EdgeOptions()
        options.add_argument("--disable-blink-features=AutomationControlled")
        options.add_argument("--no-first-run")
        options.add_argument("--no-default-browser-check")
        options.add_experimental_option("excludeSwitches", ["enable-automation"])

        driver = webdriver.Edge(options=options)
        driver.get(login_url)

        # Wait for the page to load with a visible input
        try:
            WebDriverWait(driver, 20).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, 'input'))
            )
        except Exception:
            pass

        # --- Fill username ---
        user_field = None
        for user_sel in ['USERNAME', 'username', 'user_name', 'j_username', 'loginName', 'user']:
            try:
                fld = driver.find_element(By.NAME, user_sel)
                fld.clear()
                fld.send_keys(username)
                user_field = fld
                break
            except Exception:
                continue
        if user_field is None:
            # Try by ID
            for uid in ['username', 'user', 'loginName', 'j_username']:
                try:
                    fld = driver.find_element(By.ID, uid)
                    fld.clear()
                    fld.send_keys(username)
                    user_field = fld
                    break
                except Exception:
                    continue

        # --- Fill password ---
        pass_field = None
        for pass_sel in ['PASSWORD', 'password', 'j_password', 'loginPassword', 'pass']:
            try:
                fld = driver.find_element(By.NAME, pass_sel)
                fld.clear()
                fld.send_keys(password)
                pass_field = fld
                break
            except Exception:
                continue
        if pass_field is None:
            for pid in ['password', 'pass', 'j_password', 'loginPassword']:
                try:
                    fld = driver.find_element(By.ID, pid)
                    fld.clear()
                    fld.send_keys(password)
                    pass_field = fld
                    break
                except Exception:
                    continue

        # --- Click submit button (multiple strategies) ---
        clicked = False

        # Strategy 1: common submit button selectors
        submit_selectors = [
            'input[type="submit"]',
            'button[type="submit"]',
            'input[name="login"]',
            'input[id="login"]',
            'button[id="login"]',
            'a[id="login"]',
            '#loginButton',
            '#btnLogin',
            '.login-button',
            'input[value="Login"]',
            'input[value="Log In"]',
            'input[value="Sign In"]',
        ]
        for sel in submit_selectors:
            try:
                btn = driver.find_element(By.CSS_SELECTOR, sel)
                driver.execute_script("arguments[0].click();", btn)
                clicked = True
                break
            except Exception:
                continue

        # Strategy 2: any visible clickable button/input on the page
        if not clicked:
            try:
                btns = driver.find_elements(By.CSS_SELECTOR, 'input[type="button"], button, input[type="image"]')
                for btn in btns:
                    try:
                        if btn.is_displayed() and btn.is_enabled():
                            driver.execute_script("arguments[0].click();", btn)
                            clicked = True
                            break
                    except Exception:
                        continue
            except Exception:
                pass

        # Strategy 3: press Enter in the password field
        if not clicked and pass_field is not None:
            try:
                pass_field.send_keys(Keys.RETURN)
                clicked = True
            except Exception:
                pass

        # Strategy 4: press Enter in the username field
        if not clicked and user_field is not None:
            try:
                user_field.send_keys(Keys.RETURN)
                clicked = True
            except Exception:
                pass

        # Strategy 5: submit the form via JavaScript
        if not clicked:
            try:
                driver.execute_script(
                    "var forms = document.forms; if(forms.length > 0) forms[0].submit();"
                )
                clicked = True
            except Exception:
                pass

        if not clicked:
            driver.quit()
            driver = None
            return None, "Could not find or click the login button on the Agile PLM page."

        # Wait until login redirects away from the exact login page URL (up to 30s)
        login_base = login_url.split('?')[0].rstrip('/')
        try:
            WebDriverWait(driver, 30).until(
                lambda d: d.current_url.split('?')[0].rstrip('/') != login_base
            )
        except Exception:
            pass

        time.sleep(5)  # Let post-login redirects and all cookie-setting fully settle

        # Capture debug info before quitting
        current_url = driver.current_url
        page_title = driver.title

        # If we are still on the login page, credentials were rejected
        if current_url.split('?')[0].rstrip('/') == login_base or 'login-cms' in current_url.lower():
            driver.quit()
            driver = None
            return None, (
                f"Login failed — still on login page after 30 seconds.\n"
                f"Check your Agile username/password.\nURL: {current_url}"
            )

        # Navigate to Agile home to ensure all session cookies are issued for the domain
        try:
            home_url = site_url.rstrip('/') + '/default/'
            if current_url.split('?')[0].rstrip('/') != home_url.rstrip('/'):
                driver.get(home_url)
                time.sleep(3)
        except Exception:
            pass

        cookies = driver.get_cookies()
        driver.quit()
        driver = None

        if not cookies:
            return None, (
                f"No session cookies after successful login redirect.\n"
                f"Redirected to: {current_url}\nPage title: {page_title}"
            )

        session = requests.Session()
        session.verify = False
        session.headers.update({
            'Accept': 'application/json, text/html, */*',
            'User-Agent': 'Mozilla/5.0',
        })
        for c in cookies:
            session.cookies.set(c['name'], c['value'],
                                domain=c.get('domain', ''),
                                path=c.get('path', '/'))
        return session, None

    except Exception as exc:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass
        return None, str(exc)


def _agile_search_documents(session, site_url, doc_number):
    """Search Agile PLM for a document/change order by number.
    Returns list of dicts: [{id, number, name, type, rev, url}, ...], or ([], error).
    """
    import re as _re
    base = site_url.rstrip('/')
    results = []

    # Try Agile PLM REST-like search endpoints (varies by version)
    search_attempts = [
        f"{base}/integration/AgileIntegration.exe?mode=search&objectType=Document&number={doc_number}",
        f"{base}/default/change-management/objects?search={doc_number}",
        f"{base}/default/document-management/objects?search={doc_number}",
    ]
    for url in search_attempts:
        try:
            resp = session.get(url, timeout=20)
            if resp.status_code == 200 and doc_number in resp.text:
                # Parse JSON if returned
                try:
                    data = resp.json()
                    if isinstance(data, list):
                        for item in data[:20]:
                            results.append({
                                'number': item.get('number') or item.get('id', ''),
                                'name': item.get('name') or item.get('title', ''),
                                'type': item.get('type', ''),
                                'rev': item.get('rev') or item.get('revision', ''),
                                'url': item.get('url', url),
                            })
                        if results:
                            return results, None
                except ValueError:
                    pass
                # HTML response — scrape document links
                numbers = _re.findall(
                    r'href=["\']([^"\']*(?:Document|Change|Item|Parts)[^"\']*)["\'][^>]*>\s*'
                    + _re.escape(doc_number), resp.text, _re.IGNORECASE
                )
                for href in numbers[:10]:
                    full_url = href if href.startswith('http') else base + href
                    results.append({'number': doc_number, 'name': '', 'type': '', 'rev': '', 'url': full_url})
                if results:
                    return results, None
        except Exception:
            continue

    # Last resort: navigate the main search page with Selenium
    return results, None if results else "No documents found matching: " + doc_number


def _agile_get_document_detail(session, site_url, doc_url):
    """Fetch a document's detail page and extract attachment download links.
    Returns list of dicts: [{filename, download_url}, ...].
    """
    import re as _re
    base = site_url.rstrip('/')
    attachments = []
    try:
        resp = session.get(doc_url, timeout=30)
        if resp.status_code != 200:
            return attachments

        # Find file download links — Agile PLM embeds them in the page
        # Common patterns: /Agile/default/...download?... or /Agile/attachment/...
        links = _re.findall(
            r'href=["\']([^"\']*(?:download|attachment|getFile|getAttachment)[^"\']*)["\']',
            resp.text, _re.IGNORECASE
        )
        # Also try JSON-embedded links
        json_links = _re.findall(r'"url"\s*:\s*"([^"]*(?:attachment|download)[^"]*)"', resp.text)
        all_links = links + json_links

        seen = set()
        for link in all_links:
            full_url = link if link.startswith('http') else base + link
            if full_url in seen:
                continue
            seen.add(full_url)
            # Try to extract filename from URL or link text
            fname_m = _re.search(r'[?&](?:fileName|filename|name)=([^&]+)', full_url)
            fname = fname_m.group(1) if fname_m else _re.split(r'[/?&]', full_url)[-1]
            fname = fname.split('=')[-1]  # last segment
            if not fname:
                fname = 'download'
            attachments.append({'filename': fname, 'download_url': full_url})

        # Parse doc metadata (number, title, revision) from the page
        title_m = _re.search(r'<title[^>]*>([^<]+)</title>', resp.text)
        page_title = title_m.group(1).strip() if title_m else ''
        # If metadata is embedded as JSON
        meta_m = _re.search(r'"(?:number|docNumber)"\s*:\s*"([^"]+)"', resp.text)
        if meta_m and not attachments:
            # At least return the page URL as a downloadable HTML
            attachments.append({'filename': meta_m.group(1) + '.html', 'download_url': doc_url})

    except Exception:
        pass
    return attachments


def _agile_download_file(session, download_url, dest_folder, filename):
    """Download a file from Agile PLM to dest_folder/filename."""
    os.makedirs(dest_folder, exist_ok=True)
    dest_path = os.path.join(dest_folder, filename)
    try:
        resp = session.get(download_url, stream=True, timeout=60)
        if resp.status_code == 200:
            with open(dest_path, 'wb') as f:
                for chunk in resp.iter_content(chunk_size=8192):
                    if chunk:
                        f.write(chunk)
            return dest_path, None
        return None, f"HTTP {resp.status_code}"
    except Exception as exc:
        return None, str(exc)


def _agile_login_and_search(site_url, username, password, doc_number, download_dir=None):
    """Fully automated Agile PLM flow using Playwright (recorded selectors).

    Steps automated:
      1. Open login page, fill username + password, click Login
      2. In the popup window: fill #QUICKSEARCH_STRING with doc_number, press Enter
      3. Click Attachments tab
      4. Select first file row
      5. Click GET and capture the download

    Returns (None, result_list, error_string).
    result_list items include 'downloaded_paths' with local file paths.
    """
    import time

    try:
        from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
    except ImportError:
        return None, [], (
            "playwright is not installed.\n"
            "Run:  pip install playwright && playwright install chromium"
        )

    if download_dir is None:
        download_dir = AGILE_DOWNLOAD_DIR
    os.makedirs(download_dir, exist_ok=True)
    _dl_watch = download_dir

    downloaded_paths = []
    _zip_path = None
    error_msg = None
    login_url = site_url.rstrip('/') + '/default/login-cms.jsp'

    try:
        with sync_playwright() as pw:
            browser = pw.chromium.launch(headless=False,
                                         args=['--disable-blink-features=AutomationControlled'])
            context = browser.new_context(accept_downloads=True)
            page = context.new_page()

            # ── 1. Login ──
            # Recorded: password field Enter triggers popup (not a button click)
            page.goto(login_url)
            page.get_by_role("textbox", name="Username:").fill(username)
            page.get_by_role("textbox", name="Username:").press("Tab")
            page.get_by_role("textbox", name="Password:").fill(password)

            # Login opens a popup window via Enter on the password field
            with page.expect_popup() as popup_info:
                page.get_by_role("textbox", name="Password:").press("Enter")
            page1 = popup_info.value
            page1.wait_for_load_state('domcontentloaded', timeout=30000)

            # ── 2. Search ──
            # Recorded: click search box, fill, click "Execute a Quick Search" link
            page1.locator("#QUICKSEARCH_STRING").click()
            page1.locator("#QUICKSEARCH_STRING").fill(doc_number)
            page1.get_by_role("link", name="Execute a Quick Search").click()
            page1.wait_for_load_state('domcontentloaded', timeout=30000)

            # ── 3. Attachments tab ──
            # Recorded: get_by_role("link", name="Attachments")
            page1.get_by_role("link", name="Attachments").click()
            # Let Playwright auto-wait for the first <u> row to appear (GWT async render)
            page1.wait_for_selector("u", timeout=30000)
            page1.wait_for_timeout(1000)

            # Count <u> elements = attachment rows rendered by GWT
            _u_count = page1.locator("u").count()
            _num_rows = max(_u_count, 1)
            print(f"[Agile] Attachments tab ready: {_u_count} row(s) found")

            # ── 4 & 5. For each attachment row: click → GET (retry up to 5x) ──
            for _row_idx in range(_num_rows):
                _row_downloaded = False
                try:
                    # Select the row — Playwright auto-waits for visible/stable
                    _u_loc = page1.locator("u")
                    _row_el = _u_loc.nth(_row_idx) if _u_loc.count() > _row_idx else _u_loc.first
                    _row_el.click()
                    page1.wait_for_timeout(1000)
                    print(f"[Agile] Row {_row_idx + 1} clicked, attempting GET...")

                    # GET retry loop — retry if popup/download doesn't open
                    for _get_try in range(5):
                        try:
                            print(f"[Agile] GET attempt {_get_try + 1} for row {_row_idx + 1}...")
                            with page1.expect_download(timeout=60000) as dl_info:
                                with page1.expect_popup(timeout=15000) as _ppop_info:
                                    page1.get_by_role("link", name="Get").click()
                                _ppop = _ppop_info.value
                            _dl = dl_info.value

                            # Navigate popup to attachment servlet (as recorded), then close
                            try:
                                _ppop.goto(
                                    "https://agiledocs.covidien.com/Filemgr/AttachmentServlet",
                                    wait_until='domcontentloaded', timeout=15000
                                )
                            except Exception:
                                pass
                            try:
                                _ppop.close()
                            except Exception:
                                pass

                            _suggested = _dl.suggested_filename or f"agile_{doc_number}_{_row_idx + 1}"
                            _dest_path = os.path.join(download_dir, _suggested)
                            _dl.save_as(_dest_path)
                            if os.path.isfile(_dest_path):
                                downloaded_paths.append(_dest_path)
                                print(f"[Agile] Downloaded: {_suggested}")
                                _row_downloaded = True
                                break   # success — move to next row

                        except Exception as _get_err:
                            print(f"[Agile] GET attempt {_get_try + 1} failed: {_get_err}")
                            # Re-click the row before retrying GET
                            try:
                                _row_el.click()
                                page1.wait_for_timeout(2000)
                            except Exception:
                                pass

                    if not _row_downloaded:
                        print(f"[Agile] Row {_row_idx + 1}: gave up after 5 GET attempts")

                except Exception as _row_err:
                    print(f"[Agile] Row {_row_idx + 1} outer error: {_row_err}")
                    continue

            # Package all downloads into a ZIP when multiple files were retrieved
            if len(downloaded_paths) > 1:
                import zipfile as _zf
                _zip_name = f"{doc_number}_attachments.zip"
                _zip_path = os.path.join(download_dir, _zip_name)
                with _zf.ZipFile(_zip_path, 'w', _zf.ZIP_DEFLATED) as _z:
                    for _fp in downloaded_paths:
                        _z.write(_fp, os.path.basename(_fp))

            page1.close()
            page.close()
            context.close()
            browser.close()

    except Exception as exc:
        error_msg = str(exc)

    results = [{'number': doc_number, 'name': '', 'downloaded_paths': downloaded_paths, 'zip_path': _zip_path, 'url': ''}]
    return None, results, error_msg


# ─────────────────────────────────────────────────────────────────────────────
# KEYWORD SEARCH DIALOG
# ─────────────────────────────────────────────────────────────────────────────

def keyword_search_dialog():
    """
    Open a dialog that lets the user:
      1. Pick a folder to scan (all .docx / .pdf files in it, recursively)
      2. Enter keywords (one per line) OR load them from a keywords.txt file
      3. Run the keyword search in a background thread with a live progress log
      4. Auto-open the generated Excel workbook when done
    """
    ks_win = tk.Toplevel(root)
    ks_win.title("🔍 Keyword Search — Document Cross-Reference")
    ks_win.geometry("680x560")
    ks_win.configure(bg=BG_COLOR)
    ks_win.transient(root)
    ks_win.grab_set()
    ks_win.attributes("-topmost", True)

    # ── Header ────────────────────────────────────────────────────────────────
    tk.Label(
        ks_win,
        text="🔍 Keyword Search — Document Cross-Reference",
        font=("Segoe UI", 12, "bold"), bg=BG_COLOR, fg=HEADER_BG,
    ).pack(pady=(12, 4))

    instr_frame = tk.Frame(ks_win, bg="#e3f2fd", bd=1, relief=tk.SOLID)
    instr_frame.pack(fill=tk.X, padx=20, pady=(0, 10))
    tk.Label(
        instr_frame,
        text=(
            "Searches every .docx and .pdf file in the selected folder for your keywords.\n"
            "Reports: document name, page number(s), hit count, and context snippet.\n"
            "Output: Excel workbook (3 views — Detailed, Matrix, Summary). No GPT / no API cost."
        ),
        font=("Segoe UI", 9), bg="#e3f2fd", fg="#1565c0",
        justify=tk.LEFT, wraplength=620,
    ).pack(padx=8, pady=6)

    # ── Folder picker ─────────────────────────────────────────────────────────
    folder_frame = tk.Frame(ks_win, bg=BG_COLOR)
    folder_frame.pack(fill=tk.X, padx=20, pady=(0, 6))
    tk.Label(folder_frame, text="Documents Folder:", font=("Segoe UI", 9, "bold"),
             bg=BG_COLOR, anchor=tk.W).pack(side=tk.LEFT)

    folder_var = tk.StringVar(value="")
    folder_entry = tk.Entry(folder_frame, textvariable=folder_var,
                            font=("Segoe UI", 9), width=52)
    folder_entry.pack(side=tk.LEFT, padx=(6, 4))

    def _pick_folder():
        chosen = filedialog.askdirectory(title="Select folder containing your documents",
                                         parent=ks_win)
        if chosen:
            folder_var.set(chosen)

    tk.Button(folder_frame, text="Browse…", font=("Segoe UI", 9),
              command=_pick_folder, cursor="hand2",
              bg="#1565c0", fg="white", relief=tk.FLAT, padx=6).pack(side=tk.LEFT)

    # ── Keywords entry ────────────────────────────────────────────────────────
    kw_top = tk.Frame(ks_win, bg=BG_COLOR)
    kw_top.pack(fill=tk.X, padx=20)

    tk.Label(kw_top, text="Keywords (one per line):",
             font=("Segoe UI", 9, "bold"), bg=BG_COLOR, anchor=tk.W).pack(side=tk.LEFT)

    def _load_kw_file():
        path = filedialog.askopenfilename(
            title="Select keywords .txt file", parent=ks_win,
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")],
        )
        if not path:
            return
        try:
            # Reuse loader from run_keyword_search module
            import importlib.util, sys as _sys
            spec = importlib.util.spec_from_file_location(
                "run_keyword_search",
                os.path.join(os.path.dirname(os.path.abspath(__file__)), "run_keyword_search.py"),
            )
            mod = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(mod)
            kws = mod.load_keywords_file(path)
            kw_text.delete("1.0", tk.END)
            kw_text.insert("1.0", "\n".join(kws))
        except Exception as exc:
            messagebox.showerror("Load Keywords", str(exc), parent=ks_win)

    tk.Button(kw_top, text="Load from .txt file…", font=("Segoe UI", 9),
              command=_load_kw_file, cursor="hand2",
              bg="#00695c", fg="white", relief=tk.FLAT, padx=6).pack(side=tk.RIGHT)

    kw_text = tk.Text(ks_win, height=7, font=("Segoe UI", 10),
                      bg="#1e2530", fg="#e0e8f0", insertbackground="white",
                      relief=tk.FLAT, padx=6, pady=4)
    kw_text.pack(fill=tk.X, padx=20, pady=(2, 0))
    kw_text.insert("1.0", "8886867701\n8886867801\nVPG36FE\nVPG36SE\nRE12345")

    # ── Options row ───────────────────────────────────────────────────────────
    opt_frame = tk.Frame(ks_win, bg=BG_COLOR)
    opt_frame.pack(fill=tk.X, padx=20, pady=(6, 0))

    case_var = tk.BooleanVar(value=False)
    tk.Checkbutton(opt_frame, text="Case-sensitive", variable=case_var,
                   font=("Segoe UI", 9), bg=BG_COLOR, fg="#cccccc",
                   selectcolor=BG_COLOR, activebackground=BG_COLOR,
                   activeforeground="white").pack(side=tk.LEFT)

    tk.Label(opt_frame, text="  Context chars:", font=("Segoe UI", 9),
             bg=BG_COLOR, fg="#cccccc").pack(side=tk.LEFT, padx=(12, 2))
    ctx_var = tk.StringVar(value="90")
    tk.Entry(opt_frame, textvariable=ctx_var, width=5,
             font=("Segoe UI", 9)).pack(side=tk.LEFT)
    tk.Label(opt_frame, text="(text shown around each match)",
             font=("Segoe UI", 8), bg=BG_COLOR, fg="#888888").pack(side=tk.LEFT, padx=(4, 0))

    pdf_only_var = tk.BooleanVar(value=False)
    tk.Checkbutton(opt_frame, text="PDF only (skip .docx)", variable=pdf_only_var,
                   font=("Segoe UI", 9), bg=BG_COLOR, fg="#cccccc",
                   selectcolor=BG_COLOR, activebackground=BG_COLOR,
                   activeforeground="white").pack(side=tk.LEFT, padx=(16, 0))

    # ── Progress log ─────────────────────────────────────────────────────────
    prog_frame = tk.Frame(ks_win, bg=BG_COLOR)
    prog_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=(8, 0))

    prog_text = tk.Text(prog_frame, height=6, font=("Consolas", 9),
                        bg="#0d1117", fg="#8bc34a", state=tk.DISABLED,
                        relief=tk.FLAT, padx=6, pady=4)
    prog_text.pack(fill=tk.BOTH, expand=True)

    def _log(msg: str):
        prog_text.config(state=tk.NORMAL)
        prog_text.insert(tk.END, msg + "\n")
        prog_text.see(tk.END)
        prog_text.config(state=tk.DISABLED)

    # ── Action buttons ────────────────────────────────────────────────────────
    btn_row = tk.Frame(ks_win, bg=BG_COLOR)
    btn_row.pack(fill=tk.X, padx=20, pady=(6, 12))

    run_btn  = tk.Button(btn_row, text="▶  Run Keyword Search",
                         font=("Segoe UI", 10, "bold"), bg="#2e7d32", fg="white",
                         relief=tk.FLAT, cursor="hand2", padx=10, pady=5)
    run_btn.pack(side=tk.LEFT)

    close_btn = tk.Button(btn_row, text="Close", font=("Segoe UI", 9),
                          command=ks_win.destroy, bg="#455a64", fg="white",
                          relief=tk.FLAT, cursor="hand2", padx=10, pady=5)
    close_btn.pack(side=tk.RIGHT)

    result_path_var: list = [None]   # mutable container for the output path

    def _do_open_result():
        p = result_path_var[0]
        if p and os.path.isfile(p):
            os.startfile(p)

    open_btn = tk.Button(btn_row, text="📂 Open Excel Result",
                         font=("Segoe UI", 9), command=_do_open_result,
                         bg="#1565c0", fg="white", relief=tk.FLAT,
                         cursor="hand2", padx=10, pady=5, state=tk.DISABLED)
    open_btn.pack(side=tk.LEFT, padx=(8, 0))

    def _run_search():
        scan_dir = folder_var.get().strip()
        if not scan_dir or not os.path.isdir(scan_dir):
            messagebox.showerror("Missing Folder",
                                 "Please select a valid folder to scan.", parent=ks_win)
            return

        raw_kws = kw_text.get("1.0", tk.END).strip()
        keywords = [
            k.strip() for k in raw_kws.splitlines()
            if k.strip() and not k.strip().startswith("#")
        ]
        if not keywords:
            messagebox.showerror("No Keywords",
                                 "Please enter at least one keyword.", parent=ks_win)
            return

        try:
            context_chars = int(ctx_var.get().strip())
        except ValueError:
            context_chars = 90

        case_sensitive = case_var.get()

        # Disable run button, clear log
        run_btn.config(state=tk.DISABLED, text="⏳ Running…")
        prog_text.config(state=tk.NORMAL)
        prog_text.delete("1.0", tk.END)
        prog_text.config(state=tk.DISABLED)
        result_path_var[0] = None
        open_btn.config(state=tk.DISABLED)

        def _background():
            try:
                # ── Dynamically import the standalone script ──────────────────
                import importlib.util
                spec = importlib.util.spec_from_file_location(
                    "run_keyword_search",
                    os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                 "run_keyword_search.py"),
                )
                mod = importlib.util.module_from_spec(spec)
                spec.loader.exec_module(mod)

                # ── Monkey-patch print so output goes to the progress log ──────
                import builtins
                orig_print = builtins.print

                def _gui_print(*args, **kwargs):
                    msg = " ".join(str(a) for a in args)
                    ks_win.after(0, lambda m=msg: _log(m))

                builtins.print = _gui_print

                try:
                    all_results = mod.scan_folder(
                        scan_dir,
                        keywords,
                        case_sensitive=case_sensitive,
                        context_chars=context_chars,
                        keywords_file=None,
                        pdf_only=pdf_only_var.get(),
                    )
                finally:
                    builtins.print = orig_print  # always restore

                # ── Write Excel ──────────────────────────────────────────────
                from datetime import datetime as _dt
                output_path = os.path.join(
                    scan_dir,
                    f"keyword_search_{_dt.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                )
                mod.write_excel(all_results, keywords, output_path, scan_dir)

                # ── Compute summary ──────────────────────────────────────────
                grand_total = sum(
                    sum(h["count"] for h in kd.get(kw, []))
                    for kd in all_results.values() if kd
                    for kw in keywords
                )
                docs_hit = sum(
                    1 for kd in all_results.values()
                    if kd and any(kd.get(kw) for kw in keywords)
                )
                not_found = [
                    kw for kw in keywords
                    if not any(kd and kd.get(kw) for kd in all_results.values())
                ]

                result_path_var[0] = output_path

                # ── Per-keyword counts ───────────────────────────────────────
                kw_totals = {}
                for kw in keywords:
                    hits_total = sum(
                        sum(h["count"] for h in kd.get(kw, []))
                        for kd in all_results.values() if kd
                    )
                    doc_ct = sum(1 for kd in all_results.values() if kd and kd.get(kw))
                    kw_totals[kw] = (hits_total, doc_ct)

                def _on_done():
                    run_btn.config(state=tk.NORMAL, text="▶  Run Keyword Search")
                    open_btn.config(state=tk.NORMAL)
                    _log("")
                    _log("=" * 56)
                    _log(f"  Documents scanned   : {len(all_results)}")
                    _log(f"  Documents with hits : {docs_hit}")
                    _log(f"  Grand total hits    : {grand_total}")
                    _log(f"  Keywords found      : {len(keywords) - len(not_found)}/{len(keywords)}")
                    _log("")
                    _log("  Per-keyword breakdown:")
                    kw_col_w = max((len(k) for k in keywords), default=12) + 2
                    for kw in keywords:
                        h_total, d_ct = kw_totals[kw]
                        if h_total == 0:
                            _log(f"    {kw:<{kw_col_w}}  NOT FOUND")
                        else:
                            _log(f"    {kw:<{kw_col_w}}  {h_total} hit(s) in {d_ct} doc(s)")
                    if not_found:
                        _log("")
                        _log(f"  NOT FOUND anywhere  : {', '.join(not_found)}")
                    _log("")
                    _log(f"  Output saved to     : {output_path}")
                    _log("=" * 56)
                    _log("✅ Done!  Click '📂 Open Excel Result' to view.")
                    status_bar.config(
                        text=f"Keyword Search complete — {grand_total} hits in {docs_hit} doc(s) | {output_path}",
                        fg="#2e7d32",
                    )
                    # Auto-open the Excel file
                    if os.path.isfile(output_path):
                        os.startfile(output_path)

                ks_win.after(0, _on_done)

            except Exception as exc:
                import traceback
                tb = traceback.format_exc()

                def _on_error():
                    run_btn.config(state=tk.NORMAL, text="▶  Run Keyword Search")
                    _log(f"ERROR: {exc}")
                    _log(tb[-600:])
                    messagebox.showerror("Keyword Search Error", str(exc), parent=ks_win)

                ks_win.after(0, _on_error)

        threading.Thread(target=_background, daemon=True).start()

    run_btn.config(command=_run_search)


def compare_drawings_dialog():
    """Pick two drawings (PDF or TIF/TIFF), run pixel-level diff via compare_drawings.py, and open the output folder."""
    import subprocess
    supported_types = [
        ("Drawing files", "*.pdf *.tif *.tiff"),
        ("PDF files", "*.pdf"),
        ("TIF/TIFF files", "*.tif *.tiff"),
        ("All files", "*.*"),
    ]
    pdf_a = filedialog.askopenfilename(
        title="Select File A (Original / Revision N-1)  —  PDF or TIF/TIFF",
        filetypes=supported_types,
    )
    if not pdf_a:
        return
    pdf_b = filedialog.askopenfilename(
        title="Select File B (Revised / Revision N)  —  PDF or TIF/TIFF",
        filetypes=supported_types,
    )
    if not pdf_b:
        return

    out_dir = filedialog.askdirectory(title="Select Output Folder for Diff Results")
    if not out_dir:
        return

    script = os.path.join(os.path.dirname(os.path.abspath(__file__)), "compare_drawings.py")
    venv_python = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".venv", "Scripts", "python.exe")
    python_exe = venv_python if os.path.exists(venv_python) else "python"

    def _run():
        try:
            result = subprocess.run(
                [python_exe, script, pdf_a, pdf_b, "--output", out_dir],
                capture_output=True, text=True,
            )
            stdout = result.stdout.strip()
            stderr = result.stderr.strip()
            if result.returncode == 0:
                report = os.path.join(out_dir, "report.html")
                root.after(0, lambda: messagebox.showinfo(
                    "Compare Drawings",
                    f"Done! Output written to:\n{out_dir}\n\n{stdout[:400] if stdout else ''}",
                ))
                if os.path.exists(report):
                    os.startfile(report)
                else:
                    os.startfile(out_dir)
            else:
                root.after(0, lambda: messagebox.showerror(
                    "Compare Drawings — Error",
                    f"{stderr[:600] or 'Unknown error'}",
                ))
        except Exception as exc:
            root.after(0, lambda: messagebox.showerror("Compare Drawings", str(exc)))

    threading.Thread(target=_run, daemon=True).start()
    messagebox.showinfo("Compare Drawings", "Running pixel diff… the output folder will open when done.")


def open_latest_agile_doc():
    """Open the most recently downloaded Agile file(s) with the default OS application."""
    global _agile_last_downloaded_paths
    paths = [p for p in _agile_last_downloaded_paths if os.path.isfile(p)]
    if not paths:
        messagebox.showinfo(
            "No Agile Document",
            "No Agile document has been downloaded in this session yet.\n"
            "Use the Agile PLM button to download a document first."
        )
        return
    if len(paths) == 1:
        os.startfile(paths[0])
    else:
        # Multiple files — open the containing folder and highlight the first file
        folder = os.path.dirname(paths[0])
        os.startfile(folder)


def scan_agile_dialog():
    """Open a dialog to search Agile PLM by query or document number, download, and load for GPT analysis."""
    # Reload .env so credentials are always current even if app was started before .env was set
    load_dotenv(override=True)
    _agile_url = os.getenv('AGILE_URL', 'https://agile.covidien.com/Agile')
    _agile_user = os.getenv('AGILE_USERNAME', '')
    _agile_pass = os.getenv('AGILE_PASSWORD', '')
    _agile_dl = os.getenv('AGILE_DOWNLOAD_DIR', os.path.join(os.path.expanduser('~'), 'Downloads', 'AgileExport'))

    # Capture any question already typed in the main chat box before the dialog opens
    qw = globals().get("question_entry")
    pending_question = qw.get(1.0, tk.END).strip() if qw else ""

    agile_win = tk.Toplevel(root)
    agile_win.title("Agile PLM — Document Search")
    agile_win.geometry("560x460")
    agile_win.configure(bg=BG_COLOR)
    agile_win.transient(root)
    agile_win.grab_set()
    agile_win.attributes('-topmost', True)

    tk.Label(agile_win, text="🔷 Agile PLM — Document Search",
             font=("Segoe UI", 12, "bold"), bg=BG_COLOR, fg=HEADER_BG).pack(pady=(10, 4))

    # Instruction / query banner — changes based on whether a question is pending
    if pending_question:
        instr_text = (
            f"Query: \"{pending_question[:80]}{'...' if len(pending_question) > 80 else ''}\"\n"
            "Agile server will be searched for relevant documents and your query answered instantly."
        )
        instr_bg, instr_fg = "#e3f2fd", "#1565c0"
    else:
        instr_text = (
            "Tip: type your question in the main window first, then click Agile.\n"
            "Agile server will find the most relevant documents for your query — fast!"
        )
        instr_bg, instr_fg = "#e8f5e9", "#2e7d32"

    instr_frame = tk.Frame(agile_win, bg=instr_bg, bd=1, relief=tk.SOLID)
    instr_frame.pack(fill=tk.X, padx=20, pady=(0, 8))
    tk.Label(instr_frame, text=instr_text, font=("Segoe UI", 9), bg=instr_bg, fg=instr_fg,
             justify=tk.LEFT, wraplength=500).pack(padx=8, pady=6)

    fields = tk.Frame(agile_win, bg=BG_COLOR)
    fields.pack(fill=tk.X, padx=20)

    def lbl(text): tk.Label(fields, text=text, font=("Segoe UI", 9), bg=BG_COLOR, anchor=tk.W).pack(fill=tk.X)
    def ent(default='', show=None):
        e = tk.Entry(fields, font=("Segoe UI", 9), width=58, show=show)
        e.pack(fill=tk.X, pady=(0, 5))
        if default: e.insert(0, default)
        return e

    lbl("Agile URL:")
    url_entry = ent(_agile_url)

    lbl("Username:")
    user_entry = ent(_agile_user)

    lbl("Password:")
    pass_entry = ent(_agile_pass, show='*')

    # When a pending question exists, the search term IS the question (no doc number needed).
    # Otherwise show the doc-number field for exact-number lookup.
    if pending_question:
        lbl("Search query (pre-filled from chat — edit if needed):")
        doc_entry = ent(pending_question[:120])
    else:
        lbl("Document / Revision Number (or free-text query):")
        doc_entry = ent()
    doc_entry.focus_set()

    lbl("Download folder (leave blank to use default):")
    dl_entry = ent(_agile_dl)

    status_lbl = tk.Label(agile_win, text="", font=("Segoe UI", 9), bg=BG_COLOR, fg="#0044a9")
    status_lbl.pack(pady=(4, 0))

    def do_search():
        site_url = url_entry.get().strip().rstrip('/')
        username = user_entry.get().strip()
        password = pass_entry.get().strip()
        doc_number = doc_entry.get().strip()
        download_dir = dl_entry.get().strip() or _agile_dl

        if not site_url or not username or not password:
            messagebox.showerror("Missing Info", "Please enter Agile URL, username, and password.", parent=agile_win)
            return
        if not doc_number:
            messagebox.showerror("Missing Info", "Please enter a search query or document number.", parent=agile_win)
            return

        import re as _re_route, subprocess as _subprocess, sys as _sys
        _is_item_number = bool(_re_route.match(r'^[A-Z][-A-Z0-9]*\d+$', doc_number))

        # ── Route A: browser automation — go directly to agile_recorded.py ──
        # (Agile PLM REST API is not available on this server)
        if pending_question or not _is_item_number:
            agile_win.destroy()

            search_query = pending_question if pending_question else doc_number
            import re as _re_f, subprocess as _subprocess, sys as _sys

            _script = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'agile_recorded.py')
            _safe_q = _re_f.sub(r'[\\/:*?"<>|]', '_', search_query).strip()
            _sentinel_path = os.path.join(download_dir, _safe_q, '_agile_ready.json')
            _cmd = [
                _sys.executable, _script,
                '--search', search_query,
                '--user',   username,
                '--out',    download_dir,
            ]
            _env = os.environ.copy()
            _env['AGILE_RECORDED_PASSWORD'] = password
            _subprocess.Popen(
                _cmd,
                creationflags=_subprocess.CREATE_NEW_CONSOLE,
                env=_env,
            )

            file_label.config(
                text=f"Launching Agile PLM browser search for: {search_query[:60]}...",
                fg="#e65100")
            status_bar.config(
                text=f"Agile PLM: browser automation started — waiting for results...",
                fg="#e65100")

            def _watch_sentinel(sentinel=_sentinel_path, dl_dir=download_dir, q=search_query):
                import json as _json, time as _time
                deadline = _time.time() + 3600
                while _time.time() < deadline:
                    if os.path.isfile(sentinel):
                        try:
                            data = _json.loads(open(sentinel, encoding='utf-8').read())
                            paths = [p for p in data.get('paths', []) if os.path.isfile(p)]
                            if paths:
                                root.after(0, lambda p=paths, lq=q: _load_agile_files(p, lq))
                        except Exception:
                            pass
                        try:
                            os.remove(sentinel)
                        except Exception:
                            pass
                        return
                    _time.sleep(2)

            def _load_agile_files(paths, q_label):
                global _agile_prompts_active, _agile_last_downloaded_paths
                try:
                    combined, label = load_selected_files(paths)
                    if combined:
                        reset_conversation_history()
                        set_loaded_source_files(paths)
                        set_loaded_corpus_entries(_build_corpus_entries_from_text(combined, label))
                        _agile_prompts_active = True
                        _agile_last_downloaded_paths = paths
                        btn_open_agile_doc.config(state=tk.NORMAL)
                        refresh_suggested_prompts()
                        document_text.delete(1.0, tk.END)
                        document_text.insert(tk.END, combined)
                        file_label.config(
                            text=f"Agile PLM: {q_label} — {len(paths)} file(s) loaded",
                            fg="#2e7d32")
                        status_bar.config(
                            text=f"✅ Agile PLM: {len(paths)} file(s) loaded",
                            fg="#2e7d32")
                        if pending_question:
                            root.after(200, send_to_gpt)
                except Exception as exc:
                    status_bar.config(text=f"Agile load error: {exc}", fg="red")

            import threading as _threading
            _threading.Thread(target=_watch_sentinel, daemon=True).start()
            return

        # ── Route B: item number → agile_recorded_new.download_attachments() ────
        agile_win.destroy()
        status_bar.config(text="Opening browser for Agile PLM login...", fg="#e65100")
        file_label.config(text="Connecting to Agile PLM...", fg="#e65100")
        root.update()

        def worker(progress):
            from agile_recorded_new import download_attachments as _agile_dl_fn
            from pathlib import Path as _Path

            _log_lines = []
            def _log(msg):
                _log_lines.append(msg)
                # Show last line in status bar on main thread
                root.after(0, lambda m=msg: status_bar.config(text=f"Agile: {m[:120]}", fg="#e65100"))

            progress("Launching Agile PLM browser automation...")
            _out_root = _Path(download_dir)
            _results = _agile_dl_fn(
                username=username,
                password=password,
                doc_numbers=[doc_number],
                out_root=_out_root,
                headless=False,   # GWT requires real browser to render correctly
                log_fn=_log,
            )

            saved   = _results.get("saved", [])
            skipped = _results.get("skipped", [])
            errors  = _results.get("errors", [])

            if skipped:
                _log(f"Skipped {len(skipped)} blocked file type(s): {[s['file'] for s in skipped]}")

            if not saved:
                err_msgs = "; ".join(e["msg"] for e in errors) if errors else "No attachments found"
                raise RuntimeError(
                    f"No file was downloaded for: {doc_number}\n\n"
                    f"Reason: {err_msgs}\n\n"
                    "Tip: Make sure the document number is correct and has attachments in Agile PLM."
                )

            downloaded_paths = [s["file"] for s in saved]
            progress(f"Downloaded {len(downloaded_paths)} file(s) — loading into context...")
            combined_text, label = load_selected_files(downloaded_paths)
            return {
                'combined': combined_text,
                'label': label,
                'paths': downloaded_paths,
                'zip_path': None,
                'download_dir': str(_out_root / doc_number),
                'doc_number': doc_number,
            }

        def on_success(result):
            global _agile_prompts_active, _agile_last_downloaded_paths
            combined = result.get('combined') or ''
            paths = result.get('paths', [])
            zip_path = result.get('zip_path')
            if combined:
                reset_conversation_history()
                set_loaded_source_files(paths)
                set_loaded_corpus_entries(_build_corpus_entries_from_text(combined, result['label']))
                _agile_prompts_active = True
                _agile_last_downloaded_paths = paths
                btn_open_agile_doc.config(state=tk.NORMAL)
                refresh_suggested_prompts()
                document_text.delete(1.0, tk.END)
                document_text.insert(tk.END, combined)
                file_label.config(
                    text=f"Agile PLM: {result['doc_number']} — {len(paths)} file(s) loaded from {result['download_dir']}",
                    fg="#2e7d32"
                )
                status_bar.config(
                    text=f"✅ Agile PLM: {len(paths)} file(s) downloaded to {result['download_dir']}",
                    fg="#2e7d32"
                )
                messagebox.showinfo(
                    "Agile PLM Download Complete",
                    f"Downloaded {len(paths)} file(s) for document: {result['doc_number']}\n\n"
                    + (f"ZIP package: {zip_path}\n\n" if zip_path else "")
                    + f"Saved to: {result['download_dir']}\n\n"
                    "You can now ask questions about the document content."
                )
            else:
                messagebox.showwarning("No Content", "Files were downloaded but no readable text was extracted.")

        run_desktop_background_task(
            f"Searching Agile PLM for: {doc_number}...",
            worker,
            on_success,
            error_title="Agile PLM Error",
        )

    btn_label = "🔍 Search & Answer" if pending_question else "🔍 Search & Download"
    btn_row = tk.Frame(agile_win, bg=BG_COLOR)
    btn_row.pack(pady=10)
    tk.Button(btn_row, text=btn_label, command=do_search,
              font=("Segoe UI", 10, "bold"), bg="#0277bd", fg="white",
              relief=tk.FLAT, cursor="hand2", padx=15, pady=4).pack(side=tk.LEFT, padx=5)
    tk.Button(btn_row, text="Cancel", command=agile_win.destroy,
              font=("Segoe UI", 10), bg="#888888", fg="white",
              relief=tk.FLAT, cursor="hand2", padx=15, pady=4).pack(side=tk.LEFT, padx=5)

    tk.Label(agile_win,
             text="🛈 A Chromium browser will open, log in, and download attachments automatically.",
             font=("Segoe UI", 8), bg=BG_COLOR, fg="#888888").pack(pady=(0, 8))


# --- UI Setup ---
BG_COLOR = "#f0f2f5"
HEADER_BG = "#0044a9"
HEADER_FG = "#ffffff"
SECTION_FG = "#333333"
BTN_BG = "#0044a9"
BTN_FG = "#ffffff"
BTN_ACTIVE_BG = "#003080"
SEND_BG = "#2e7d32"
SEND_ACTIVE_BG = "#1b5e20"

root = tk.Tk()
root.title("Nexus - Document Analyzer")
root.geometry("900x780")
root.minsize(750, 650)
root.configure(bg=BG_COLOR)
root.attributes('-topmost', True)
root.after(1000, lambda: root.attributes('-topmost', False))

# Fonts
TITLE_FONT = tkfont.Font(family="Segoe UI", size=14, weight="bold")
SECTION_FONT = tkfont.Font(family="Segoe UI", size=10, weight="bold")
BODY_FONT = tkfont.Font(family="Consolas", size=10)
BTN_FONT = tkfont.Font(family="Segoe UI", size=10, weight="bold")
FILE_FONT = tkfont.Font(family="Segoe UI", size=9, slant="italic")

# ---- Header ----
header_frame = tk.Frame(root, bg=HEADER_BG, height=50)
header_frame.pack(fill=tk.X)
header_frame.pack_propagate(False)
tk.Label(header_frame, text="Nexus", font=TITLE_FONT, bg=HEADER_BG, fg=HEADER_FG).pack(side=tk.LEFT, padx=15, pady=8)

def _speak_welcome():
    """Play welcome message using text-to-speech in a background thread."""
    def _run():
        try:
            engine = pyttsx3.init()
            # Select a female voice (Microsoft Zira / Hazel / similar)
            voices = engine.getProperty('voices')
            for v in voices:
                if 'zira' in v.name.lower() or 'hazel' in v.name.lower() or 'female' in v.name.lower():
                    engine.setProperty('voice', v.id)
                    break
            engine.setProperty('rate', 160)
            engine.setProperty('volume', 1.0)
            engine.say("Welcome to Medtronic Chatbot, How can I help you?")
            engine.runAndWait()
            engine.stop()
        except Exception:
            pass
    threading.Thread(target=_run, daemon=True).start()

btn_welcome = tk.Button(header_frame, text="\U0001F50A", command=_speak_welcome,
                        font=("Segoe UI", 14), bg=HEADER_BG, fg=HEADER_FG,
                        activebackground=HEADER_BG, activeforeground="#ffeb3b",
                        relief=tk.FLAT, cursor="hand2", bd=0)
btn_welcome.pack(side=tk.RIGHT, padx=15, pady=5)

# ---- Toolbar ----
toolbar = tk.Frame(root, bg=BG_COLOR)
toolbar.pack(fill=tk.X, padx=15, pady=(10, 5))

toolbar_load_row = tk.Frame(toolbar, bg=BG_COLOR)
toolbar_load_row.pack(fill=tk.X, pady=(0, 6))

toolbar_analysis_row = tk.Frame(toolbar, bg=BG_COLOR)
toolbar_analysis_row.pack(fill=tk.X, pady=(0, 6))

toolbar_session_row = tk.Frame(toolbar, bg=BG_COLOR)
# toolbar_session_row.pack(fill=tk.X)  # buttons moved into toolbar_analysis_row row 3

for index in range(6):
    toolbar_load_row.grid_columnconfigure(index, weight=1, uniform="load")

for index in range(7):
    toolbar_analysis_row.grid_columnconfigure(index, weight=1, uniform="analysis")

for index in range(3):
    toolbar_session_row.grid_columnconfigure(index, weight=1, uniform="session")

toolbar_status_row = tk.Frame(root, bg="#e8edf5", height=28)
toolbar_status_row.pack(fill=tk.X, padx=15, pady=(0, 6))
toolbar_status_row.pack_propagate(False)
toolbar_status_row.configure(height=48)

btn_select = tk.Button(toolbar_load_row, text="Select File(s)", command=select_file,
                       font=BTN_FONT, bg=BTN_BG, fg=BTN_FG, activebackground=BTN_ACTIVE_BG,
                       activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_select.grid(row=0, column=0, padx=(0, 8), sticky="ew")

btn_folder = tk.Button(toolbar_load_row, text="Scan Folder", command=scan_folder,
                       font=BTN_FONT, bg="#6a1b9a", fg=BTN_FG, activebackground="#4a148c",
                       activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_folder.grid(row=0, column=1, padx=(0, 8), sticky="ew")

btn_sharepoint = tk.Button(toolbar_load_row, text="SharePoint", command=scan_sharepoint_dialog,
                           font=BTN_FONT, bg="#00695c", fg=BTN_FG, activebackground="#004d40",
                           activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_sharepoint.grid(row=0, column=2, padx=(0, 8), sticky="ew")

btn_polarion = tk.Button(toolbar_load_row, text="Polarion", command=scan_polarion_dialog,
                         font=BTN_FONT, bg="#1565c0", fg=BTN_FG, activebackground="#0d47a1",
                         activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_polarion.grid(row=0, column=3, padx=(0, 8), sticky="ew")

btn_agile = tk.Button(toolbar_load_row, text="Agile PLM", command=scan_agile_dialog,
                      font=BTN_FONT, bg="#0277bd", fg=BTN_FG, activebackground="#01579b",
                      activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_agile.grid(row=0, column=4, padx=(0, 8), sticky="ew")

btn_compare_drawings = tk.Button(toolbar_load_row, text="Compare Drawings", command=compare_drawings_dialog,
                                 font=BTN_FONT, bg="#558b2f", fg=BTN_FG, activebackground="#33691e",
                                 activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_compare_drawings.grid(row=0, column=5, sticky="ew")

file_label = tk.Label(toolbar_status_row, text="No file loaded", font=FILE_FONT, bg="#e8edf5", fg="#6b7785", anchor=tk.W)
file_label.pack(fill=tk.X, padx=10, pady=(2, 0))

comparison_badge_row = tk.Frame(toolbar_status_row, bg="#e8edf5")
comparison_badge_row.pack(fill=tk.X, padx=10, pady=(0, 2))

comparison_mode_label = tk.Label(
    comparison_badge_row,
    text="Compare Off",
    font=("Segoe UI", 9, "bold"),
    bg="#eceff1",
    fg="#546e7a",
    anchor=tk.W,
    relief=tk.FLAT,
    padx=6,
    pady=2,
    cursor="hand2",
)
comparison_mode_label.pack(side=tk.LEFT)
comparison_mode_label.bind("<Button-1>", lambda e: insert_comparison_prompt())

comparison_help_label = tk.Label(
    comparison_badge_row,
    text="ⓘ keywords",
    font=("Segoe UI", 8),
    bg="#fff3cd",
    fg="#7a5d00",
    anchor=tk.W,
    padx=6,
    pady=2,
    cursor="question_arrow",
)
comparison_help_label.pack(side=tk.LEFT, padx=(8, 0))

comparison_tooltip_text = (
    "Comparison mode turns on when exactly 2 files are loaded and your question includes one of these words:\n"
    + ", ".join(COMPARISON_KEYWORDS)
)
create_tooltip(comparison_mode_label, comparison_tooltip_text)
create_tooltip(comparison_help_label, comparison_tooltip_text)

btn_vv = tk.Button(toolbar_analysis_row, text="V&V Analysis", command=run_vv_analysis,
                   font=BTN_FONT, bg="#c62828", fg=BTN_FG, activebackground="#b71c1c",
                   activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_vv.grid(row=0, column=0, padx=(0, 8), sticky="ew")

btn_fo = tk.Button(toolbar_analysis_row, text="FO Analysis", command=run_fo_analysis,
                   font=BTN_FONT, bg="#e65100", fg=BTN_FG, activebackground="#bf360c",
                   activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_fo.grid(row=0, column=1, padx=(0, 8), sticky="ew")

btn_logs = tk.Button(toolbar_analysis_row, text="Log Analysis", command=run_log_analysis,
                     font=BTN_FONT, bg="#00838f", fg=BTN_FG, activebackground="#006064",
                     activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_logs.grid(row=0, column=2, padx=(0, 8), sticky="ew")

btn_structured_logs = tk.Button(toolbar_analysis_row, text="Structured Logs", command=run_structured_log_analysis,
                                font=BTN_FONT, bg="#455a64", fg=BTN_FG, activebackground="#263238",
                                activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_structured_logs.grid(row=0, column=3, padx=(0, 8), sticky="ew")

btn_image_verify = tk.Button(toolbar_analysis_row, text="Image Verify", command=run_image_verification_analysis,
                             font=BTN_FONT, bg="#6d4c41", fg=BTN_FG, activebackground="#4e342e",
                             activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_image_verify.grid(row=0, column=4, padx=(0, 8), sticky="ew")

btn_polarion_draft = tk.Button(toolbar_analysis_row, text="Polarion Draft", command=run_polarion_test_draft_assistance,
                               font=BTN_FONT, bg="#3949ab", fg=BTN_FG, activebackground="#283593",
                               activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_polarion_draft.grid(row=0, column=5, padx=(0, 8), sticky="ew")

btn_roadmap = tk.Button(toolbar_analysis_row, text="Automation Roadmap", command=run_mcp_roadmap_assistance,
                        font=BTN_FONT, bg="#5d4037", fg=BTN_FG, activebackground="#3e2723",
                        activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_roadmap.grid(row=0, column=6, sticky="ew")

# ── Row 1: Pipelines — 3 buttons side by side ────────────────────────────
for _col in range(7):
    toolbar_analysis_row.grid_columnconfigure(_col, weight=1)
btn_sdlc_ba_test = tk.Button(
    toolbar_analysis_row,
    text="\U0001f517 SDLC BA & Test",
    command=run_sdlc_ba_test_pipeline,
    font=BTN_FONT, bg="#1a237e", fg=BTN_FG, activebackground="#0d1257",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
)
btn_sdlc_ba_test.grid(row=1, column=0, columnspan=2, pady=(4, 0), padx=(0, 4), sticky="ew")

btn_excel_stats = tk.Button(
    toolbar_analysis_row,
    text="\U0001f4ca Excel Stats",
    command=run_excel_stats,
    font=BTN_FONT, bg="#00695c", fg=BTN_FG, activebackground="#004d40",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
)
btn_excel_stats.grid(row=1, column=2, columnspan=1, pady=(4, 0), padx=(0, 4), sticky="ew")
create_tooltip(
    btn_excel_stats,
    "Compute exact column statistics (Sum, Average, Count, Min, Max) for the loaded Excel file.\n"
    "Works instantly on files of any size — no GPT token limits.\n"
    "Type a question first and it will also ask GPT to interpret the stats."
)

btn_req_decomp = tk.Button(
    toolbar_analysis_row,
    text="\U0001f9e9 Decompose Req & Tests",
    command=run_req_decomposition,
    font=BTN_FONT, bg="#004d40", fg=BTN_FG, activebackground="#00251a",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
)
btn_req_decomp.grid(row=1, column=3, columnspan=2, pady=(4, 0), padx=(0, 4), sticky="ew")

btn_api_test_gen = tk.Button(
    toolbar_analysis_row,
    text="\U0001f9ea API Test Generator",
    command=run_api_test_gen,
    font=BTN_FONT, bg="#4a148c", fg=BTN_FG, activebackground="#311b92",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
)
btn_api_test_gen.grid(row=1, column=5, columnspan=2, pady=(4, 0), sticky="ew")

# ── Row 2: Risk & Quality — 7 compact buttons ────────────────────────────
btn_sfmea_review = tk.Button(
    toolbar_analysis_row,
    text="\U0001f4bb SFMEA / SW Risk",
    command=run_sfmea_review,
    font=BTN_FONT, bg="#4a148c", fg=BTN_FG, activebackground="#311b92",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
)
btn_sfmea_review.grid(row=2, column=0, pady=(4, 0), padx=(0, 4), sticky="ew")

btn_dfmea_review = tk.Button(
    toolbar_analysis_row,
    text="\U0001f9ec DFMEA / Risk",
    command=run_dfmea_review,
    font=BTN_FONT, bg="#b71c1c", fg=BTN_FG, activebackground="#7f0000",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
)
btn_dfmea_review.grid(row=2, column=1, pady=(4, 0), padx=(0, 4), sticky="ew")

btn_capa_intelligence = tk.Button(
    toolbar_analysis_row,
    text="\U0001f501 CAPA Intelligence",
    command=run_capa_intelligence,
    font=BTN_FONT, bg="#4e342e", fg=BTN_FG, activebackground="#3e2723",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
)
btn_capa_intelligence.grid(row=2, column=2, pady=(4, 0), padx=(0, 4), sticky="ew")

btn_complaint_mdr = tk.Button(
    toolbar_analysis_row,
    text="\U0001f4ca Complaint & MDR",
    command=run_complaint_mdr,
    font=BTN_FONT, bg="#880e4f", fg=BTN_FG, activebackground="#600030",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
)
btn_complaint_mdr.grid(row=2, column=3, pady=(4, 0), padx=(0, 4), sticky="ew")

btn_design_change = tk.Button(
    toolbar_analysis_row,
    text="⚙️ Change & Regression",
    command=run_design_change_impact,
    font=BTN_FONT, bg="#1a237e", fg=BTN_FG, activebackground="#0d1654",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
)
btn_design_change.grid(row=2, column=4, pady=(4, 0), padx=(0, 4), sticky="ew")
create_tooltip(
    btn_design_change,
    "Change & Regression Analysis — choose from:\n\n"
    "🔄 Regression Impact Analysis (NEW)\n"
    "   When a SW requirement changes, traces impact through:\n"
    "   • Source code modules & functions\n"
    "   • Test protocols — which tests must RE-EXECUTE or UPDATE\n"
    "   • Other requirements at indirect regression risk\n"
    "   • SFMEA/DFMEA entries needing update\n"
    "   • Minimum regression test scope (MUST/SHOULD/OPTIONAL)\n"
    "   Load: SRS + Test Protocols + SDD + SFMEA + source code\n\n"
    "⚙️ Design Change Impact (Regulatory)\n"
    "   Formal EC/ECO analysis: DFMEA impact, 510(k)/EU MDR assessment,\n"
    "   test re-execution plan, DHF update checklist."
)

btn_test_exec_report = tk.Button(
    toolbar_analysis_row,
    text="\U0001f4cb Test Exec Report",
    command=run_test_exec_report,
    font=BTN_FONT, bg="#1b5e20", fg=BTN_FG, activebackground="#003300",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
)
btn_test_exec_report.grid(row=2, column=5, pady=(4, 0), padx=(0, 4), sticky="ew")

btn_risk_mgmt_audit = tk.Button(
    toolbar_analysis_row,
    text="\u2696\ufe0f ISO 14971 Risk",
    command=run_risk_mgmt_audit,
    font=BTN_FONT, bg="#bf360c", fg=BTN_FG, activebackground="#7f2000",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
)
btn_risk_mgmt_audit.grid(row=2, column=6, pady=(4, 0), sticky="ew")

# ── Row 3: Dev / Release + Session actions ───────────────────────────────
# DISABLED — btn_submission_gap (510k/Tech File Gap) not required at present
# btn_submission_gap = tk.Button(...)

btn_release_notes = tk.Button(
    toolbar_analysis_row,
    text="\U0001f680 Release Notes",
    command=run_release_notes,
    font=BTN_FONT, bg="#4a148c", fg=BTN_FG, activebackground="#311b92",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
)
btn_release_notes.grid(row=3, column=0, columnspan=2, pady=(4, 0), padx=(0, 4), sticky="ew")

btn_code_review = tk.Button(
    toolbar_analysis_row,
    text="\U0001f4bb Code Review",
    command=run_code_review,
    font=BTN_FONT, bg="#263238", fg=BTN_FG, activebackground="#102027",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
)
btn_code_review.grid(row=3, column=2, pady=(4, 0), padx=(0, 4), sticky="ew")

btn_drm = tk.Button(
    toolbar_analysis_row,
    text="\U0001f4d0 DRM Analysis",
    command=run_drm_analysis,
    font=BTN_FONT, bg="#1a237e", fg=BTN_FG, activebackground="#0d1654",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
)
btn_drm.grid(row=4, column=0, columnspan=2, pady=(4, 0), padx=(0, 4), sticky="ew")

btn_open_agile_doc = tk.Button(
    toolbar_analysis_row,
    text="📂 Open Last Agile Doc",
    command=open_latest_agile_doc,
    font=BTN_FONT, bg="#00838f", fg=BTN_FG, activebackground="#006064",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
    state=tk.DISABLED,
)
btn_open_agile_doc.grid(row=4, column=2, columnspan=1, pady=(4, 0), padx=(0, 4), sticky="ew")

def _open_docusign():
    import webbrowser
    webbrowser.open(
        "https://account.docusign.com/oauth/auth?response_type=code"
        "&client_id=25e09398-0344-490c-8e53-3ab2ca5627bf"
        "&redirect_uri=https%3A%2F%2Fna3.docusign.net%2Fmember%2FAccountServerCallback.aspx"
        "&state=eyJFbnZlbG9wZUlkIjoiMmMxZGY4NWMtYzBmNC00YzQ3LTk4N2MtNTgwMWQ5YTIyZDk1IiwiUmVjaXBpZW50SWQiOiIwMDAwMDAwMC0wMDAwLTAwMDAtMDAwMC0wMDAwMDAwMDAwMDAiLCJIYXNoIjoiRjMwQ0VBRDEwRTlGNUUyRUI5MTMwRUEyRDJBQzM2QzA0QjAxOEE5MjVBOTEyMDQ4ODVBQjZBNzFBOUU2ODM3MCIsIkNsaWVudElkIjoiMjVlMDkzOTgtMDM0NC00OTBjLThlNTMtM2FiMmNhNTYyN2JmIiwiVHJhbnNhY3Rpb25JZCI6IiIsIkNvcnJlbGF0aW9uVG9rZW4iOiI5ZTIzOTdhOC03Y2FlLTQ3YmItOGVjNS02Y2ZlOTFiYjU1YjciLCJTaWduaW5nUGF0aFBhcnRVcmwiOiIifQ%3D%3D"
        "&login_hint&ui_locales=en&trap=true"
    )

btn_doc_sign = tk.Button(
    toolbar_analysis_row,
    text="✍️ Doc Sign",
    command=_open_docusign,
    font=BTN_FONT, bg="#5c2d91", fg=BTN_FG, activebackground="#3d1e6d",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
)
btn_doc_sign.grid(row=4, column=3, columnspan=1, pady=(4, 0), padx=(0, 4), sticky="ew")

btn_build_warnings = tk.Button(
    toolbar_analysis_row,
    text="🔨 Build Warnings",
    command=run_build_warnings_analysis,
    font=BTN_FONT, bg="#f57f17", fg=BTN_FG, activebackground="#e65100",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
)
btn_build_warnings.grid(row=4, column=4, columnspan=3, pady=(4, 0), sticky="ew")
create_tooltip(
    btn_build_warnings,
    "Analyze a compiler build log for warnings.\n\n"
    "Supported compilers:\n"
    "  • RAD Studio / bcc32  (W8xxx — e.g. Manoview MVSAP, Manoscan)\n"
    "  • MSVC / Visual C++   (C4xxx)\n"
    "  • GCC / MinGW / Clang (Wxxxx)\n\n"
    "Produces:\n"
    "  • Warning count table grouped by code\n"
    "  • Severity classification (CRITICAL/HIGH/MEDIUM/LOW)\n"
    "  • IEC 62304 safety impact per warning type\n"
    "  • Root cause + fix guidance per warning\n"
    "  • Prioritized action plan\n"
    "  • Build Health Verdict\n\n"
    "How to use: Scan Folder or Select File (the build .txt log) → click this button."
)

# ── Row 5: Keyword Search ─────────────────────────────────────────────────
btn_keyword_search = tk.Button(
    toolbar_analysis_row,
    text="🔍 Keyword Search",
    command=keyword_search_dialog,
    font=BTN_FONT, bg="#00796b", fg=BTN_FG, activebackground="#004d40",
    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
)
btn_keyword_search.grid(row=5, column=0, columnspan=7, pady=(4, 0), sticky="ew")
create_tooltip(
    btn_keyword_search,
    "Keyword Search — Document Cross-Reference\n\n"
    "Searches ALL .docx and .pdf files in a selected folder for your keywords\n"
    "(CFN numbers, part numbers, document IDs, etc.) and produces an Excel workbook.\n\n"
    "Excel output — 4 sheets:\n"
    "  • Detailed Results  — keyword × document: exact page numbers + context snippet\n"
    "  • Matrix            — document rows × keyword columns (green = found, red = not found)\n"
    "  • Not Found         — keywords with zero hits anywhere\n"
    "  • Summary           — total hits per keyword across all documents\n\n"
    "No GPT / No API calls — pure local text search.  Works on 2000+ documents.\n\n"
    "How to use:\n"
    "  1. Click the button\n"
    "  2. Browse to your documents folder\n"
    "  3. Type keywords (one per line) OR load a keywords.txt file\n"
    "  4. Click Run — Excel opens automatically when done."
)

create_tooltip(
    btn_drm,
    "DRM (Design Review Meeting) Analysis\n"
    "Reviews VOX \u2192 Requirements Flow \u2192 Pugh Matrix \u2192 Robust Design chain.\n"
    "Checks tool linkage, content correctness, and extracts Lessons Learned.\n"
    "Load your DRM PPTX, PDF, or Word file first."
)

# DISABLED — btn_oq_pq_gen (OQ/PQ Protocol) not required at present
# btn_oq_pq_gen = tk.Button(...)

btn_send = tk.Button(toolbar_analysis_row, text="Send to GPT", command=send_to_gpt,
                     font=BTN_FONT, bg=SEND_BG, fg=BTN_FG, activebackground=SEND_ACTIVE_BG,
                     activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_send.grid(row=3, column=3, columnspan=2, pady=(4, 0), padx=(0, 4), sticky="ew")

btn_refresh = tk.Button(toolbar_analysis_row, text="Refresh Token", command=refresh_api_token,
                        font=BTN_FONT, bg="#e65100", fg=BTN_FG, activebackground="#bf360c",
                        activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_refresh.grid(row=3, column=5, pady=(4, 0), padx=(0, 4), sticky="ew")

btn_clear_conversation = tk.Button(toolbar_analysis_row, text="Clear Conversation", command=clear_conversation,
                                   font=BTN_FONT, bg="#455a64", fg=BTN_FG, activebackground="#37474f",
                                   activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_clear_conversation.grid(row=3, column=6, pady=(4, 0), sticky="ew")

def clear_documents():
    """Clear all loaded documents and images, switch to general knowledge mode."""
    global loaded_image_base64, loaded_image_mime, folder_images, pdf_visual_entries
    loaded_image_base64 = None
    loaded_image_mime = None
    folder_images = []
    pdf_visual_entries = []
    clear_loaded_corpus_entries()
    set_loaded_source_files([])
    set_current_response_analysis_type(None)
    document_text.delete(1.0, tk.END)
    file_label.config(text="No file loaded — General Knowledge Mode", fg="#0044a9")
    status_bar.config(text="📌 General Knowledge Mode — Documents cleared, conversation retained", fg="#0044a9")

btn_clear = tk.Button(toolbar_load_row, text="Clear Documents", command=clear_documents,
                      font=BTN_FONT, bg="#757575", fg=BTN_FG, activebackground="#616161",
                      activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_clear.grid(row=0, column=6, sticky="ew")




content_pane = tk.PanedWindow(root, orient=tk.VERTICAL, bg=BG_COLOR, bd=0, sashwidth=8, sashrelief=tk.FLAT)
content_pane.pack(fill=tk.BOTH, expand=True, padx=15, pady=(5, 10))

doc_frame = tk.LabelFrame(content_pane, text="Document Content", font=SECTION_FONT,
                          fg=SECTION_FG, bg=BG_COLOR, bd=1, relief=tk.GROOVE, padx=8, pady=5)

document_text = scrolledtext.ScrolledText(doc_frame, height=10, font=BODY_FONT,
                                          wrap=tk.WORD, bg="#ffffff", fg="#222222",
                                          insertbackground="#000000", relief=tk.FLAT,
                                          borderwidth=1, highlightthickness=1,
                                          highlightcolor="#0044a9", highlightbackground="#cccccc")
document_text.pack(fill=tk.BOTH, expand=True)

# ---- Question Section ----
q_frame = tk.LabelFrame(content_pane, text="Your Question", font=SECTION_FONT,
                        fg=SECTION_FG, bg=BG_COLOR, bd=1, relief=tk.GROOVE, padx=8, pady=5)

q_inner = tk.Frame(q_frame, bg="#ffffff")
# Suggested prompts bar — packed BOTTOM first so it anchors below the text input
suggested_prompts_bar = tk.Frame(q_frame, bg=BG_COLOR)
suggested_prompts_bar.pack(side=tk.BOTTOM, fill=tk.X, padx=2)
q_inner.pack(fill=tk.BOTH, expand=True)

question_entry = scrolledtext.ScrolledText(q_inner, height=3, font=BODY_FONT,
                                           wrap=tk.WORD, bg="#ffffff", fg="#222222",
                                           insertbackground="#000000", relief=tk.FLAT,
                                           borderwidth=1, highlightthickness=1,
                                           highlightcolor="#0044a9", highlightbackground="#cccccc")
question_entry.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
question_entry.insert(tk.END, "")
question_entry.bind("<Control-Return>", lambda e: (send_to_gpt(), "break"))
question_entry.bind("<KeyRelease>", lambda e: refresh_comparison_mode_indicator())

_mic_listening = False

def _voice_input():
    """Record voice from microphone, convert to text, insert into question field, and send to GPT."""
    global _mic_listening
    if _mic_listening:
        return
    _mic_listening = True
    btn_mic.config(text="\U0001F534", fg="#c62828")  # Red circle = recording
    status_bar.config(text="\U0001F3A4 Listening... Speak your question now")
    root.update()

    def _listen():
        global _mic_listening
        try:
            recognizer = sr.Recognizer()
            recognizer.dynamic_energy_threshold = True
            with sr.Microphone() as source:
                recognizer.adjust_for_ambient_noise(source, duration=0.5)
                audio = recognizer.listen(source, timeout=10, phrase_time_limit=30)
            root.after(0, lambda: status_bar.config(text="Processing speech..."))
            root.after(0, root.update)
            text = recognizer.recognize_google(audio)
            def _update_ui():
                global _mic_listening
                question_entry.delete(1.0, tk.END)
                question_entry.insert(tk.END, text)
                btn_mic.config(text="\U0001F3A4", fg=HEADER_BG)
                status_bar.config(text="Voice captured! Sending to GPT...")
                root.update()
                send_to_gpt()
                status_bar.config(text="Ready  |  Ctrl+Enter to send  |  Nexus v2.0")
                _mic_listening = False
            root.after(0, _update_ui)
        except sr.WaitTimeoutError:
            root.after(0, lambda: (
                btn_mic.config(text="\U0001F3A4", fg=HEADER_BG),
                status_bar.config(text="No speech detected. Try again."),
            ))
            _mic_listening = False
        except sr.UnknownValueError:
            root.after(0, lambda: (
                btn_mic.config(text="\U0001F3A4", fg=HEADER_BG),
                status_bar.config(text="Could not understand audio. Please try again."),
            ))
            _mic_listening = False
        except Exception as e:
            root.after(0, lambda: (
                btn_mic.config(text="\U0001F3A4", fg=HEADER_BG),
                status_bar.config(text=f"Mic error: {str(e)[:60]}"),
            ))
            _mic_listening = False
    threading.Thread(target=_listen, daemon=True).start()

btn_mic = tk.Button(q_inner, text="\U0001F3A4", command=_voice_input,
                    font=("Segoe UI", 16), bg="#ffffff", fg=HEADER_BG,
                    activebackground="#e3f2fd", activeforeground="#c62828",
                    relief=tk.FLAT, cursor="hand2", bd=0, width=3)
btn_mic.pack(side=tk.RIGHT, padx=(6, 4), pady=4)

lower_pane = tk.PanedWindow(content_pane, orient=tk.VERTICAL, bg=BG_COLOR, bd=0, sashwidth=8, sashrelief=tk.FLAT)

# ---- Conversation Section ----
conv_frame = tk.LabelFrame(lower_pane, text="Conversation Memory", font=SECTION_FONT,
                           fg=SECTION_FG, bg=BG_COLOR, bd=1, relief=tk.GROOVE, padx=8, pady=5)

conv_toolbar = tk.Frame(conv_frame, bg=BG_COLOR)
conv_toolbar.pack(fill=tk.X, pady=(0, 4))

memory_status_label = tk.Label(conv_toolbar, text="", font=("Segoe UI", 8), bg=BG_COLOR, fg="#888888")
memory_status_label.pack(side=tk.LEFT)

btn_save_conversation = tk.Button(conv_toolbar, text="Save Conversation", command=save_conversation_history,
                                  font=BTN_FONT, bg="#546e7a", fg=BTN_FG, activebackground="#455a64",
                                  activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_save_conversation.pack(side=tk.RIGHT)

conversation_text = scrolledtext.ScrolledText(conv_frame, height=8, font=BODY_FONT,
                                              wrap=tk.WORD, bg="#f5f7fa", fg="#222222",
                                              state=tk.DISABLED, relief=tk.FLAT,
                                              borderwidth=1, highlightthickness=1,
                                              highlightcolor="#0044a9", highlightbackground="#cccccc")
conversation_text.pack(fill=tk.BOTH, expand=True)
refresh_conversation_panel()

# ---- GPT Response Section ----
resp_frame = tk.LabelFrame(lower_pane, text="GPT Response", font=SECTION_FONT,
                           fg=SECTION_FG, bg=BG_COLOR, bd=1, relief=tk.GROOVE, padx=8, pady=5)

resp_toolbar = tk.Frame(resp_frame, bg=BG_COLOR)
resp_toolbar.pack(fill=tk.X, pady=(0, 4))

btn_save_response = tk.Button(resp_toolbar, text="Save Response", command=save_gpt_response,
                              font=BTN_FONT, bg="#2e7d32", fg=BTN_FG, activebackground="#1b5e20",
                              activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_save_response.pack(side=tk.LEFT)

btn_export_drawing_diff = tk.Button(resp_toolbar, text="Export Drawing Diff", command=export_drawing_diff_report,
                                    font=BTN_FONT, bg="#8e24aa", fg=BTN_FG, activebackground="#6a1b9a",
                                    activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4)
btn_export_drawing_diff.pack(side=tk.LEFT, padx=(8, 0))

btn_export_vv_matrix = tk.Button(resp_toolbar, text="Export V&V Matrix", command=export_vv_traceability_workbook,
                                 font=BTN_FONT, bg="#1565c0", fg=BTN_FG, activebackground="#0d47a1",
                                 activeforeground=BTN_FG, relief=tk.FLAT, cursor="hand2", padx=4, pady=4,
                                 state=tk.DISABLED)
btn_export_vv_matrix.pack(side=tk.LEFT, padx=(8, 0))

gpt_response = scrolledtext.ScrolledText(resp_frame, height=10, font=BODY_FONT,
                                         wrap=tk.WORD, bg="#f9f9f9", fg="#222222",
                                         state=tk.DISABLED, relief=tk.FLAT,
                                         borderwidth=1, highlightthickness=1,
                                         highlightcolor="#0044a9", highlightbackground="#cccccc")
gpt_response.pack(fill=tk.BOTH, expand=True)

content_pane.add(doc_frame, minsize=170)
content_pane.add(q_frame, minsize=95)
content_pane.add(lower_pane, minsize=260)
lower_pane.add(conv_frame, minsize=140)
lower_pane.add(resp_frame, minsize=160)

# ---- Status Bar ----
status_bar = tk.Label(root, text="Ready  |  Ctrl+Enter to send  |  Nexus v2.0",
                      font=("Segoe UI", 8), bg="#dddddd", fg="#555555", anchor=tk.W, padx=10)
status_bar.pack(fill=tk.X, side=tk.BOTTOM)

root.mainloop()


