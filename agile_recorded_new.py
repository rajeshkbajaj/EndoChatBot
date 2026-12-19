"""
Agile PLM bulk attachment downloader.
Selectors taken directly from agile_recorded_fresh.py (Playwright codegen).

Key findings from the recording:
  - Row click selector : .GMPx1xx  (NOT <u> which is an internal GWT icon)
  - Download trigger   : page1.expect_download() + click "Get"  (NO expect_popup)
  - Download works without navigating any popup to AttachmentServlet

Usage:
    python agile_recorded_new.py RE00087740
    python agile_recorded_new.py RE00087740 RE00556637
"""
import os, re, sys, time, getpass, traceback
from pathlib import Path
from playwright.sync_api import Playwright, sync_playwright

AGILE_URL = "https://agile.covidien.com/Agile/default/login-cms.jsp"
USERNAME  = "rajesh.bajaj"
OUT_ROOT  = Path.home() / "Downloads" / "AgileDownloads"

def _sanitize(name):
    return re.sub(r'[\\/:*?"<>|]', "_", name).strip() or "attachment"


def _get_filename_for_row(page1, row_idx: int) -> str:
    """Read the filename from the sibling cells of the nth .GMPx1xx row cell."""
    EXTS = [".docx", ".doc", ".pdf", ".xlsx", ".xls",
            ".ppt", ".pptx", ".zip", ".txt", ".csv", ".xml", ".msg"]
    try:
        result = page1.evaluate("""(idx) => {
            const cells = Array.from(document.querySelectorAll('.GMPx1xx'));
            if (idx >= cells.length) return '';
            const tr = cells[idx].closest('tr');
            if (!tr) return '';
            const tds = Array.from(tr.querySelectorAll('td'))
                .map(td => td.innerText.trim()).filter(t => t.length > 0);
            return tds.join('|||');
        }""", row_idx)
        parts = [p for p in result.split("|||") if p]
        # Prefer entry that ends with a known file extension
        for p in parts:
            if any(p.lower().endswith(e) for e in EXTS):
                return p
        return parts[0] if parts else f"file_{row_idx+1}"
    except Exception:
        return f"file_{row_idx+1}"


def run(playwright: Playwright, password: str, doc_numbers: list, out_root: Path):
    # Exact login sequence from recording
    browser = playwright.chromium.launch(headless=False)
    context = browser.new_context(accept_downloads=True)
    page    = context.new_page()
    page.goto(AGILE_URL, wait_until="domcontentloaded", timeout=60_000)
    page.get_by_role("textbox", name="Username:").click()
    page.get_by_role("textbox", name="Username:").fill(USERNAME)
    page.get_by_role("textbox", name="Username:").press("Tab")
    page.get_by_role("textbox", name="Password:").fill(password)
    with page.expect_popup() as page1_info:
        page.get_by_role("textbox", name="Password:").press("Enter")
    page1 = page1_info.value
    page1.wait_for_load_state("domcontentloaded", timeout=30_000)
    print("Logged in.")

    for doc_number in doc_numbers:
        print(f"\n{'='*55}\nDocument: {doc_number}")
        out_dir = out_root / _sanitize(doc_number)
        out_dir.mkdir(parents=True, exist_ok=True)

        # QuickSearch (from recording)
        page1.locator("#QUICKSEARCH_STRING").click()
        page1.locator("#QUICKSEARCH_STRING").fill(doc_number)
        page1.get_by_role("link", name="Execute a Quick Search").click()
        page1.wait_for_load_state("domcontentloaded", timeout=20_000)
        time.sleep(3)

        # If a results list appeared, click the item link
        try:
            lnk = page1.locator(f"a:text-is('{doc_number}')").first
            if lnk.count() > 0 and lnk.is_visible():
                print(f"  Results list — clicking {doc_number}...")
                lnk.click(timeout=8_000)
                page1.wait_for_load_state("domcontentloaded", timeout=20_000)
                time.sleep(2)
        except Exception:
            pass

        # Click Attachments tab (from recording)
        page1.get_by_role("link", name="Attachments").click()
        print("  Clicked Attachments tab — waiting 10 s for GWT grid...")
        page1.wait_for_timeout(10_000)

        # ── Discover rows via JS: get tr:nth-child position + filename ──────
        # The recording used: page1.locator("tr:nth-child(6) > .GMPx1xx").click()
        # We reproduce that exact CSS selector dynamically for each row.
        row_data = page1.evaluate("""() => {
            const EXTS = ['.docx','.doc','.pdf','.xlsx','.xls',
                          '.ppt','.pptx','.zip','.txt','.csv','.xml','.msg'];
            const results = [];
            document.querySelectorAll('.GMPx1xx').forEach(cell => {
                const tr = cell.closest('tr');
                if (!tr || !tr.parentElement) return;
                // tr:nth-child is 1-based index among siblings
                const siblings = Array.from(tr.parentElement.children);
                const nth = siblings.indexOf(tr) + 1;
                // filename from sibling tds
                const tds = Array.from(tr.querySelectorAll('td'))
                    .map(td => td.innerText.trim()).filter(t => t.length > 0);
                const fn = tds.find(t => EXTS.some(e => t.toLowerCase().endsWith(e)))
                        || tds.find(t => t.includes('.'))
                        || tds[0] || '';
                results.push({nth, filename: fn});
            });
            return results;
        }""")

        print(f"  .GMPx1xx rows found: {len(row_data)}")
        if not row_data:
            print("  No attachment rows found.")
            continue

        for r in row_data:
            print(f"    [tr:nth-child({r['nth']})] {r['filename']}")

        # Skip .exe files entirely; priority order for the rest:
        #   0 = .docx / .doc
        #   1 = .pdf
        #   2 = .xls / .xlsx
        #   3 = .zip
        #   4 = everything else
        SKIP_EXTS = {".exe"}
        def _prio(r):
            fn = r["filename"].lower()
            if fn.endswith(".docx") or fn.endswith(".doc"):
                return 0
            if fn.endswith(".pdf"):
                return 1
            if fn.endswith(".xls") or fn.endswith(".xlsx"):
                return 2
            if fn.endswith(".zip"):
                return 3
            return 4
        ordered = sorted(
            [r for r in row_data
             if not any(r["filename"].lower().endswith(e) for e in SKIP_EXTS)],
            key=_prio
        )
        skipped = [r for r in row_data
                   if any(r["filename"].lower().endswith(e) for e in SKIP_EXTS)]
        for r in skipped:
            print(f"  Skipping (blocked type): {r['filename']}")

        for step, row in enumerate(ordered):
            nth  = row["nth"]
            name = row["filename"] or f"row_{nth}"
            print(f"\n  [{step+1}/{len(ordered)}] {name}  (tr:nth-child({nth}))")

            # Re-navigate for second+ files so GWT grid is fresh
            if step > 0:
                print("  Re-navigating...")
                page1.locator("#QUICKSEARCH_STRING").click()
                page1.locator("#QUICKSEARCH_STRING").fill(doc_number)
                page1.get_by_role("link", name="Execute a Quick Search").click()
                page1.wait_for_load_state("domcontentloaded", timeout=20_000)
                time.sleep(3)
                try:
                    lnk = page1.locator(f"a:text-is('{doc_number}')").first
                    if lnk.count() > 0 and lnk.is_visible():
                        lnk.click(timeout=8_000)
                        page1.wait_for_load_state("domcontentloaded", timeout=20_000)
                        time.sleep(2)
                except Exception:
                    pass
                page1.get_by_role("link", name="Attachments").click()
                page1.wait_for_timeout(10_000)

            # ── Click exactly as the recording: tr:nth-child(N) > .GMPx1xx ──
            css = f"tr:nth-child({nth}) > .GMPx1xx"
            print(f"    Clicking: {css}")
            page1.locator(css).click()
            time.sleep(0.8)

            # Download — from recording: expect_download() + click Get (NO popup)
            try:
                with page1.expect_download(timeout=120_000) as dl_info:
                    page1.get_by_role("link", name="Get", exact=True).click()
                download = dl_info.value
                fname = download.suggested_filename or _sanitize(name)
                dest  = out_dir / _sanitize(fname)
                download.save_as(str(dest))
                print(f"  Saved: {fname}  ->  {dest}")
            except Exception as e:
                print(f"  Download failed: {e}")
                traceback.print_exc()

            time.sleep(2)

    context.close()
    browser.close()


# ── Public API for import from app.py ────────────────────────────────────────
def _download_core(
    username: str,
    password: str,
    doc_numbers: list,
    out_root: Path,
    headless: bool = True,
    log_fn=None,
) -> dict:
    """Internal: runs sync_playwright directly. Call via download_attachments()."""
    # Playwright calls asyncio.new_event_loop() internally. On Windows that
    # defaults to SelectorEventLoop which cannot spawn subprocesses. Force
    # ProactorEventLoop via the policy BEFORE sync_playwright creates its loop.
    import sys as _sys
    if _sys.platform == "win32":
        import asyncio as _asyncio
        _asyncio.set_event_loop_policy(_asyncio.WindowsProactorEventLoopPolicy())

    results = {"saved": [], "skipped": [], "errors": [], "out_root": str(out_root)}

    def _log(msg):
        print(msg)
        if log_fn:
            log_fn(msg)

    SKIP_EXTS_SET = {".exe"}

    def _prio(r):
        fn = r["filename"].lower()
        if fn.endswith(".docx") or fn.endswith(".doc"): return 0
        if fn.endswith(".pdf"):                          return 1
        if fn.endswith(".xls") or fn.endswith(".xlsx"): return 2
        if fn.endswith(".zip"):                          return 3
        return 4

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=headless)
        context = browser.new_context(accept_downloads=True)
        page    = context.new_page()
        page.goto(AGILE_URL, wait_until="domcontentloaded", timeout=60_000)

        page.get_by_role("textbox", name="Username:").click()
        page.get_by_role("textbox", name="Username:").fill(username)
        page.get_by_role("textbox", name="Username:").press("Tab")
        page.get_by_role("textbox", name="Password:").fill(password)
        with page.expect_popup() as page1_info:
            page.get_by_role("textbox", name="Password:").press("Enter")
        page1 = page1_info.value
        page1.wait_for_load_state("domcontentloaded", timeout=60_000)
        _log("Logged in.")

        for doc_number in doc_numbers:
            _log(f"\n{'='*55}\nDocument: {doc_number}")
            out_dir = out_root / _sanitize(doc_number)
            out_dir.mkdir(parents=True, exist_ok=True)

            # QuickSearch — wait 7 s after search so GWT results fully render
            page1.locator("#QUICKSEARCH_STRING").click()
            page1.locator("#QUICKSEARCH_STRING").fill(doc_number)
            page1.get_by_role("link", name="Execute a Quick Search").click()
            page1.wait_for_load_state("domcontentloaded", timeout=60_000)
            time.sleep(7)

            try:
                lnk = page1.locator(f"a:text-is('{doc_number}')").first
                if lnk.count() > 0 and lnk.is_visible():
                    _log(f"  Results list found — clicking {doc_number}...")
                    lnk.click(timeout=15_000)
                    page1.wait_for_load_state("domcontentloaded", timeout=60_000)
                    time.sleep(5)  # wait for item page full GWT render
            except Exception:
                pass

            page1.get_by_role("link", name="Attachments").click()
            _log("  Clicked Attachments tab — waiting 12 s for GWT grid...")
            page1.wait_for_timeout(12_000)

            _JS_ROWS = """() => {
                const EXTS = ['.docx','.doc','.pdf','.xlsx','.xls',
                              '.ppt','.pptx','.zip','.txt','.csv','.xml','.msg'];
                const results = [];
                document.querySelectorAll('.GMPx1xx').forEach(cell => {
                    const tr = cell.closest('tr');
                    if (!tr || !tr.parentElement) return;
                    const siblings = Array.from(tr.parentElement.children);
                    const nth = siblings.indexOf(tr) + 1;
                    const tds = Array.from(tr.querySelectorAll('td'))
                        .map(td => td.innerText.trim()).filter(t => t.length > 0);
                    const fn = tds.find(t => EXTS.some(e => t.toLowerCase().endsWith(e)))
                            || tds.find(t => t.includes('.'))
                            || tds[0] || '';
                    results.push({nth, filename: fn});
                });
                return results;
            }"""

            row_data = page1.evaluate(_JS_ROWS)
            _log(f"  .GMPx1xx rows found: {len(row_data)}")

            # Retry once if GWT grid still loading
            if not row_data:
                _log("  Grid empty — waiting 10 s more and retrying...")
                page1.wait_for_timeout(10_000)
                row_data = page1.evaluate(_JS_ROWS)
                _log(f"  .GMPx1xx rows after retry: {len(row_data)}")

            if not row_data:
                _log("  No attachment rows found after retry.")
                results["errors"].append({"doc": doc_number, "msg": "No attachment rows found"})
                continue

            # Separate skip / sort
            for r in row_data:
                if any(r["filename"].lower().endswith(e) for e in SKIP_EXTS_SET):
                    _log(f"  Skipping (blocked type): {r['filename']}")
                    results["skipped"].append({"doc": doc_number, "file": r["filename"]})

            ordered = sorted(
                [r for r in row_data if not any(r["filename"].lower().endswith(e) for e in SKIP_EXTS_SET)],
                key=_prio
            )

            for step, row in enumerate(ordered):
                nth  = row["nth"]
                name = row["filename"] or f"row_{nth}"
                _log(f"\n  [{step+1}/{len(ordered)}] {name}  (tr:nth-child({nth}))")

                if step > 0:
                    _log("  Re-navigating...")
                    page1.locator("#QUICKSEARCH_STRING").click()
                    page1.locator("#QUICKSEARCH_STRING").fill(doc_number)
                    page1.get_by_role("link", name="Execute a Quick Search").click()
                    page1.wait_for_load_state("domcontentloaded", timeout=60_000)
                    time.sleep(7)
                    try:
                        lnk = page1.locator(f"a:text-is('{doc_number}')").first
                        if lnk.count() > 0 and lnk.is_visible():
                            lnk.click(timeout=15_000)
                            page1.wait_for_load_state("domcontentloaded", timeout=60_000)
                            time.sleep(5)
                    except Exception:
                        pass
                    page1.get_by_role("link", name="Attachments").click()
                    page1.wait_for_timeout(12_000)

                css = f"tr:nth-child({nth}) > .GMPx1xx"
                page1.locator(css).click()
                time.sleep(0.8)

                try:
                    with page1.expect_download(timeout=120_000) as dl_info:
                        page1.get_by_role("link", name="Get", exact=True).click()
                    download = dl_info.value
                    fname = download.suggested_filename or _sanitize(name)
                    dest  = out_dir / _sanitize(fname)
                    download.save_as(str(dest))
                    _log(f"  Saved: {fname}  ->  {dest}")
                    results["saved"].append({"doc": doc_number, "file": str(dest)})
                except Exception as e:
                    _log(f"  Download failed: {e}")
                    results["errors"].append({"doc": doc_number, "msg": str(e)})

                time.sleep(2)

        context.close()
        browser.close()

    return results


def download_attachments(
    username: str,
    password: str,
    doc_numbers: list,
    out_root: Path = None,
    headless: bool = True,
    log_fn=None,
) -> dict:
    """
    Download attachments from Agile PLM and return a results dict.

    Runs Playwright in a dedicated thread with its own event loop to avoid
    conflicts with Streamlit's asyncio event loop.

    Parameters
    ----------
    username   : Agile PLM username
    password   : Agile PLM password
    doc_numbers: List of document numbers, e.g. ["RE00087740"]
    out_root   : Where to save files (defaults to ~/Downloads/AgileDownloads)
    headless   : True for server deployment; False for desktop (shows browser)
    log_fn     : Optional callable(msg: str) for streaming log lines to the caller

    Returns
    -------
    {
        "saved":   [{"doc": "RE00087740", "file": "/path/to/file.docx"}, ...],
        "skipped": [{"doc": "RE00087740", "file": "secret.exe"}, ...],
        "errors":  [{"doc": "RE00087740", "msg": "..."}, ...],
        "out_root": "/path/to/AgileDownloads",
    }
    """
    if out_root is None:
        out_root = OUT_ROOT
    out_root = Path(out_root)
    out_root.mkdir(parents=True, exist_ok=True)

    import threading
    import asyncio

    _thread_exc = [None]
    _thread_result = [None]

    def _run_in_thread():
        # On Windows, SelectorEventLoop does not support subprocesses.
        # Playwright requires ProactorEventLoop to spawn the browser process.
        import sys as _sys
        if _sys.platform == "win32":
            loop = asyncio.ProactorEventLoop()
        else:
            loop = asyncio.new_event_loop()
        asyncio.set_event_loop(loop)
        try:
            _thread_result[0] = _download_core(
                username=username,
                password=password,
                doc_numbers=doc_numbers,
                out_root=out_root,
                headless=headless,
                log_fn=log_fn,
            )
        except Exception as exc:
            _thread_exc[0] = exc
        finally:
            loop.close()

    _t = threading.Thread(target=_run_in_thread, daemon=True)
    _t.start()
    _t.join()

    if _thread_exc[0] is not None:
        raise _thread_exc[0]
    return _thread_result[0]


def main():
    doc_numbers = [d.strip().upper() for d in sys.argv[1:] if d.strip()]
    if not doc_numbers:
        raw = input("Document number(s) (e.g. RE00087740): ").strip()
        doc_numbers = [d.upper() for d in raw.split() if d]
    if not doc_numbers:
        sys.exit("No document numbers provided.")
    password = os.environ.get("AGILE_PASSWORD") or getpass.getpass(
        f"Agile password for {USERNAME}: "
    )
    OUT_ROOT.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as pw:
        run(pw, password, doc_numbers, OUT_ROOT)

if __name__ == "__main__":
    main()
