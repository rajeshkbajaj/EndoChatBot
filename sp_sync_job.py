"""
sp_sync_job.py
==============
Scheduled SharePoint → Local Folder Sync
Runs daily (e.g. 6:00 AM via Windows Task Scheduler) to keep a local mirror
of a SharePoint document library up to date.

HOW IT WORKS
------------
1.  Authenticates to Microsoft Graph API using MSAL.
    First run:  "device code" flow — opens a browser once, you log in, token is saved.
    All later runs (including the 6 AM scheduled job): uses the CACHED token silently.
    No browser, no Selenium, no cookies.

2.  Lists all files in the configured SharePoint folder (recursive).
3.  Compares remote last-modified timestamps with local files.
4.  Downloads only new or changed files.
5.  Optionally deletes local files that were removed from SharePoint.
6.  Writes a timestamped log to  logs/sp_sync_YYYYMMDD.log

FIRST-TIME SETUP (do this once, before scheduling)
----------------------------------------------------
1.  Ask your IT/Azure admin to register an Azure AD App:
        Name:          EndoscopyChatBot-SPSync
        Platform:      Mobile and desktop → redirect URI: http://localhost
        API Permission: Microsoft Graph → Sites.Read.All (Delegated)
        Click "Grant admin consent"
    They give you:  CLIENT_ID  and  TENANT_ID

2.  Edit your .env file and add:
        SP_SYNC_CLIENT_ID=<paste client id>
        SP_SYNC_TENANT_ID=<paste tenant id>
        SP_SYNC_SITE_URL=https://medtronic.sharepoint.com/sites/YourSiteName
        SP_SYNC_FOLDER=Shared Documents/YourFolderName
        SP_SYNC_LOCAL_DIR=C:/Users/rajesh.bajaj/Desktop/SP_Sync_Cache
        SP_SYNC_DELETE_REMOVED=false

3.  Run this script ONCE manually from a terminal:
        python sp_sync_job.py
    It will print a URL + code — open the URL in your browser, enter the code,
    log in with your Medtronic account.  Token is saved to .sp_token_cache.bin.

4.  All future runs (the 6 AM job) use the saved token silently — no browser needed.

Run:  python sp_sync_job.py
"""

import os
import sys
import json
import hashlib
import logging
import argparse
from datetime import datetime, timezone
from pathlib import Path

import requests
from dotenv import load_dotenv

# ── Optional msal import with friendly error ──────────────────────────────────
try:
    import msal
except ImportError:
    print(
        "\n[ERROR] 'msal' not installed.\n"
        "Run:  pip install msal\n"
        "Then re-run this script.\n"
    )
    sys.exit(1)

# ── Config ────────────────────────────────────────────────────────────────────
load_dotenv(dotenv_path=Path(__file__).parent / ".env")

CLIENT_ID       = os.getenv("SP_SYNC_CLIENT_ID", "")
TENANT_ID       = os.getenv("SP_SYNC_TENANT_ID", "organizations")
SITE_URL        = os.getenv("SP_SYNC_SITE_URL", "").rstrip("/")
FOLDER_PATH     = os.getenv("SP_SYNC_FOLDER", "Shared Documents")
LOCAL_DIR       = Path(os.getenv("SP_SYNC_LOCAL_DIR",
                    str(Path.home() / "Desktop" / "SP_Sync_Cache")))
DELETE_REMOVED  = os.getenv("SP_SYNC_DELETE_REMOVED", "false").lower() == "true"

TOKEN_CACHE_FILE = Path(__file__).parent / ".sp_token_cache.bin"
LOG_DIR          = Path(__file__).parent / "logs"

SUPPORTED_EXTENSIONS = {
    ".pdf", ".docx", ".doc", ".xlsx", ".xls", ".pptx", ".ppt",
    ".txt", ".csv", ".py", ".json", ".xml",
}

GRAPH_SCOPES = ["https://graph.microsoft.com/Sites.Read.All"]

# ── Logging ───────────────────────────────────────────────────────────────────
LOG_DIR.mkdir(parents=True, exist_ok=True)
_log_file = LOG_DIR / f"sp_sync_{datetime.now().strftime('%Y%m%d')}.log"

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    handlers=[
        logging.FileHandler(_log_file, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger("sp_sync")


# ══════════════════════════════════════════════════════════════════════════════
# AUTH
# ══════════════════════════════════════════════════════════════════════════════

def _load_token_cache() -> msal.SerializableTokenCache:
    cache = msal.SerializableTokenCache()
    if TOKEN_CACHE_FILE.exists():
        cache.deserialize(TOKEN_CACHE_FILE.read_text(encoding="utf-8"))
    return cache


def _save_token_cache(cache: msal.SerializableTokenCache):
    if cache.has_state_changed:
        TOKEN_CACHE_FILE.write_text(cache.serialize(), encoding="utf-8")


def get_access_token() -> str:
    """
    Return a valid Graph API access token.
    - Silent if cached token exists.
    - Device-code interactive on first run (one-time browser login).
    """
    if not CLIENT_ID:
        log.error(
            "SP_SYNC_CLIENT_ID is not set in .env\n"
            "Read the FIRST-TIME SETUP section at the top of sp_sync_job.py"
        )
        sys.exit(1)

    cache = _load_token_cache()
    authority = f"https://login.microsoftonline.com/{TENANT_ID}"
    app = msal.PublicClientApplication(CLIENT_ID, authority=authority, token_cache=cache)

    # Try silent first
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(GRAPH_SCOPES, account=accounts[0])
        if result and "access_token" in result:
            _save_token_cache(cache)
            log.info("Auth: token refreshed silently.")
            return result["access_token"]

    # First time or token expired — device code flow
    log.info("Auth: no cached token found — starting device code flow (one-time browser login).")
    flow = app.initiate_device_flow(scopes=GRAPH_SCOPES)
    if "user_code" not in flow:
        log.error("Device flow failed: %s", json.dumps(flow, indent=2))
        sys.exit(1)

    print("\n" + "=" * 70)
    print("FIRST-TIME LOGIN REQUIRED (only once)")
    print("=" * 70)
    print(flow["message"])
    print("=" * 70 + "\n")

    result = app.acquire_token_by_device_flow(flow)
    if "access_token" not in result:
        log.error("Auth failed: %s", result.get("error_description", result))
        sys.exit(1)

    _save_token_cache(cache)
    log.info("Auth: login successful — token cached for future runs.")
    return result["access_token"]


# ══════════════════════════════════════════════════════════════════════════════
# GRAPH API HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def _graph_get(token: str, url: str) -> dict:
    """GET a Graph API endpoint; raise on error."""
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/json"}
    resp = requests.get(url, headers=headers, timeout=60, verify=False)
    if resp.status_code != 200:
        raise RuntimeError(f"Graph API {resp.status_code}: {url}\n{resp.text[:400]}")
    return resp.json()


def _graph_download(token: str, url: str) -> bytes:
    """Download a file's raw bytes from Graph API."""
    headers = {"Authorization": f"Bearer {token}"}
    resp = requests.get(url, headers=headers, timeout=120, stream=True, verify=False)
    resp.raise_for_status()
    return resp.content


def resolve_site_id(token: str, site_url: str) -> str:
    """Convert a SharePoint site URL to a Graph site-id."""
    from urllib.parse import urlparse
    parsed = urlparse(site_url)
    host   = parsed.netloc                          # medtronic.sharepoint.com
    path   = parsed.path.rstrip("/")                # /sites/ManoscanProduct
    url    = f"https://graph.microsoft.com/v1.0/sites/{host}:{path}"
    data   = _graph_get(token, url)
    site_id = data.get("id", "")
    log.info("Resolved site id: %s", site_id)
    return site_id


def resolve_drive_id(token: str, site_id: str) -> str:
    """Get the default document library drive id for the site."""
    url  = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drive"
    data = _graph_get(token, url)
    drive_id = data["id"]
    log.info("Resolved drive id: %s", drive_id)
    return drive_id


def list_remote_files(token: str, drive_id: str, folder_path: str) -> list[dict]:
    """
    Recursively list all supported files under folder_path.
    Returns list of dicts: {name, remote_path, download_url, last_modified}
    """
    # Resolve folder item
    if folder_path.strip("/") in ("", "root", "Shared Documents"):
        base_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root"
    else:
        encoded = folder_path.replace(" ", "%20")
        base_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:/{encoded}"

    results = []
    _recurse_folder(token, drive_id, base_url, "/", results)
    return results


def _recurse_folder(token, drive_id, folder_api_url, rel_prefix, results):
    """Recursively walk a drive folder via Graph API."""
    children_url = folder_api_url.rstrip("/") + "/children"
    data = _graph_get(token, children_url)
    items = data.get("value", [])

    # Handle paging
    next_link = data.get("@odata.nextLink")
    while next_link:
        more = _graph_get(token, next_link)
        items.extend(more.get("value", []))
        next_link = more.get("@odata.nextLink")

    for item in items:
        name = item.get("name", "")
        if "folder" in item:
            child_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item['id']}"
            _recurse_folder(token, drive_id, child_url, f"{rel_prefix}{name}/", results)
        elif "file" in item:
            ext = Path(name).suffix.lower()
            if ext not in SUPPORTED_EXTENSIONS:
                continue
            last_mod_str = item.get("lastModifiedDateTime", "")
            try:
                last_mod = datetime.fromisoformat(last_mod_str.replace("Z", "+00:00"))
            except ValueError:
                last_mod = datetime.now(timezone.utc)
            results.append({
                "name":          name,
                "remote_path":   f"{rel_prefix}{name}",
                "item_id":       item["id"],
                "drive_id":      drive_id,
                "last_modified": last_mod,
                "size":          item.get("size", 0),
            })


# ══════════════════════════════════════════════════════════════════════════════
# SYNC LOGIC
# ══════════════════════════════════════════════════════════════════════════════

def _local_path(remote_rel: str) -> Path:
    """Map a remote relative path to a local absolute path."""
    # remote_rel starts with "/" — strip it
    rel = remote_rel.lstrip("/")
    return LOCAL_DIR / rel


def _needs_download(local: Path, remote_mtime: datetime) -> bool:
    """Return True if the local file is missing or older than remote."""
    if not local.exists():
        return True
    local_mtime = datetime.fromtimestamp(local.stat().st_mtime, tz=timezone.utc)
    return remote_mtime > local_mtime


def sync_files(token: str, remote_files: list[dict]) -> dict:
    """Download new/changed files.  Returns summary counters."""
    stats = {"downloaded": 0, "skipped": 0, "failed": 0, "deleted": 0}
    LOCAL_DIR.mkdir(parents=True, exist_ok=True)

    remote_local_paths = set()

    for item in remote_files:
        local = _local_path(item["remote_path"])
        remote_local_paths.add(local)

        if not _needs_download(local, item["last_modified"]):
            log.debug("  SKIP  %s  (up to date)", item["remote_path"])
            stats["skipped"] += 1
            continue

        # Download via Graph
        download_url = (
            f"https://graph.microsoft.com/v1.0/drives/{item['drive_id']}"
            f"/items/{item['item_id']}/content"
        )
        try:
            log.info("  DOWN  %s  (%d KB)", item["remote_path"], item["size"] // 1024 + 1)
            data = _graph_download(token, download_url)
            local.parent.mkdir(parents=True, exist_ok=True)
            local.write_bytes(data)
            # Set mtime to match remote so future runs detect correctly
            mtime_ts = item["last_modified"].timestamp()
            os.utime(local, (mtime_ts, mtime_ts))
            stats["downloaded"] += 1
        except Exception as exc:
            log.error("  FAIL  %s  —  %s", item["remote_path"], exc)
            stats["failed"] += 1

    # Optionally delete local files removed from SharePoint
    if DELETE_REMOVED:
        for local_file in LOCAL_DIR.rglob("*"):
            if local_file.is_file() and local_file not in remote_local_paths:
                log.info("  DEL   %s  (removed from SharePoint)", local_file.relative_to(LOCAL_DIR))
                local_file.unlink()
                stats["deleted"] += 1

    return stats


# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(description="Sync a SharePoint folder to a local directory.")
    parser.add_argument("--dry-run", action="store_true",
                        help="List what would be downloaded without downloading.")
    args = parser.parse_args()

    log.info("=" * 60)
    log.info("SharePoint Sync Job — %s", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    log.info("  Site:         %s", SITE_URL or "(not set)")
    log.info("  Remote folder: %s", FOLDER_PATH)
    log.info("  Local dir:    %s", LOCAL_DIR)
    log.info("  Delete removed: %s", DELETE_REMOVED)
    log.info("=" * 60)

    if not SITE_URL:
        log.error(
            "SP_SYNC_SITE_URL is not set in .env\n"
            "Add:  SP_SYNC_SITE_URL=https://medtronic.sharepoint.com/sites/YourSite"
        )
        sys.exit(1)

    # Authenticate
    token = get_access_token()

    # Resolve site + drive
    site_id  = resolve_site_id(token, SITE_URL)
    drive_id = resolve_drive_id(token, site_id)

    # List remote files
    log.info("Listing remote files in: %s", FOLDER_PATH)
    remote_files = list_remote_files(token, drive_id, FOLDER_PATH)
    log.info("Found %d supported files remotely.", len(remote_files))

    if args.dry_run:
        log.info("[DRY RUN] Files that would be downloaded:")
        for item in remote_files:
            local = _local_path(item["remote_path"])
            action = "NEW" if not local.exists() else (
                "UPDATE" if _needs_download(local, item["last_modified"]) else "skip"
            )
            log.info("  [%s]  %s", action, item["remote_path"])
        return

    # Sync
    stats = sync_files(token, remote_files)

    log.info("─" * 60)
    log.info("Sync complete.")
    log.info("  Downloaded : %d", stats["downloaded"])
    log.info("  Skipped    : %d  (already up to date)", stats["skipped"])
    log.info("  Failed     : %d", stats["failed"])
    log.info("  Deleted    : %d", stats["deleted"])
    log.info("Local folder: %s", LOCAL_DIR)
    log.info("=" * 60)

    if stats["failed"] > 0:
        sys.exit(1)   # non-zero exit lets Task Scheduler know something failed


if __name__ == "__main__":
    main()
