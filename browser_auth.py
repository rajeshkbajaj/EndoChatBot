import hashlib
import hmac
import secrets
import sqlite3
import time
from contextlib import closing, contextmanager
from pathlib import Path
from urllib.parse import urlsplit

import streamlit as st


AUTH_DATABASE = Path(__file__).parent / ".cache" / "browser_auth.sqlite3"
REMEMBER_SECONDS = 7 * 24 * 60 * 60


@contextmanager
def auth_connection(database):
    database = Path(database)
    database.parent.mkdir(parents=True, exist_ok=True)
    with closing(sqlite3.connect(database)) as connection, connection:
        connection.execute("CREATE TABLE IF NOT EXISTS settings (name TEXT PRIMARY KEY, value TEXT NOT NULL)")
        connection.execute("CREATE TABLE IF NOT EXISTS sessions (token_hash TEXT PRIMARY KEY, password_tag TEXT NOT NULL, expires REAL NOT NULL)")
        connection.execute("INSERT OR IGNORE INTO settings VALUES ('binding_key', ?)", (secrets.token_hex(32),))
        yield connection


def password_tag(connection, password):
    key = connection.execute("SELECT value FROM settings WHERE name = 'binding_key'").fetchone()[0]
    return hmac.new(bytes.fromhex(key), password.encode(), hashlib.sha256).hexdigest()


def issue_browser_token(password, database=AUTH_DATABASE, now=None):
    if not password:
        raise ValueError("A configured access password is required.")
    now = time.time() if now is None else now
    token = secrets.token_urlsafe(32)
    expires = now + REMEMBER_SECONDS
    with auth_connection(database) as connection:
        connection.execute("DELETE FROM sessions WHERE expires <= ?", (now,))
        connection.execute("INSERT INTO sessions VALUES (?, ?, ?)",
                           (hashlib.sha256(token.encode()).hexdigest(), password_tag(connection, password), expires))
    return {"token": token, "expires": expires}


def verify_browser_token(token, password, database=AUTH_DATABASE, now=None):
    if not password or not isinstance(token, str) or len(token) != 43 or not Path(database).exists():
        return False
    now = time.time() if now is None else now
    with auth_connection(database) as connection:
        row = connection.execute("SELECT password_tag, expires FROM sessions WHERE token_hash = ?",
                                 (hashlib.sha256(token.encode()).hexdigest(),)).fetchone()
        return bool(row and row[1] > now and hmac.compare_digest(row[0], password_tag(connection, password)))


def revoke_browser_token(token, database=AUTH_DATABASE):
    if not isinstance(token, str) or not token or not Path(database).exists():
        return
    with auth_connection(database) as connection:
        connection.execute("DELETE FROM sessions WHERE token_hash = ?", (hashlib.sha256(token.encode()).hexdigest(),))


def remember_allowed(url):
    parsed = urlsplit(url)
    return parsed.scheme == "https" or (parsed.scheme == "http" and parsed.hostname in ("localhost", "127.0.0.1", "::1"))


_COOKIE_JS = """
export default function(component) {
    const {parentElement, data, setStateValue} = component;
    if (parentElement.__nexusAuthCommand === data.id) return;
    parentElement.__nexusAuthCommand = data.id;
    const read = () => {
        const prefix = data.cookieName + "=";
        const match = document.cookie.split(";").map(item => item.trim()).find(item => item.startsWith(prefix));
        return match ? decodeURIComponent(match.slice(prefix.length)) : "";
    };
    let success = true;
    let token = "";
    try {
        const secure = location.protocol === "https:";
        const local = ["localhost", "127.0.0.1", "[::1]", "::1"].includes(location.hostname);
        if (data.command === "write") {
            if ((!secure && !local) || !/^[A-Za-z0-9_-]{43}$/.test(data.token)) throw new Error("Unsafe browser storage");
            document.cookie = data.cookieName + "=" + encodeURIComponent(data.token) + "; Max-Age=" + data.maxAge + "; Path=/; SameSite=Strict" + (secure ? "; Secure" : "");
            success = read() === data.token;
        } else if (data.command === "clear") {
            document.cookie = data.cookieName + "=; Max-Age=0; Path=/; SameSite=Strict" + (secure ? "; Secure" : "");
        }
        token = read();
    } catch (error) {
        success = false;
    }
    setStateValue("cookie_result", {id: data.id, token, success});
}
"""

_cookie_bridge = st.components.v2.component("nexus_remembered_browser", html="<span hidden></span>", js=_COOKIE_JS)


def cookie_command(command, **values):
    return {"id": secrets.token_hex(12), "command": command, "cookieName": "nexus_browser_session", **values}


def render_access_control(password, database=AUTH_DATABASE):
    if not password:
        return True
    binding = hashlib.sha256(password.encode()).hexdigest()
    if st.session_state.get("_browser_auth_binding") != binding:
        st.session_state.authenticated = False
    allowed = remember_allowed(st.context.url)
    command = st.session_state.setdefault("_browser_auth_command", cookie_command("read"))
    namespace = hashlib.sha256(str(Path(database).resolve()).encode()).hexdigest()[:12]
    bridge_command = {**command, "cookieName": f"nexus_browser_session_{namespace}"}
    bridge = _cookie_bridge(data=bridge_command, key="nexus_browser_auth", on_cookie_result_change=lambda: None)
    result = bridge.get("cookie_result") or {}
    ready = result.get("id") == command["id"]
    if ready and command["command"] == "read" and not st.session_state.get("authenticated") and allowed:
        token = result.get("token", "")
        try:
            if verify_browser_token(token, password, database):
                st.session_state.authenticated = True
                st.session_state["_browser_auth_binding"] = binding
                st.session_state["_browser_auth_token"] = token
        except sqlite3.Error:
            st.warning("Remembered-browser storage is unavailable. Sign in with the access password.")
    if st.session_state.get("authenticated"):
        if st.session_state.get("_browser_auth_wait"):
            if not ready:
                st.info("Saving remembered browser...")
                return False
            st.session_state.pop("_browser_auth_wait", None)
            if not result.get("success"):
                revoke_browser_token(st.session_state.pop("_browser_auth_token", None), database)
                st.warning("Browser storage is blocked. You are signed in for this session only.")
        if st.session_state.get("_browser_auth_notice"):
            st.warning(st.session_state["_browser_auth_notice"])
        if st.button("Sign out", key="nexus_sign_out", icon=":material/logout:",
                     help="Revoke this browser's remembered login and clear this session's unsaved contents. Saved review records remain."):
            revoke_browser_token(st.session_state.get("_browser_auth_token"), database)
            st.session_state.clear()
            st.session_state["_browser_auth_command"] = cookie_command("clear")
            st.rerun()
        return True
    st.header("Access Required")
    with st.form("nexus_access_login", clear_on_submit=True):
        typed = st.text_input("Enter access password", type="password", autocomplete="current-password", key="_login_pwd")
        remember = st.checkbox("Remember this browser for 7 days", value=False, disabled=not allowed,
                               help="Use only on your own trusted computer. Saves a revocable login token, never your password. Sign out to remove it. Requires localhost or HTTPS.")
        submitted = st.form_submit_button("Login")
    if submitted:
        if hmac.compare_digest(typed.encode(), password.encode()):
            st.session_state.authenticated = True
            st.session_state["_browser_auth_binding"] = binding
            if remember and allowed:
                try:
                    issued = issue_browser_token(password, database)
                    st.session_state["_browser_auth_token"] = issued["token"]
                    st.session_state["_browser_auth_command"] = cookie_command("write", token=issued["token"], maxAge=REMEMBER_SECONDS)
                    st.session_state["_browser_auth_wait"] = True
                except sqlite3.Error:
                    st.session_state["_browser_auth_command"] = cookie_command("read")
                    st.session_state["_browser_auth_notice"] = "Remembered-browser storage is unavailable. You are signed in for this session only."
            st.rerun()
        else:
            st.error("Incorrect password.")
    return False