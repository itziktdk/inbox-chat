"""
Tiny local backend for the inbox-chat app.

- Serves static files from this folder
- POST /api/mark-read  { "id": "...", "isRead": true } -> calls Graph PATCH /me/messages/{id}
- POST /api/refresh   -> re-fetches the last 30 days from Graph and rewrites inbox-data.json
- POST /api/sign-out  -> clears the cached MSAL token

Auth: MSAL device-code flow on first call, cached to ~/.cache/inbox-app-token.json
Client ID is "Microsoft Graph Command Line Tools" (14d82eec...) -- multi-tenant, well-known,
already consented in most enterprise tenants.
"""
import os, json, threading, time
from pathlib import Path
from datetime import datetime, timezone, timedelta

import msal
import requests
from flask import Flask, request, jsonify, send_from_directory

CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"  # Microsoft Graph Command Line Tools
AUTHORITY = "https://login.microsoftonline.com/common"
SCOPES = ["Mail.ReadWrite"]
CACHE_PATH = Path.home() / ".cache" / "inbox-app-token.json"
CACHE_PATH.parent.mkdir(parents=True, exist_ok=True)
HERE = Path(__file__).resolve().parent
DATA_PATH = HERE / "inbox-data.json"

# ---- BYO token (no app registration needed) ----
BYO_TOKEN_PATH = Path.home() / ".cache" / "inbox-app-byotoken.json"
def _byo_save(token: str, expires_iso: str | None = None, source: str = "paste"):
    BYO_TOKEN_PATH.write_text(json.dumps({"token": token, "expires": expires_iso, "source": source}), encoding="utf-8")
def _byo_load():
    if not BYO_TOKEN_PATH.exists(): return None
    try: return json.loads(BYO_TOKEN_PATH.read_text(encoding="utf-8"))
    except Exception: return None
def _byo_clear():
    if BYO_TOKEN_PATH.exists(): BYO_TOKEN_PATH.unlink()

def _try_az_cli_token():
    """Try to get a Graph token via Azure CLI's existing SSO. Returns (token, expires_iso) or (None, None)."""
    import subprocess, shutil
    az = shutil.which("az")
    if not az: return None, None
    try:
        out = subprocess.run(
            [az, "account", "get-access-token", "--resource", "https://graph.microsoft.com", "-o", "json"],
            capture_output=True, text=True, timeout=15
        )
        if out.returncode != 0: return None, None
        d = json.loads(out.stdout)
        return d.get("accessToken"), d.get("expiresOn")
    except Exception:
        return None, None

def _try_msgraph_ps_token():
    """Try to get a Graph token via Microsoft.Graph PowerShell if user has connected."""
    import subprocess, shutil
    pwsh = shutil.which("pwsh") or shutil.which("powershell")
    if not pwsh: return None, None
    try:
        out = subprocess.run(
            [pwsh, "-NoProfile", "-Command",
             "try { (Get-MgContext).AccessToken } catch { '' }"],
            capture_output=True, text=True, timeout=15
        )
        tok = (out.stdout or "").strip()
        return (tok, None) if tok and tok.count(".") == 2 else (None, None)
    except Exception:
        return None, None



# Status the browser can poll while a device-code flow is in progress
device_state = {"prompt": None}

def _load_cache():
    cache = msal.SerializableTokenCache()
    if CACHE_PATH.exists():
        cache.deserialize(CACHE_PATH.read_text(encoding="utf-8"))
    return cache

def _save_cache(cache):
    if cache.has_state_changed:
        CACHE_PATH.write_text(cache.serialize(), encoding="utf-8")

def _app():
    return msal.PublicClientApplication(
        CLIENT_ID, authority=AUTHORITY, token_cache=_load_cache()
    )

def _silent_token():
    app = _app()
    accounts = app.get_accounts()
    if not accounts:
        return None, app
    result = app.acquire_token_silent(SCOPES, account=accounts[0])
    _save_cache(app.token_cache)
    return (result.get("access_token") if result else None), app

def _device_flow_token():
    app = _app()
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        return None, flow
    device_state["prompt"] = {
        "user_code": flow["user_code"],
        "verification_uri": flow["verification_uri"],
        "message": flow["message"],
        "expires_at": time.time() + flow["expires_in"],
    }
    # Print prominently in the server terminal too
    print("\n" + "=" * 60, flush=True)
    print(flow["message"], flush=True)
    print("=" * 60 + "\n", flush=True)
    result = app.acquire_token_by_device_flow(flow)
    device_state["prompt"] = None
    _save_cache(app.token_cache)
    return result.get("access_token"), result

def get_token():
    # 1. BYO token (manual paste) — try first since it's an explicit user choice
    byo = _byo_load()
    if byo and byo.get("token"):
        return byo["token"], None
    # 2. Azure CLI SSO
    tok, _ = _try_az_cli_token()
    if tok: return tok, None
    # 3. Microsoft.Graph PowerShell
    tok, _ = _try_msgraph_ps_token()
    if tok: return tok, None
    # 4. MSAL device-code (the original path)
    token, _ = _silent_token()
    if token:
        return token, None
    token, err = _device_flow_token()
    if token:
        return token, None
    return None, err

def _probe_byo():
    """Return what auth sources are currently available without performing any action."""
    import shutil
    byo = _byo_load()
    return {
        "byo": {
            "configured": bool(byo and byo.get("token")),
            "source": (byo or {}).get("source"),
            "expires": (byo or {}).get("expires"),
        },
        "azCli": {"installed": bool(shutil.which("az"))},
        "msgraphPs": {"installed": bool(shutil.which("pwsh") or shutil.which("powershell"))},
        "msal": {"signedIn": bool(_app().get_accounts())},
    }

# ---------------- Flask ----------------
app = Flask(__name__, static_folder=str(HERE), static_url_path="")

@app.route("/")
def root():
    return send_from_directory(str(HERE), "inbox-chat.html")

@app.route("/<path:p>")
def static_proxy(p):
    return send_from_directory(str(HERE), p)

@app.route("/api/auth-status", methods=["GET"])
def auth_status():
    a = _app()
    accounts = a.get_accounts()
    sources = _probe_byo()
    response = {"signedIn": bool(accounts), "sources": sources}
    if accounts:
        response["account"] = accounts[0].get("username")
    elif sources["byo"]["configured"]:
        response["signedIn"] = True
        response["account"] = "(BYO token)"
    elif sources["azCli"]["installed"]:
        tok, _ = _try_az_cli_token()
        if tok:
            response["signedIn"] = True
            response["account"] = "(Azure CLI SSO)"
    response["prompt"] = device_state["prompt"]
    return jsonify(response)

@app.route("/api/byo-token", methods=["POST"])
def byo_token_set():
    body = request.get_json(silent=True) or {}
    tok = (body.get("token") or "").strip()
    # Strip "Bearer " prefix if pasted
    if tok.lower().startswith("bearer "):
        tok = tok[7:].strip()
    if tok.count(".") != 2:
        return jsonify({"error": "Not a valid JWT (expected 3 dot-separated parts)"}), 400
    # Verify against Graph
    r = requests.get("https://graph.microsoft.com/v1.0/me",
                     headers={"Authorization": f"Bearer {tok}"}, timeout=20)
    if not r.ok:
        return jsonify({"error": "Graph rejected token", "status": r.status_code, "body": r.text[:300]}), 401
    _byo_save(tok, source=body.get("source") or "paste")
    me = r.json()
    return jsonify({"ok": True, "user": me.get("userPrincipalName") or me.get("mail")})

@app.route("/api/byo-token", methods=["DELETE"])
def byo_token_clear():
    _byo_clear()
    return jsonify({"ok": True})

@app.route("/api/sign-in", methods=["POST"])
def sign_in():
    # Kick off device flow in a background thread, return the prompt immediately
    def _run():
        try:
            _device_flow_token()
        except Exception as e:
            print("Sign-in error:", e, flush=True)
    threading.Thread(target=_run, daemon=True).start()
    # Wait briefly for the prompt to populate
    for _ in range(30):
        if device_state["prompt"]:
            return jsonify({"started": True, "prompt": device_state["prompt"]})
        time.sleep(0.1)
    return jsonify({"started": True, "prompt": None})

@app.route("/api/sign-out", methods=["POST"])
def sign_out():
    if CACHE_PATH.exists():
        CACHE_PATH.unlink()
    return jsonify({"ok": True})

@app.route("/api/local-mark", methods=["POST"])
def local_mark():
    """Mark messages read/unread in the local JSON cache only (no Graph call).
    Used when the user has integration disabled."""
    body = request.get_json(silent=True) or {}
    ids = body.get("ids") or ([body.get("id")] if body.get("id") else [])
    is_read = bool(body.get("isRead", True))
    if not ids:
        return jsonify({"error": "no ids"}), 400
    try:
        data = json.loads(DATA_PATH.read_text(encoding="utf-8")) if DATA_PATH.exists() else {"emails": []}
        emails = data.get("emails", data) if isinstance(data, dict) else data
        id_set = set(ids)
        count = 0
        for e in emails:
            if e.get("id") in id_set:
                e["isRead"] = is_read
                count += 1
        if isinstance(data, dict): data["emails"] = emails
        else: data = emails
        DATA_PATH.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
        return jsonify({"ok": True, "updated": count})
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/mark-read", methods=["POST"])
def mark_read():
    body = request.get_json(silent=True) or {}
    msg_ids = body.get("ids") or ([body.get("id")] if body.get("id") else [])
    is_read = bool(body.get("isRead", True))
    if not msg_ids:
        return jsonify({"error": "no ids"}), 400

    token, err = get_token()
    if not token:
        return jsonify({"error": "auth failed", "detail": str(err)}), 401

    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    results = []
    for mid in msg_ids:
        url = f"https://graph.microsoft.com/v1.0/me/messages/{mid}"
        r = requests.patch(url, headers=headers, json={"isRead": is_read}, timeout=20)
        results.append({"id": mid, "status": r.status_code, "ok": r.ok})

    # Also update the local data file so the UI stays in sync after refresh
    try:
        if DATA_PATH.exists():
            data = json.loads(DATA_PATH.read_text(encoding="utf-8"))
            emails = data.get("emails", data) if isinstance(data, dict) else data
            id_set = set(msg_ids)
            for e in emails:
                if e.get("id") in id_set:
                    e["isRead"] = is_read
            if isinstance(data, dict):
                data["emails"] = emails
            else:
                data = emails
            DATA_PATH.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    except Exception as e:
        print("Warning: failed to update local cache:", e, flush=True)

    return jsonify({"results": results, "ok": all(r["ok"] for r in results)})

@app.route("/api/refresh", methods=["POST"])
def refresh():
    token, err = get_token()
    if not token:
        return jsonify({"error": "auth failed", "detail": str(err)}), 401

    headers = {"Authorization": f"Bearer {token}"}
    start = (datetime.now(timezone.utc) - timedelta(days=30)).strftime("%Y-%m-%dT%H:%M:%SZ")
    select = "id,conversationId,subject,from,receivedDateTime,bodyPreview,hasAttachments,importance,webLink,isRead"
    url = (
        "https://graph.microsoft.com/v1.0/me/mailFolders/Inbox/messages"
        f"?$select={select}&$filter=receivedDateTime ge {start}&$orderby=receivedDateTime desc&$top=100"
    )
    emails = []
    seen = set()
    pages = 0
    while url and pages < 8:
        r = requests.get(url, headers=headers, timeout=30)
        if not r.ok:
            return jsonify({"error": "graph error", "status": r.status_code, "body": r.text[:500]}), r.status_code
        page = r.json()
        for m in page.get("value", []):
            if m["id"] in seen:
                continue
            seen.add(m["id"])
            preview = (m.get("bodyPreview") or "").replace("\r", " ").replace("\n", " ")[:220]
            emails.append({
                "id": m["id"],
                "conversationId": m.get("conversationId"),
                "subject": m.get("subject"),
                "from": (m.get("from") or {}).get("emailAddress", {}).get("address"),
                "date": m.get("receivedDateTime"),
                "isRead": m.get("isRead"),
                "hasAttachments": m.get("hasAttachments"),
                "importance": m.get("importance"),
                "webLink": m.get("webLink"),
                "preview": preview,
            })
        url = page.get("@odata.nextLink")
        pages += 1

    payload = {"refreshedAt": datetime.now(timezone.utc).isoformat(), "count": len(emails), "emails": emails}
    DATA_PATH.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    return jsonify({"ok": True, "count": len(emails)})

if __name__ == "__main__":
    print(f"Inbox app serving on http://localhost:8765  (folder: {HERE})", flush=True)
    app.run(host="127.0.0.1", port=8765, threaded=True)

