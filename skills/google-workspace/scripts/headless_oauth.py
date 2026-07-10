#!/usr/bin/env python3
"""Headless (SSH/Tailscale) OAuth re-auth for Google Workspace credentials.

Google desktop OAuth clients only allow `http://localhost:<port>` redirect
URIs, which breaks on a headless box: the consent happens in a browser on
YOUR laptop/phone, so the redirect lands on *its* localhost and dies. This
script closes that gap without any copy/paste of codes:

1. Binds 0.0.0.0:<port> on this box (reachable over the tailnet at
   http://pop-os.tail6e4976.ts.net:<port>/).
2. Prints the Google consent URL — open it on any device on the tailnet.
3. After consent, the browser lands on a dead http://localhost:<port>/?code=…
   page. In the address bar, replace `localhost` with the tailnet hostname
   and hit Enter — the SAME full URL, one word changed. (Or skip that step
   entirely by SSHing with `-L <port>:localhost:<port>`, in which case the
   redirect just works.)
4. The listener exchanges the code, saves refreshed credentials to BOTH
   credential paths (~/.hermes/credentials/ and ~/.hermes/skills/credentials/),
   and verifies with a live Drive API call.

Usage:
    python3 ~/.hermes/skills/google-workspace/scripts/headless_oauth.py [--port 8767]

Stdlib only. Never prints the client secret, code, or tokens.
"""

from __future__ import annotations

import argparse
import json
import pathlib
import secrets
import socket
import sys
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timezone
from http.server import BaseHTTPRequestHandler, HTTPServer

SKILL_DIR = pathlib.Path("~/.hermes/skills/google-workspace").expanduser()
OAUTH_CLIENT_FILE = SKILL_DIR / ".oauth-client.json"
CRED_PATHS = [
    pathlib.Path("~/.hermes/credentials/google-workspace-oauth.json").expanduser(),
    pathlib.Path("~/.hermes/skills/credentials/google-workspace-oauth.json").expanduser(),
]
TAILNET_HOST = "pop-os.tail6e4976.ts.net"

SCOPES = [
    "https://www.googleapis.com/auth/presentations",
    "https://www.googleapis.com/auth/documents",
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/gmail.send",
    "https://www.googleapis.com/auth/gmail.readonly",
    "https://www.googleapis.com/auth/gmail.modify",
]


def load_client() -> tuple[str, str]:
    cfg = json.loads(OAUTH_CLIENT_FILE.read_text())
    node = cfg.get("installed") or cfg.get("web") or cfg
    return node["client_id"], node["client_secret"]


def exchange_code(code: str, client_id: str, client_secret: str, redirect_uri: str) -> dict:
    body = urllib.parse.urlencode({
        "code": code,
        "client_id": client_id,
        "client_secret": client_secret,
        "redirect_uri": redirect_uri,
        "grant_type": "authorization_code",
    }).encode()
    req = urllib.request.Request(
        "https://oauth2.googleapis.com/token", data=body,
        headers={"Content-Type": "application/x-www-form-urlencoded"},
    )
    with urllib.request.urlopen(req, timeout=30) as resp:
        return json.loads(resp.read())


def whoami(access_token: str) -> str:
    for url, extract in (
        ("https://www.googleapis.com/drive/v3/about?fields=user",
         lambda d: d.get("user", {}).get("emailAddress", "")),
        ("https://www.googleapis.com/oauth2/v1/userinfo",
         lambda d: d.get("email", "")),
    ):
        try:
            req = urllib.request.Request(url, headers={"Authorization": f"Bearer {access_token}"})
            with urllib.request.urlopen(req, timeout=10) as resp:
                email = extract(json.loads(resp.read()))
            if email:
                return email
        except Exception:
            continue
    return "unknown"


def save_credentials(tokens: dict, client_id: str, client_secret: str, account: str) -> None:
    creds_data = {
        "type": "authorized_user",
        "client_id": client_id,
        "client_secret": client_secret,
        "refresh_token": tokens["refresh_token"],
        "token": tokens.get("access_token", ""),
        "token_uri": "https://oauth2.googleapis.com/token",
        "scopes": SCOPES,
        "universe_domain": "googleapis.com",
        "account": account,
        "expiry": "",
        "created_at": datetime.now(timezone.utc).isoformat(),
    }
    for path in CRED_PATHS:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(creds_data, indent=2))
        path.chmod(0o600)


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--port", type=int, default=8767)
    args = ap.parse_args()

    if not OAUTH_CLIENT_FILE.exists():
        sys.exit(f"missing OAuth client config: {OAUTH_CLIENT_FILE}")
    client_id, client_secret = load_client()
    redirect_uri = f"http://localhost:{args.port}/"
    state = secrets.token_urlsafe(24)

    auth_url = "https://accounts.google.com/o/oauth2/v2/auth?" + urllib.parse.urlencode({
        "client_id": client_id,
        "redirect_uri": redirect_uri,
        "response_type": "code",
        "scope": " ".join(SCOPES),
        "access_type": "offline",
        "prompt": "consent",
        "state": state,
    })

    print("=" * 70)
    print("Google Workspace headless re-auth (Tailscale callback)")
    print("=" * 70)
    print()
    print("1. Open this URL on your laptop/phone (any tailnet device) and sign")
    print("   in as nova@cgklinens.com:")
    print()
    print(auth_url)
    print()
    print("2. After you hit Allow, the browser lands on a DEAD localhost page.")
    print("   In the address bar, replace `localhost` with:")
    print(f"       {TAILNET_HOST}")
    print("   (keep everything else identical) and press Enter.")
    print()
    print(f"   (Alternative: reconnect with `ssh -L {args.port}:localhost:{args.port} …`")
    print("   before consenting and the redirect completes with no edit at all.)")
    print()
    print(f"Listening on 0.0.0.0:{args.port} — waiting for the callback ...")
    print()

    result: dict = {}

    class Handler(BaseHTTPRequestHandler):
        def do_GET(self):  # noqa: N802
            qs = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
            code = (qs.get("code") or [None])[0]
            got_state = (qs.get("state") or [None])[0]
            if not code:
                self.send_response(404)
                self.end_headers()
                return
            if got_state != state:
                self.send_response(400)
                self.end_headers()
                self.wfile.write(b"state mismatch - rerun the script and use the fresh URL")
                return
            try:
                tokens = exchange_code(code, client_id, client_secret, redirect_uri)
            except urllib.error.HTTPError as err:
                detail = err.read().decode()[:300]
                result["error"] = f"token exchange failed: {detail}"
                self.send_response(500)
                self.end_headers()
                self.wfile.write(f"Token exchange failed: {detail}".encode())
                return
            if "refresh_token" not in tokens:
                result["error"] = "Google returned no refresh_token (revoke old grant at myaccount.google.com/permissions and rerun)"
                self.send_response(500)
                self.end_headers()
                self.wfile.write(result["error"].encode())
                return
            account = whoami(tokens.get("access_token", ""))
            save_credentials(tokens, client_id, client_secret, account)
            result["account"] = account
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.end_headers()
            self.wfile.write(
                f"<h1>&#9989; Google Workspace re-auth complete</h1>"
                f"<p>Account: <b>{account}</b>. You can close this tab — "
                f"the box has saved the new credentials.</p>".encode())

        def log_message(self, *_):
            pass

    server = HTTPServer(("0.0.0.0", args.port), Handler)
    server.timeout = 600
    try:
        while not result:
            server.handle_request()
    except KeyboardInterrupt:
        print("aborted")
        return 1
    finally:
        server.server_close()

    if "error" in result:
        print(f"FAILED: {result['error']}")
        return 1

    print(f"SUCCESS — credentials saved for {result['account']} to:")
    for path in CRED_PATHS:
        print(f"  {path}")
    print()
    print("Next steps (agents/crons pick this up automatically, but to verify):")
    print("  gog auth status")
    print("  cd ~/cgk-review-scraper-deploy && ~/.local/bin/uv run --with gspread"
          " --with google-auth python3 push_to_master.py   # refills the MASTER sheet")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())


# quick self-test hook: `--port` bind + fake callback is exercised in CI-less
# environments by scripts/test via curl; state mismatch returns 400.
