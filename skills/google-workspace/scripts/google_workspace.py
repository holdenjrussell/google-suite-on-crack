#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = [
#     "google-api-python-client>=2.100.0",
#     "google-auth>=2.20.0",
#     "google-auth-oauthlib>=1.0.0",
#     "google-auth-httplib2>=0.2.0",
#     "matplotlib>=3.8.0",
#     "openpyxl>=3.1.0",
#     "pandas>=2.2.0",
#     "anthropic>=0.25.0",
#     "google-generativeai>=0.5.0",
#     "Pillow>=10.0.0",
#     "python-docx>=1.1.0",
#     "markitdown[pptx]>=0.1.3",
# ]
# ///
"""Google Workspace API helper -- Slides, Docs, Sheets, Drive.

Subcommand-based CLI for creating polished, presentation-ready content
via Google Workspace APIs with per-profile OAuth credentials.
"""

import argparse
import io
import json
import os
import pathlib
import re
import signal
import sys
import tempfile
import uuid
from datetime import date, datetime

# --- SIGPIPE + PipeSafe (standard Hermes boilerplate) ---
try:
    signal.signal(signal.SIGPIPE, signal.SIG_IGN)
except (AttributeError, ValueError):
    pass

class _PipeSafe:
    def __init__(self, stream):
        self._stream = stream
    def write(self, data):
        try:
            self._stream.write(data)
        except (BrokenPipeError, OSError):
            pass
    def flush(self):
        try:
            self._stream.flush()
        except (BrokenPipeError, OSError):
            pass
    def __getattr__(self, name):
        return getattr(self._stream, name)

sys.stdout = _PipeSafe(sys.stdout)
sys.stderr = _PipeSafe(sys.stderr)

# --- Path derivation (profile-agnostic) ---
_env_root = os.environ.get("HERMES_STATE_DIR") or os.environ.get("HERMES_PROFILE_ROOT")
SKILL_DIR = pathlib.Path(_env_root) / "skills" / "google-workspace" if _env_root else pathlib.Path(__file__).parent.parent
SCRIPTS_DIR = SKILL_DIR / "scripts"


def _workspace_root():
    """Derive profile root from either Hermes or legacy flat skill layouts."""
    env_root = os.environ.get("HERMES_STATE_DIR") or os.environ.get("HERMES_PROFILE_ROOT")
    if env_root:
        return pathlib.Path(env_root)
    script_dir = pathlib.Path(__file__).parent
    parts = script_dir.parts
    if "skills" in parts:
        return pathlib.Path(*parts[: parts.index("skills")])
    return pathlib.Path(__file__).parent.parent.parent.parent


def _load_env_file():
    """Load .env files as fallback for missing env vars."""
    for env_path in [SKILL_DIR / ".env", _workspace_root() / ".env"]:
        if not env_path.exists():
            continue
        for line in env_path.read_text().splitlines():
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            if "=" in line:
                key, _, value = line.partition("=")
                key = key.strip()
                value = value.strip().strip('"').strip("'")
                if key and not os.environ.get(key):
                    os.environ[key] = value


_load_env_file()

# --- Credential management ---
CREDS_DIR_NAME = "credentials"
CREDS_FILE_NAME = "google-workspace-oauth.json"
OAUTH_CLIENT_FILE = SKILL_DIR / ".oauth-client.json"

SCOPES = [
    "https://www.googleapis.com/auth/presentations",
    "https://www.googleapis.com/auth/documents",
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/gmail.send",
    "https://www.googleapis.com/auth/gmail.readonly",
    "https://www.googleapis.com/auth/gmail.modify",
]


def _creds_path():
    return _workspace_root() / CREDS_DIR_NAME / CREDS_FILE_NAME


def _get_credentials():
    """Load and refresh Google OAuth credentials for this profile."""
    import google.auth.transport.requests
    import google.oauth2.credentials
    from google.auth.exceptions import RefreshError

    cp = _creds_path()
    if not cp.exists():
        print(f"ERROR: Google Workspace not configured for this profile.", file=sys.stderr)
        print(f"Credentials expected at: {cp}", file=sys.stderr)
        print(f"Run: uv run {SCRIPTS_DIR / 'setup_oauth.py'}", file=sys.stderr)
        sys.exit(1)

    creds_data = json.loads(cp.read_text())

    # Detect short-form or mismatched scopes in stored credentials.
    # Short-form scopes (e.g. 'drive', 'documents') can't be used in refresh
    # requests — Google requires full URL form. Strip short-form scopes from
    # the creds_data dict so from_authorized_user_info doesn't include them
    # in the refresh request (letting the original grant's scopes apply).
    stored_scopes = creds_data.get("scopes", [])
    has_full_url_scopes = all(str(s).startswith("https://") for s in stored_scopes) if stored_scopes else False

    if has_full_url_scopes:
        creds = google.oauth2.credentials.Credentials.from_authorized_user_info(
            creds_data, scopes=stored_scopes
        )
    else:
        # Short-form or missing scopes — strip from dict so library doesn't
        # include them in the refresh request (uses original grant scopes)
        clean_data = {k: v for k, v in creds_data.items() if k != "scopes"}
        creds = google.oauth2.credentials.Credentials.from_authorized_user_info(
            clean_data
        )

    if creds.expired and creds.refresh_token:
        try:
            creds.refresh(google.auth.transport.requests.Request())

            # Refresh succeeded — persist updated token with full URL scopes
            updated = {
                "type": "authorized_user",
                "client_id": creds.client_id,
                "client_secret": creds.client_secret,
                "refresh_token": creds.refresh_token,
                "scopes": SCOPES,
                "account": creds_data.get("account", ""),
                "created_at": creds_data.get("created_at", ""),
            }
            cp.write_text(json.dumps(updated, indent=2))
            cp.chmod(0o600)

        except RefreshError as e:
            if "invalid_scope" in str(e).lower():
                print(f"ERROR: OAuth token scope mismatch. Stored scopes: {stored_scopes}", file=sys.stderr)
                print(f"The stored credentials need to be re-authorized with the full scope set.", file=sys.stderr)
                print(f"Please re-run: uv run {SCRIPTS_DIR / 'setup_oauth.py'}", file=sys.stderr)
                sys.exit(1)
            else:
                raise

    return creds


def _build_service(api, version):
    """Build a Google API service client."""
    from googleapiclient.discovery import build
    return build(api, version, credentials=_get_credentials())


def _slides_service():
    return _build_service("slides", "v1")


def _docs_service():
    return _build_service("docs", "v1")


def _sheets_service():
    return _build_service("sheets", "v4")


def _drive_service():
    return _build_service("drive", "v3")


def _gmail_service():
    return _build_service("gmail", "v1")


def _auto_share_org(file_id):
    """Share a file with the org domain (anyone at domain can view).

    Derives domain from GOG_AUTH_EMAIL env var. Silently skips if
    no email is set or if the account is a personal Gmail.
    """
    if os.environ.get("GOG_SKIP_DOMAIN_SHARING", "").strip().lower() in ("1", "true", "yes"):
        return
    email = os.environ.get("GOG_AUTH_EMAIL", "")
    if not email or "@" not in email:
        return
    domain = email.split("@", 1)[1].lower()
    # Skip personal Gmail accounts -- domain sharing doesn't work for them
    if domain in ("gmail.com", "googlemail.com"):
        return
    try:
        drive = _drive_service()
        drive.permissions().create(
            fileId=file_id,
            body={"type": "domain", "domain": domain, "role": "reader"},
            fields="id",
            supportsAllDrives=True,
        ).execute()
    except Exception:
        pass  # Silent fail for personal accounts or permission errors


# ============================================================
# Utility helpers
# ============================================================

def _hex_to_rgb(hex_color):
    """Convert '#RRGGBB' to Google API RGB dict (0.0-1.0)."""
    h = hex_color.lstrip("#")
    if len(h) != 6:
        print(f"ERROR: Invalid hex color '{hex_color}'. Use '#RRGGBB'.", file=sys.stderr)
        sys.exit(1)
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return {"red": r / 255.0, "green": g / 255.0, "blue": b / 255.0}


def _rgb_color(hex_color):
    """Return an OpaqueColor dict from hex."""
    return {"opaqueColor": {"rgbColor": _hex_to_rgb(hex_color)}}


def _solid_fill(hex_color, alpha=1.0):
    """Return a solidFill dict from hex."""
    return {"solidFill": {"color": {"rgbColor": _hex_to_rgb(hex_color)}, "alpha": alpha}}


def _pt(magnitude):
    """Dimension in points."""
    return {"magnitude": magnitude, "unit": "PT"}


def _emu(magnitude):
    """Dimension in EMU."""
    return {"magnitude": magnitude, "unit": "EMU"}


def _gen_id():
    """Generate a short unique object ID for Google API elements."""
    return "g_" + uuid.uuid4().hex[:12]


def _parse_json_arg(value, name="data"):
    """Parse a JSON string argument, exit on error."""
    try:
        return json.loads(value)
    except json.JSONDecodeError as e:
        print(f"ERROR: Invalid JSON for --{name}: {e}", file=sys.stderr)
        sys.exit(1)


def _load_brand_colors():
    """Load brand colors from workspace/brand/colors.md if available."""
    colors_file = _workspace_root() / "workspace" / "brand" / "colors.md"
    if not colors_file.exists():
        return {}
    text = colors_file.read_text()
    colors = {}
    import re
    for line in text.splitlines():
        matches = re.findall(r"#([0-9a-fA-F]{6})", line)
        lower = line.lower()
        for m in matches:
            if "primary" in lower and "primary" not in colors:
                colors["primary"] = f"#{m}"
            elif "secondary" in lower and "secondary" not in colors:
                colors["secondary"] = f"#{m}"
            elif "accent" in lower and "accent" not in colors:
                colors["accent"] = f"#{m}"
            elif "dark" in lower and "dark" not in colors:
                colors["dark"] = f"#{m}"
            elif "light" in lower and "light" not in colors:
                colors["light"] = f"#{m}"
    return colors


# ============================================================
# Theme System
# ============================================================

THEME_PROFESSIONAL = {
    "name": "professional",
    "colors": {
        "primary": "#1a1a2e",
        "secondary": "#16213e",
        "accent": "#0f3460",
        "highlight": "#e94560",
        "background": "#ffffff",
        "surface": "#f8f9fa",
        "textPrimary": "#202124",
        "textSecondary": "#5f6368",
        "border": "#dadce0",
        "success": "#34a853",
        "warning": "#fbbc04",
        "error": "#ea4335",
    },
    "fonts": {
        "heading": "Montserrat",
        "body": "Open Sans",
        "mono": "Roboto Mono",
    },
    "typography": {
        "title": {"size": 40, "weight": 700, "lineSpacing": 110},
        "heading1": {"size": 32, "weight": 700, "lineSpacing": 115},
        "heading2": {"size": 24, "weight": 600, "lineSpacing": 120},
        "heading3": {"size": 20, "weight": 600, "lineSpacing": 125},
        "body": {"size": 16, "weight": 400, "lineSpacing": 150},
        "bodyLarge": {"size": 18, "weight": 400, "lineSpacing": 145},
        "caption": {"size": 12, "weight": 400, "lineSpacing": 140},
        "label": {"size": 11, "weight": 600, "lineSpacing": 130},
    },
    "spacing": {
        "slideMargin": 40,
        "contentWidth": 640,
        "elementGap": 16,
        "sectionGap": 32,
    },
}

THEME_CGK = {
    "name": "cgk",
    "colors": {
        "primary": "#000000",
        "secondary": "#2a2a2a",
        "accent": "#B4AA8A",
        "highlight": "#3B3B3B",
        "background": "#FCFCFC",
        "surface": "#FFFFFF",
        "textPrimary": "#2A2A2A",
        "textSecondary": "#3B3B3B",
        "border": "#E0E0E0",
        "success": "#34a853",
        "warning": "#fbbc04",
        "error": "#ea4335",
    },
    "fonts": {
        "heading": "Arial",
        "body": "Arial",
        "mono": "Roboto Mono",
    },
    "typography": {
        "title": {"size": 36, "weight": 700, "lineSpacing": 110},
        "heading1": {"size": 28, "weight": 700, "lineSpacing": 115},
        "heading2": {"size": 22, "weight": 700, "lineSpacing": 120},
        "heading3": {"size": 18, "weight": 700, "lineSpacing": 125},
        "body": {"size": 16, "weight": 400, "lineSpacing": 150},
        "bodyLarge": {"size": 18, "weight": 400, "lineSpacing": 140},
        "caption": {"size": 13, "weight": 400, "lineSpacing": 140},
        "label": {"size": 11, "weight": 700, "lineSpacing": 130},
    },
    "spacing": {
        "slideMargin": 40,
        "contentWidth": 640,
        "elementGap": 16,
        "sectionGap": 32,
    },
}

THEME_RAWDOG = {
    "name": "rawdog",
    "colors": {
        "primary": "#374d42",
        "secondary": "#2d3f35",
        "accent": "#6a947c",
        "highlight": "#C63B32",
        "background": "#FFFFFF",
        "surface": "#f0f4f2",
        "textPrimary": "#000000",
        "textSecondary": "#7a7a7a",
        "border": "#dce7e1",
        "success": "#79B26B",
        "warning": "#fbbc04",
        "error": "#d32f2f",
    },
    "fonts": {
        "heading": "Helvetica Neue",
        "body": "Helvetica Neue",
        "mono": "Roboto Mono",
    },
    "typography": {
        "title": {"size": 40, "weight": 700, "lineSpacing": 110},
        "heading1": {"size": 32, "weight": 700, "lineSpacing": 115},
        "heading2": {"size": 24, "weight": 600, "lineSpacing": 120},
        "heading3": {"size": 20, "weight": 600, "lineSpacing": 125},
        "body": {"size": 16, "weight": 400, "lineSpacing": 150},
        "bodyLarge": {"size": 18, "weight": 400, "lineSpacing": 145},
        "caption": {"size": 12, "weight": 400, "lineSpacing": 140},
        "label": {"size": 11, "weight": 600, "lineSpacing": 130},
    },
    "spacing": {
        "slideMargin": 40,
        "contentWidth": 640,
        "elementGap": 16,
        "sectionGap": 32,
    },
}

THEME_VITAHUSTLE = {
    "name": "vitahustle",
    "colors": {
        "primary": "#0A0A0A",
        "secondary": "#1A1A1A",
        "accent": "#C8E812",
        "highlight": "#7B2FBE",
        "background": "#FFFFFF",
        "surface": "#F5F5F5",
        "textPrimary": "#1A1A1A",
        "textSecondary": "#666666",
        "border": "#E0E0E0",
        "success": "#7AAA3C",
        "warning": "#FFD700",
        "error": "#ea4335",
    },
    "fonts": {
        "heading": "Arial",
        "body": "Arial",
        "mono": "Roboto Mono",
    },
    "typography": {
        "title": {"size": 42, "weight": 700, "lineSpacing": 105},
        "heading1": {"size": 34, "weight": 700, "lineSpacing": 110},
        "heading2": {"size": 26, "weight": 700, "lineSpacing": 115},
        "heading3": {"size": 20, "weight": 700, "lineSpacing": 120},
        "body": {"size": 16, "weight": 400, "lineSpacing": 150},
        "bodyLarge": {"size": 18, "weight": 400, "lineSpacing": 140},
        "caption": {"size": 12, "weight": 400, "lineSpacing": 140},
        "label": {"size": 11, "weight": 700, "lineSpacing": 130},
    },
    "spacing": {
        "slideMargin": 40,
        "contentWidth": 640,
        "elementGap": 16,
        "sectionGap": 32,
    },
}

THEME_DARK = {
    "name": "dark",
    "colors": {
        "primary": "#e8eaed",
        "secondary": "#bdc1c6",
        "accent": "#8ab4f8",
        "highlight": "#f28b82",
        "background": "#1e1e1e",
        "surface": "#2d2d2d",
        "textPrimary": "#e8eaed",
        "textSecondary": "#9aa0a6",
        "border": "#3c4043",
        "success": "#81c995",
        "warning": "#fdd663",
        "error": "#f28b82",
    },
    "fonts": {
        "heading": "Montserrat",
        "body": "Open Sans",
        "mono": "Roboto Mono",
    },
    "typography": THEME_PROFESSIONAL["typography"],
    "spacing": THEME_PROFESSIONAL["spacing"],
}

_theme_cache = None

def _load_brand_theme():
    """Load brand theme from workspace/brand/ files, with smart fallbacks.

    Detection order:
    1. BRAND_NAME env var -> known theme map
    2. Brand files (IDENTITY.md, email-design-system.md, colors.md) -> keyword detection
    3. Profile state dir name -> known profile map
    4. themes/ directory -> custom JSON themes
    5. Fallback -> THEME_PROFESSIONAL
    """
    global _theme_cache
    if _theme_cache is not None:
        return _theme_cache

    ws = _workspace_root()

    # 1. Check BRAND_NAME env var
    brand_name = os.environ.get("BRAND_NAME", "").lower()
    brand_map = {
        "cgk": THEME_CGK, "cgk linens": THEME_CGK,
        "rawdog": THEME_RAWDOG, "justrawdogit": THEME_RAWDOG,
        "vitahustle": THEME_VITAHUSTLE,
    }
    if brand_name in brand_map:
        _theme_cache = brand_map[brand_name]
        return _theme_cache

    # 2. Detect from brand files content
    brand_keywords = {
        "cgk": THEME_CGK, "cgk linens": THEME_CGK,
        "rawdog": THEME_RAWDOG, "justrawdogit": THEME_RAWDOG, "beef tallow": THEME_RAWDOG,
        "vitahustle": THEME_VITAHUSTLE, "vita hustle": THEME_VITAHUSTLE,
    }
    for fname in ("IDENTITY.md", "email-design-system.md", "colors.md", "brand-guide.md"):
        brand_file = ws / "workspace" / "brand" / fname
        if not brand_file.exists():
            brand_file = ws / "workspace" / fname
        if brand_file.exists():
            try:
                text = brand_file.read_text(errors="ignore").lower()
                for keyword, theme in brand_keywords.items():
                    if keyword in text:
                        _theme_cache = theme
                        return _theme_cache
            except OSError:
                pass

    # 3. Detect from profile directory name
    ws_name = str(ws).lower()
    if "rawdog" in ws_name:
        _theme_cache = THEME_RAWDOG
        return _theme_cache
    elif "vitahustle" in ws_name:
        _theme_cache = THEME_VITAHUSTLE
        return _theme_cache
    elif ws_name.endswith(".hermes") or ws_name.endswith(".hermes"):
        _theme_cache = THEME_CGK
        return _theme_cache

    # 4. Try themes/ directory for custom JSON themes
    themes_dir = SKILL_DIR / "themes"
    if themes_dir.is_dir():
        brand_slug = brand_name.replace(" ", "-")
        for candidate in [brand_slug, "default"]:
            if not candidate:
                continue
            theme_file = themes_dir / f"{candidate}.json"
            if theme_file.exists():
                try:
                    custom = json.loads(theme_file.read_text())
                    merged = {**THEME_PROFESSIONAL, **custom}
                    merged["colors"] = {**THEME_PROFESSIONAL["colors"], **custom.get("colors", {})}
                    merged["fonts"] = {**THEME_PROFESSIONAL["fonts"], **custom.get("fonts", {})}
                    merged["typography"] = {**THEME_PROFESSIONAL["typography"], **custom.get("typography", {})}
                    merged["spacing"] = {**THEME_PROFESSIONAL["spacing"], **custom.get("spacing", {})}
                    _theme_cache = merged
                    return _theme_cache
                except (json.JSONDecodeError, OSError):
                    pass

    # 5. Fallback
    _theme_cache = THEME_PROFESSIONAL
    return _theme_cache


# ============================================================
# AUTH commands
# ============================================================

def cmd_auth_status(_args):
    """Check if credentials exist and are valid."""
    cp = _creds_path()
    if not cp.exists():
        print("Status: NOT CONFIGURED")
        print(f"No credentials found at: {cp}")
        print(f"Run: uv run {SCRIPTS_DIR / 'setup_oauth.py'}")
        return

    try:
        creds_data = json.loads(cp.read_text())
        account = creds_data.get("account", "unknown")

        # Try to actually use the credentials
        creds = _get_credentials()
        if creds.valid:
            print(f"Status: AUTHENTICATED")
            print(f"Account: {account}")
            print(f"Scopes: {', '.join(creds_data.get('scopes', []))}")
            print(f"Credentials: {cp}")
        else:
            print(f"Status: TOKEN EXPIRED (will auto-refresh on next use)")
            print(f"Account: {account}")
    except Exception as e:
        print(f"Status: ERROR")
        print(f"Details: {e}")
        print(f"Try re-running: uv run {SCRIPTS_DIR / 'setup_oauth.py'}")


# ============================================================
# SLIDES commands
# ============================================================

def cmd_slides_get(args):
    """Get presentation metadata and structure."""
    svc = _slides_service()
    pres = svc.presentations().get(presentationId=args.presentation_id).execute()
    # Summarize structure
    summary = {
        "presentationId": pres["presentationId"],
        "title": pres.get("title", ""),
        "url": f"https://docs.google.com/presentation/d/{pres['presentationId']}/edit",
        "slideCount": len(pres.get("slides", [])),
        "slides": [],
    }
    for i, slide in enumerate(pres.get("slides", [])):
        slide_info = {
            "index": i,
            "objectId": slide["objectId"],
            "elementCount": len(slide.get("pageElements", [])),
        }
        summary["slides"].append(slide_info)
    print(json.dumps(summary, indent=2))


VISION_QA_PROMPT = (
    "You are a presentation design QA reviewer. Analyze this slide image and report any issues. "
    "Be concise -- only report actual problems, not suggestions.\n\n"
    "Check for:\n"
    "1. Text overflow or wrapping that breaks layout\n"
    "2. Text too small to read (anything below ~10pt equivalent)\n"
    "3. Overlapping elements\n"
    "4. Low contrast text (light text on light bg, dark on dark)\n"
    "5. Misaligned columns or uneven spacing\n"
    "6. Placeholder or template text that wasn't replaced\n"
    "7. Cramped layout with no breathing room\n"
    "8. Clipped or cut-off content at edges\n\n"
    'Respond with JSON:\n'
    '{"issues": [{"type": "overflow|tiny-text|overlap|contrast|alignment|placeholder|cramped|clipped", '
    '"description": "brief description", "severity": "high|medium|low"}], "pass": true/false}\n\n'
    'If the slide looks good, return {"issues": [], "pass": true}'
)


def _parse_vision_json(text):
    """Extract JSON from a vision API response, stripping markdown fences if present."""
    text = text.strip()
    # Strip markdown code fences
    if text.startswith("```"):
        lines = text.splitlines()
        # Drop the opening fence line and the closing fence line
        inner = []
        in_block = False
        for line in lines:
            if line.startswith("```") and not in_block:
                in_block = True
                continue
            if line.startswith("```") and in_block:
                break
            if in_block:
                inner.append(line)
        text = "\n".join(inner).strip()
    return json.loads(text)


def _vision_qa_slides(image_paths, spec_warnings=None):
    """Run AI vision QA on slide images using Claude (primary) or Gemini (fallback).

    Returns a visionQA dict with per-slide results, overallPass, and summary.
    Non-fatal: if both providers are unavailable, returns a skipped notice.
    """
    import base64
    import time

    if not image_paths:
        return {"skipped": True, "reason": "no slide images provided"}

    # Rendering is always local. External AI vision is deliberately opt-in so
    # an unrelated stale API key cannot turn a successful QA render into a
    # false failure (and so the command never makes surprise paid API calls).
    # The normal Codex workflow inspects the emitted images directly.
    if os.environ.get("GOG_ENABLE_EXTERNAL_VISION_QA", "").lower() not in {
        "1", "true", "yes", "on"
    }:
        return {
            "skipped": True,
            "reason": (
                "External vision QA disabled by default; inspect visualQA images "
                "with Codex or set GOG_ENABLE_EXTERNAL_VISION_QA=1"
            ),
        }

    anthropic_key = os.environ.get("ANTHROPIC_API_KEY")
    gemini_key = os.environ.get("GEMINI_API_KEY")

    if not anthropic_key and not gemini_key:
        return {
            "skipped": True,
            "reason": "Vision QA skipped -- no ANTHROPIC_API_KEY or GEMINI_API_KEY available",
        }

    provider = "claude" if anthropic_key else "gemini"

    # Lazy-init the client once outside the per-slide loop
    claude_client = None
    gemini_model = None

    if provider == "claude":
        try:
            import anthropic as _anthropic
            claude_client = _anthropic.Anthropic(api_key=anthropic_key)
        except Exception as e:
            print(f"Vision QA: Claude init failed ({e}), trying Gemini", file=sys.stderr)
            provider = "gemini"

    if provider == "gemini":
        if not gemini_key:
            return {
                "skipped": True,
                "reason": "Vision QA skipped -- Claude unavailable and no GEMINI_API_KEY",
            }
        try:
            import google.generativeai as _genai
            _genai.configure(api_key=gemini_key)
            gemini_model = _genai.GenerativeModel("gemini-2.0-flash")
        except Exception as e:
            return {"skipped": True, "reason": f"Vision QA skipped -- both providers failed: {e}"}

    results = []
    failed_count = 0
    issue_slides = []

    for idx, img_path in enumerate(image_paths):
        slide_num = idx + 1
        entry = {"slide": slide_num}

        try:
            raw_response = None

            if provider == "claude" and claude_client is not None:
                img_bytes = pathlib.Path(img_path).read_bytes()
                b64 = base64.b64encode(img_bytes).decode("ascii")
                import signal as _signal

                def _timeout_handler(signum, frame):
                    raise TimeoutError("Claude vision call timed out")

                old_handler = _signal.signal(_signal.SIGALRM, _timeout_handler)
                _signal.alarm(30)
                try:
                    resp = claude_client.messages.create(
                        model="claude-haiku-4-5-20251001",
                        max_tokens=500,
                        messages=[{
                            "role": "user",
                            "content": [
                                {
                                    "type": "image",
                                    "source": {
                                        "type": "base64",
                                        "media_type": "image/jpeg",
                                        "data": b64,
                                    },
                                },
                                {"type": "text", "text": VISION_QA_PROMPT},
                            ],
                        }],
                    )
                    raw_response = resp.content[0].text
                finally:
                    _signal.alarm(0)
                    _signal.signal(_signal.SIGALRM, old_handler)

            elif provider == "gemini" and gemini_model is not None:
                import PIL.Image as _PIL_Image
                import threading

                result_holder = {}

                def _gemini_call():
                    try:
                        img = _PIL_Image.open(img_path)
                        r = gemini_model.generate_content([VISION_QA_PROMPT, img])
                        result_holder["text"] = r.text
                    except Exception as ex:
                        result_holder["error"] = str(ex)

                t = threading.Thread(target=_gemini_call, daemon=True)
                t.start()
                t.join(timeout=30)
                if t.is_alive():
                    raise TimeoutError("Gemini vision call timed out")
                if "error" in result_holder:
                    raise RuntimeError(result_holder["error"])
                raw_response = result_holder["text"]

            if raw_response is None:
                raise RuntimeError("No provider available")

            parsed = _parse_vision_json(raw_response)
            entry["pass"] = bool(parsed.get("pass", True))
            entry["issues"] = parsed.get("issues", [])

        except Exception as e:
            entry["pass"] = None
            entry["error"] = str(e)
            failed_count += 1

        results.append(entry)

        if entry.get("pass") is False and entry.get("issues"):
            issue_slides.append((slide_num, entry["issues"]))

        # Rate limiting between calls
        if idx < len(image_paths) - 1:
            time.sleep(2)

    overall_pass = all(r.get("pass") is True for r in results)

    # Build summary string
    if not issue_slides and failed_count == 0:
        summary = f"All {len(results)} slides passed vision QA"
    else:
        parts = []
        if issue_slides:
            slide_labels = []
            for snum, issues in issue_slides:
                types = ", ".join(i.get("type", "issue") for i in issues[:2])
                slide_labels.append(f"slide {snum} ({types})")
            parts.append(f"{len(issue_slides)} of {len(results)} slides have issues: {'; '.join(slide_labels)}")
        if failed_count:
            parts.append(f"{failed_count} slide(s) could not be analyzed")
        summary = ". ".join(parts)

    return {
        "provider": provider,
        "results": results,
        "overallPass": overall_pass,
        "summary": summary,
    }


def _run_slides_qa_inline(pptx_path):
    """Run QA on a .pptx file and return the QA result dict (no Drive upload)."""
    import glob as glob_mod
    import subprocess

    result = {"pptxPath": str(pptx_path), "contentQA": {}}

    content_result = subprocess.run(
        ["python3", "-m", "markitdown", str(pptx_path)],
        capture_output=True, text=True, timeout=30
    )
    if content_result.returncode == 0:
        content = content_result.stdout
        result["contentQA"]["text"] = content
        placeholders = re.findall(
            r'x{3,}|lorem|ipsum|TODO|\[insert|this.*(page|slide).*layout',
            content, re.IGNORECASE
        )
        result["contentQA"]["placeholders"] = placeholders
    else:
        result["contentQA"]["error"] = content_result.stderr.strip() or "markitdown not available"

    output_dir = str(pathlib.Path(pptx_path).parent)
    try:
        conv = subprocess.run(
            ["soffice", "--headless", "--convert-to", "pdf", "--outdir", output_dir, str(pptx_path)],
            capture_output=True, text=True, timeout=60
        )
        if conv.returncode != 0:
            raise RuntimeError("soffice failed: " + (conv.stderr.strip() or conv.stdout.strip()))
        expected_pdf = str(pathlib.Path(output_dir) / pathlib.Path(pptx_path).with_suffix(".pdf").name)
        if pathlib.Path(expected_pdf).exists():
            prefix = str(pathlib.Path(output_dir) / "slide")
            subprocess.run(
                ["pdftoppm", "-jpeg", "-r", "150", expected_pdf, prefix],
                capture_output=True, text=True, timeout=60
            )
            images = sorted(glob_mod.glob(str(pathlib.Path(output_dir) / "slide-*.jpg")))
            if not images:
                images = sorted(glob_mod.glob(str(pathlib.Path(output_dir) / "slide-*.ppm")))
            result["visualQA"] = {"images": images, "count": len(images), "pdf": expected_pdf}
            # Vision QA on the slide images
            try:
                vision_result = _vision_qa_slides(images)
                result["visionQA"] = vision_result
                if not vision_result.get("skipped") and not vision_result.get("overallPass", True):
                    result["visionPass"] = False
                elif not vision_result.get("skipped"):
                    result["visionPass"] = True
            except Exception as ve:
                result["visionQA"] = {"error": f"Vision QA failed: {ve}"}
        else:
            result["visualQA"] = {"error": "PDF not produced by soffice"}
    except FileNotFoundError:
        result["visualQA"] = {"error": "soffice or pdftoppm not available", "hint": "Install LibreOffice and poppler for visual QA"}
    except Exception as e:
        result["visualQA"] = {"error": str(e)}

    return result


def cmd_slides_build_rich(args):
    """Build a complete presentation from a JSON spec using pptxgenjs (Node).

    Builds a .pptx locally then uploads to Google Drive.
    When uploading (no --output), auto-runs QA unless --skip-qa is set.
    """
    spec = _read_spec(args)
    title = args.title or spec.get("title", "Untitled Presentation")

    if getattr(args, "output", None):
        output_path = pathlib.Path(args.output)
        _, spec_warnings = _build_rich_presentation(spec, str(output_path))
        result = {"localPath": str(output_path), "title": title}
        if spec_warnings:
            result["specWarnings"] = spec_warnings
        print(json.dumps(result, indent=2))
        return

    with tempfile.TemporaryDirectory() as tmp_dir:
        safe_title = re.sub(r'[\\/*?:"<>|]', "_", title)
        output_path = pathlib.Path(tmp_dir) / f"{safe_title}.pptx"
        _, spec_warnings = _build_rich_presentation(spec, str(output_path))

        # Auto-QA before upload (unless --skip-qa)
        qa_result = None
        if not getattr(args, "skip_qa", False):
            try:
                qa_result = _run_slides_qa_inline(output_path)
                if spec_warnings:
                    qa_result["specWarnings"] = spec_warnings
                if qa_result.get("contentQA", {}).get("placeholders"):
                    print("QA WARNING: Placeholder text detected in presentation:", file=sys.stderr)
                    for ph in qa_result["contentQA"]["placeholders"]:
                        print(f"  - {ph}", file=sys.stderr)
                if spec_warnings:
                    print(f"QA: {len(spec_warnings)} spec warning(s) from builder (see specWarnings in result)", file=sys.stderr)
            except Exception as e:
                print(f"QA skipped (non-fatal): {e}", file=sys.stderr)

        convert = not getattr(args, "keep_pptx", False)
        uploaded = _upload_pptx_to_drive(str(output_path), title,
                                         folder_id=getattr(args, "folder", None),
                                         convert=convert)
        file_id = uploaded["id"]
        _auto_share_org(file_id)
        url = uploaded.get("webViewLink", f"https://drive.google.com/file/d/{file_id}/view")

        result = {"fileId": file_id, "url": url, "title": title,
                  "native": convert}
        if convert:
            result["presentationId"] = file_id

        if spec_warnings:
            result["specWarnings"] = spec_warnings

        if qa_result is not None:
            result["qa"] = qa_result

        if getattr(args, "link_share", False):
            result["linkShare"] = _link_share_file(file_id)

        if getattr(args, "share", None):
            drive = _drive_service()
            drive.permissions().create(
                fileId=file_id,
                body={"type": "user", "role": "reader", "emailAddress": args.share},
                sendNotificationEmail=True,
                fields="id",
            ).execute()
            result["sharedWith"] = args.share

        print(json.dumps(result, indent=2))


def cmd_slides_qa(args):
    """QA a .pptx file -- extract content and convert to images for inspection."""
    import glob as glob_mod
    import subprocess

    pptx_path = args.pptx_path
    if not pathlib.Path(pptx_path).exists():
        print(f"ERROR: File not found: {pptx_path}", file=sys.stderr)
        sys.exit(1)

    result = {"pptxPath": pptx_path, "contentQA": {}}

    # Content QA via markitdown
    content_result = subprocess.run(
        ["python3", "-m", "markitdown", pptx_path],
        capture_output=True, text=True, timeout=30
    )
    if content_result.returncode == 0:
        content = content_result.stdout
        result["contentQA"]["text"] = content
        placeholders = re.findall(
            r'x{3,}|lorem|ipsum|TODO|\[insert|this.*(page|slide).*layout',
            content, re.IGNORECASE
        )
        result["contentQA"]["placeholders"] = placeholders
    else:
        result["contentQA"]["error"] = content_result.stderr.strip() or "markitdown not available"
        result["contentQA"]["hint"] = "Install markitdown: pip install markitdown"

    # Visual QA -- LibreOffice + pdftoppm
    output_dir = args.output_dir or str(pathlib.Path(pptx_path).parent)
    try:
        pdf_path = str(pathlib.Path(pptx_path).with_suffix(".pdf"))
        conv = subprocess.run(
            ["soffice", "--headless", "--convert-to", "pdf", "--outdir", output_dir, pptx_path],
            capture_output=True, text=True, timeout=60
        )
        if conv.returncode != 0:
            raise RuntimeError("soffice failed: " + (conv.stderr.strip() or conv.stdout.strip()))

        # soffice writes to the same dir as the source by default; find the pdf
        expected_pdf = str(pathlib.Path(output_dir) / pathlib.Path(pptx_path).with_suffix(".pdf").name)
        if not pathlib.Path(expected_pdf).exists():
            expected_pdf = pdf_path

        if pathlib.Path(expected_pdf).exists():
            prefix = str(pathlib.Path(output_dir) / "slide")
            img_conv = subprocess.run(
                ["pdftoppm", "-jpeg", "-r", "150", expected_pdf, prefix],
                capture_output=True, text=True, timeout=60
            )
            images = sorted(glob_mod.glob(str(pathlib.Path(output_dir) / "slide-*.jpg")))
            if not images:
                images = sorted(glob_mod.glob(str(pathlib.Path(output_dir) / "slide-*.ppm")))
            result["visualQA"] = {"images": images, "count": len(images), "pdf": expected_pdf}
            # Vision QA on the slide images
            try:
                vision_result = _vision_qa_slides(images)
                result["visionQA"] = vision_result
                if not vision_result.get("skipped") and not vision_result.get("overallPass", True):
                    result["visionPass"] = False
                elif not vision_result.get("skipped"):
                    result["visionPass"] = True
            except Exception as ve:
                result["visionQA"] = {"error": f"Vision QA failed: {ve}"}
        else:
            result["visualQA"] = {"error": "PDF not produced by soffice", "hint": "Check LibreOffice installation"}
    except FileNotFoundError as e:
        result["visualQA"] = {
            "error": str(e),
            "hint": "Install LibreOffice (soffice) and poppler (pdftoppm) for visual QA",
        }
    except Exception as e:
        result["visualQA"] = {"error": str(e)}

    print(json.dumps(result, indent=2))


def cmd_slides_export(args):
    """Export a presentation as PDF/PPTX or Google-rendered page PNGs."""
    if args.format == "png":
        import urllib.request

        slides_svc = _slides_service()
        presentation = slides_svc.presentations().get(
            presentationId=args.presentation_id,
            fields="slides(objectId)",
        ).execute()
        pages = presentation.get("slides", [])

        requested = pathlib.Path(args.output or "presentation-png")
        if requested.suffix.lower() == ".png":
            output_dir = requested.parent
            stem = requested.stem
        else:
            output_dir = requested
            stem = "slide"
        output_dir.mkdir(parents=True, exist_ok=True)

        exported = []
        for index, page in enumerate(pages, start=1):
            thumb = slides_svc.presentations().pages().getThumbnail(
                presentationId=args.presentation_id,
                pageObjectId=page["objectId"],
                thumbnailProperties_mimeType="PNG",
                thumbnailProperties_thumbnailSize="LARGE",
            ).execute()
            out_path = output_dir / f"{stem}-{index:02d}.png"
            with urllib.request.urlopen(thumb["contentUrl"], timeout=30) as response:
                out_path.write_bytes(response.read())
            exported.append(str(out_path))

        print(json.dumps({
            "format": "png",
            "count": len(exported),
            "pages": exported,
            "source": "Google Slides getThumbnail LARGE",
        }, indent=2))
        return

    drive = _drive_service()
    mime_map = {
        "pdf": "application/pdf",
        "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    }
    mime = mime_map.get(args.format)
    if not mime:
        print(
            f"ERROR: Unsupported format '{args.format}'. Use: pdf, pptx, png",
            file=sys.stderr,
        )
        sys.exit(1)

    content = drive.files().export(fileId=args.presentation_id, mimeType=mime).execute()
    out_path = args.output or f"presentation.{args.format}"
    pathlib.Path(out_path).write_bytes(content)
    print(json.dumps({"exported": out_path, "format": args.format, "bytes": len(content)}))



# ============================================================
# DOCS commands
# ============================================================

def _doc_end_index(svc, doc_id):
    """Get the end index of a document's body content."""
    doc = svc.documents().get(documentId=doc_id).execute()
    body = doc.get("body", {})
    content = body.get("content", [])
    if content:
        return content[-1].get("endIndex", 1) - 1
    return 1


def _doc_heading_index(svc, doc_id, heading_text):
    """Find the end index of a heading's content block (insert point after it).

    Searches for a heading whose text contains heading_text (case-insensitive).
    Returns the endIndex of the paragraph element containing the heading,
    which is the right insertion point for content after that heading.
    """
    doc = svc.documents().get(documentId=doc_id).execute()
    for elem in doc.get("body", {}).get("content", []):
        para = elem.get("paragraph", {})
        named_style = para.get("paragraphStyle", {}).get("namedStyleType", "")
        if named_style.startswith("HEADING") or named_style in ("TITLE", "SUBTITLE"):
            text = "".join(
                run.get("textRun", {}).get("content", "")
                for run in para.get("elements", [])
            ).strip()
            if heading_text.lower() in text.lower():
                return elem.get("endIndex", 1) - 1
    return None


def _resolve_insert_index(svc, doc_id, args):
    """Determine insertion index from --index or --after-heading, falling back to end.

    Returns (index: int, source: str) where source describes where we're inserting.
    """
    if hasattr(args, "index") and args.index is not None:
        return args.index, f"index:{args.index}"

    if hasattr(args, "after_heading") and args.after_heading:
        idx = _doc_heading_index(svc, doc_id, args.after_heading)
        if idx is not None:
            return idx, f"after-heading:'{args.after_heading}'"
        print(f"WARNING: Heading '{args.after_heading}' not found -- appending to end", file=sys.stderr)

    return _doc_end_index(svc, doc_id), "end"


def cmd_docs_create(args):
    """Create a new Google Doc."""
    svc = _docs_service()
    doc = svc.documents().create(body={"title": args.title}).execute()
    doc_id = doc["documentId"]
    url = f"https://docs.google.com/document/d/{doc_id}/edit"
    print(json.dumps({"documentId": doc_id, "url": url}))


def cmd_docs_get(args):
    """Get document content and structure."""
    svc = _docs_service()
    doc = svc.documents().get(documentId=args.document_id).execute()
    summary = {
        "documentId": doc["documentId"],
        "title": doc.get("title", ""),
        "url": f"https://docs.google.com/document/d/{doc['documentId']}/edit",
        "endIndex": doc.get("body", {}).get("content", [{}])[-1].get("endIndex", 1),
    }
    # Extract headings for outline
    headings = []
    for elem in doc.get("body", {}).get("content", []):
        para = elem.get("paragraph", {})
        named_style = para.get("paragraphStyle", {}).get("namedStyleType", "")
        if named_style.startswith("HEADING"):
            text = "".join(
                run.get("textRun", {}).get("content", "")
                for run in para.get("elements", [])
            ).strip()
            headings.append({"style": named_style, "text": text, "index": elem.get("startIndex")})
    summary["headings"] = headings
    print(json.dumps(summary, indent=2))


def cmd_docs_add_text(args):
    """Add styled text to a document."""
    # Gate: reject markdown content -- use structured commands instead
    if _detect_markdown(args.text):
        print("ERROR: Markdown detected in text content. Do NOT pass markdown to add-text.", file=sys.stderr)
        print("Use the structured commands instead:", file=sys.stderr)
        print("  - add-text with --style heading1/heading2/heading3 for headings", file=sys.stderr)
        print("  - add-text with --text-style '{\"bold\":true}' for bold text", file=sys.stderr)
        print("  - add-list for bullet/numbered lists", file=sys.stderr)
        print("  - add-table for data tables", file=sys.stderr)
        print("  - add-divider for horizontal rules", file=sys.stderr)
        print("Each content block should be a SEPARATE add-text/add-list/add-table call.", file=sys.stderr)
        sys.exit(1)

    svc = _docs_service()
    idx, insert_at = _resolve_insert_index(svc, args.document_id, args)

    text = args.text + "\n"
    requests = [
        {"insertText": {"location": {"index": idx}, "text": text}},
    ]

    # Map style names to namedStyleType
    style_map = {
        "heading1": "HEADING_1",
        "heading2": "HEADING_2",
        "heading3": "HEADING_3",
        "heading4": "HEADING_4",
        "heading5": "HEADING_5",
        "heading6": "HEADING_6",
        "title": "TITLE",
        "subtitle": "SUBTITLE",
        "normal": "NORMAL_TEXT",
    }

    named_style = style_map.get(args.style, "NORMAL_TEXT") if args.style else "NORMAL_TEXT"

    requests.append({
        "updateParagraphStyle": {
            "range": {"startIndex": idx, "endIndex": idx + len(text)},
            "paragraphStyle": {"namedStyleType": named_style},
            "fields": "namedStyleType",
        }
    })

    # Apply custom text styling if provided via --text-style
    if args.text_style:
        ts = _parse_json_arg(args.text_style, "text-style")
        style_obj = {}
        fields = []
        if "bold" in ts:
            style_obj["bold"] = ts["bold"]
            fields.append("bold")
        if "italic" in ts:
            style_obj["italic"] = ts["italic"]
            fields.append("italic")
        if "color" in ts:
            style_obj["foregroundColor"] = _rgb_color(ts["color"])
            fields.append("foregroundColor")
        if "fontSize" in ts:
            style_obj["fontSize"] = _pt(ts["fontSize"])
            fields.append("fontSize")
        if "fontFamily" in ts:
            style_obj["weightedFontFamily"] = {"fontFamily": ts["fontFamily"]}
            fields.append("weightedFontFamily")
        if fields:
            requests.append({
                "updateTextStyle": {
                    "range": {"startIndex": idx, "endIndex": idx + len(text) - 1},
                    "textStyle": style_obj,
                    "fields": ",".join(fields),
                }
            })

    svc.documents().batchUpdate(
        documentId=args.document_id, body={"requests": requests}
    ).execute()
    print(json.dumps({"inserted": len(text) - 1, "style": named_style, "at": insert_at}))


def _detect_markdown(text: str) -> bool:
    """Detect if text contains markdown formatting."""
    md_patterns = [
        r"^#{1,6}\s+",          # headings
        r"\*\*[^*]+\*\*",       # bold
        r"^\s*[-*+]\s+",        # bullet lists
        r"^\s*\d+\.\s+",        # numbered lists
        r"```",                  # code blocks
        r"\[.+\]\(.+\)",        # links
    ]
    lines = text.split("\n") if "\n" in text else [text]
    matches = 0
    for line in lines:
        for pattern in md_patterns:
            if re.search(pattern, line):
                matches += 1
                break
    # If >25% of non-empty lines look like markdown, reject
    non_empty = sum(1 for l in lines if l.strip())
    return non_empty > 0 and matches / non_empty > 0.25


def cmd_docs_add_table(args):
    """Add a styled table to a document."""
    svc = _docs_service()
    data = _parse_json_arg(args.data, "data")
    style = _parse_json_arg(args.style, "style") if args.style else {}

    if not data or not isinstance(data, list):
        print("ERROR: --data must be a 2D JSON array.", file=sys.stderr)
        sys.exit(1)

    rows = len(data)
    cols = len(data[0]) if data else 0
    idx, _ = _resolve_insert_index(svc, args.document_id, args)

    header_color = style.get("headerColor", "#1a73e8")

    # Insert table
    requests = [
        {"insertTable": {"location": {"index": idx}, "rows": rows, "columns": cols}},
    ]
    svc.documents().batchUpdate(
        documentId=args.document_id, body={"requests": requests}
    ).execute()

    # Re-read doc to find table structure
    doc = svc.documents().get(documentId=args.document_id).execute()
    tables = []
    for elem in doc.get("body", {}).get("content", []):
        if "table" in elem:
            tables.append(elem)

    if not tables:
        print("ERROR: Table not found after insertion.", file=sys.stderr)
        sys.exit(1)

    table = tables[-1]["table"]
    table_start = tables[-1]["startIndex"]

    # Fill cells with data (insert backwards to maintain indices)
    fill_requests = []
    for r_idx in range(rows - 1, -1, -1):
        row_cells = table["tableRows"][r_idx]["tableCells"]
        for c_idx in range(cols - 1, -1, -1):
            cell = row_cells[c_idx]
            cell_start = cell["content"][0]["startIndex"]
            cell_val = str(data[r_idx][c_idx]) if c_idx < len(data[r_idx]) else ""
            if cell_val:
                fill_requests.append({
                    "insertText": {"location": {"index": cell_start}, "text": cell_val}
                })

    if fill_requests:
        svc.documents().batchUpdate(
            documentId=args.document_id, body={"requests": fill_requests}
        ).execute()

    # Re-read doc again to style header row
    doc = svc.documents().get(documentId=args.document_id).execute()
    tables = [e for e in doc.get("body", {}).get("content", []) if "table" in e]
    if not tables:
        print(json.dumps({"tableInserted": True, "rows": rows, "cols": cols}))
        return

    table = tables[-1]["table"]
    style_requests = []

    # Bold header text + background color
    header_cells = table["tableRows"][0]["tableCells"]
    for c_idx, cell in enumerate(header_cells):
        cell_start = cell["content"][0]["startIndex"]
        cell_end = cell["content"][-1]["endIndex"]
        # Bold the header text
        style_requests.append({
            "updateTextStyle": {
                "range": {"startIndex": cell_start, "endIndex": cell_end - 1},
                "textStyle": {"bold": True},
                "fields": "bold",
            }
        })

    # Header row background
    rgb = _hex_to_rgb(header_color)
    style_requests.append({
        "updateTableCellStyle": {
            "tableRange": {
                "tableCellLocation": {
                    "tableStartLocation": {"index": tables[-1]["startIndex"]},
                    "rowIndex": 0,
                    "columnIndex": 0,
                },
                "rowSpan": 1,
                "columnSpan": cols,
            },
            "tableCellStyle": {
                "backgroundColor": {
                    "color": {"rgbColor": rgb}
                },
            },
            "fields": "backgroundColor",
        }
    })

    # Pin header row
    style_requests.append({
        "pinTableHeaderRows": {
            "tableStartLocation": {"index": tables[-1]["startIndex"]},
            "pinnedHeaderRowsCount": 1,
        }
    })

    if style_requests:
        svc.documents().batchUpdate(
            documentId=args.document_id, body={"requests": style_requests}
        ).execute()

    print(json.dumps({"tableInserted": True, "rows": rows, "cols": cols, "headerStyled": True}))


def cmd_docs_add_image(args):
    """Insert an inline image into a document."""
    svc = _docs_service()
    idx, _ = _resolve_insert_index(svc, args.document_id, args)

    request = {
        "insertInlineImage": {
            "location": {"index": idx},
            "uri": args.url,
        }
    }
    if args.width or args.height:
        request["insertInlineImage"]["objectSize"] = {}
        if args.width:
            request["insertInlineImage"]["objectSize"]["width"] = _pt(args.width)
        if args.height:
            request["insertInlineImage"]["objectSize"]["height"] = _pt(args.height)

    svc.documents().batchUpdate(
        documentId=args.document_id, body={"requests": [request]}
    ).execute()
    print(json.dumps({"imageInserted": True}))


def cmd_docs_add_section(args):
    """Add a section break + heading."""
    svc = _docs_service()
    idx = _doc_end_index(svc, args.document_id)

    requests = [
        {"insertSectionBreak": {"location": {"index": idx}, "sectionType": "NEXT_PAGE"}},
    ]
    svc.documents().batchUpdate(
        documentId=args.document_id, body={"requests": requests}
    ).execute()

    # Now add the heading text in the new section
    idx = _doc_end_index(svc, args.document_id)
    text = args.title + "\n"
    requests = [
        {"insertText": {"location": {"index": idx}, "text": text}},
        {
            "updateParagraphStyle": {
                "range": {"startIndex": idx, "endIndex": idx + len(text)},
                "paragraphStyle": {"namedStyleType": "HEADING_1"},
                "fields": "namedStyleType",
            }
        },
    ]
    svc.documents().batchUpdate(
        documentId=args.document_id, body={"requests": requests}
    ).execute()
    print(json.dumps({"sectionAdded": True, "title": args.title}))


def cmd_docs_add_list(args):
    """Add a bulleted or numbered list."""
    svc = _docs_service()
    items = _parse_json_arg(args.items, "items")
    if not isinstance(items, list):
        print("ERROR: --items must be a JSON array of strings.", file=sys.stderr)
        sys.exit(1)

    idx, insert_at = _resolve_insert_index(svc, args.document_id, args)
    text = "\n".join(items) + "\n"

    requests = [
        {"insertText": {"location": {"index": idx}, "text": text}},
        {
            "createParagraphBullets": {
                "range": {"startIndex": idx, "endIndex": idx + len(text)},
                "bulletPreset": "BULLET_DISC_CIRCLE_SQUARE" if args.list_type == "bullet"
                else "NUMBERED_DECIMAL_ALPHA_ROMAN",
            }
        },
    ]
    svc.documents().batchUpdate(
        documentId=args.document_id, body={"requests": requests}
    ).execute()
    print(json.dumps({"listInserted": True, "items": len(items), "type": args.list_type, "at": insert_at}))


def cmd_docs_add_page_break(args):
    """Insert a page break."""
    svc = _docs_service()
    idx = _doc_end_index(svc, args.document_id)
    svc.documents().batchUpdate(
        documentId=args.document_id,
        body={"requests": [{"insertPageBreak": {"location": {"index": idx}}}]},
    ).execute()
    print(json.dumps({"pageBreakInserted": True}))


def cmd_docs_add_divider(args):
    """Add a visual divider (paragraph with bottom border)."""
    svc = _docs_service()
    idx = _doc_end_index(svc, args.document_id)

    text = " \n"
    requests = [
        {"insertText": {"location": {"index": idx}, "text": text}},
        {
            "updateParagraphStyle": {
                "range": {"startIndex": idx, "endIndex": idx + len(text)},
                "paragraphStyle": {
                    "borderBottom": {
                        "color": {"color": {"rgbColor": _hex_to_rgb("#dadce0")}},
                        "width": _pt(1),
                        "padding": _pt(6),
                        "dashStyle": "SOLID",
                    },
                    "spaceBelow": _pt(12),
                },
                "fields": "borderBottom,spaceBelow",
            }
        },
    ]
    svc.documents().batchUpdate(
        documentId=args.document_id, body={"requests": requests}
    ).execute()
    print(json.dumps({"dividerInserted": True}))


def cmd_docs_add_header(args):
    """Add a page header."""
    svc = _docs_service()
    requests = [{"createHeader": {"type": "DEFAULT", "sectionBreakLocation": {"index": 0}}}]
    resp = svc.documents().batchUpdate(
        documentId=args.document_id, body={"requests": requests}
    ).execute()
    header_id = resp["replies"][0]["createHeader"]["headerId"]

    # Insert text into the header
    svc.documents().batchUpdate(
        documentId=args.document_id,
        body={"requests": [{"insertText": {"location": {"segmentId": header_id, "index": 0}, "text": args.text}}]},
    ).execute()
    print(json.dumps({"headerCreated": True, "headerId": header_id}))


def cmd_docs_add_footer(args):
    """Add a page footer."""
    svc = _docs_service()
    requests = [{"createFooter": {"type": "DEFAULT", "sectionBreakLocation": {"index": 0}}}]
    resp = svc.documents().batchUpdate(
        documentId=args.document_id, body={"requests": requests}
    ).execute()
    footer_id = resp["replies"][0]["createFooter"]["footerId"]

    svc.documents().batchUpdate(
        documentId=args.document_id,
        body={"requests": [{"insertText": {"location": {"segmentId": footer_id, "index": 0}, "text": args.text}}]},
    ).execute()
    print(json.dumps({"footerCreated": True, "footerId": footer_id}))


def cmd_docs_export(args):
    """Export a document as PDF, DOCX, etc."""
    drive = _drive_service()
    mime_map = {
        "pdf": "application/pdf",
        "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "md": "text/markdown",
        "html": "text/html",
        "epub": "application/epub+zip",
    }
    mime = mime_map.get(args.format)
    if not mime:
        print(f"ERROR: Unsupported format '{args.format}'. Use: {', '.join(mime_map.keys())}", file=sys.stderr)
        sys.exit(1)

    content = drive.files().export(fileId=args.document_id, mimeType=mime).execute()
    out_path = args.output or f"document.{args.format}"
    pathlib.Path(out_path).write_bytes(content)
    print(json.dumps({"exported": out_path, "format": args.format, "bytes": len(content)}))


def cmd_docs_add_tab(args):
    """Add a Google Docs tab and optionally seed it with text."""
    svc = _docs_service()
    requests = [{
        "addDocumentTab": {
            "tabProperties": {
                "title": args.title,
            }
        }
    }]
    resp = svc.documents().batchUpdate(
        documentId=args.document_id, body={"requests": requests}
    ).execute()
    reply = (resp.get("replies") or [{}])[0].get("addDocumentTab", {})
    tab_props = reply.get("tabProperties", {})
    tab_id = tab_props.get("tabId")
    if not tab_id:
        print("ERROR: Docs API did not return a tabId for the new tab", file=sys.stderr)
        sys.exit(1)

    inserted = 0
    if getattr(args, "text", None):
        text = args.text
        if not text.endswith("\n"):
            text += "\n"
        svc.documents().batchUpdate(
            documentId=args.document_id,
            body={
                "requests": [{
                    "insertText": {
                        "text": text,
                        "location": {
                            "tabId": tab_id,
                            "index": 1,
                        },
                    }
                }]
            },
        ).execute()
        inserted = len(text.rstrip("\n"))

    print(json.dumps({
        "documentId": args.document_id,
        "tabId": tab_id,
        "title": args.title,
        "inserted": inserted,
        "url": f"https://docs.google.com/document/d/{args.document_id}/edit?tab={tab_id}",
    }))


def cmd_docs_replace_text(args):
    """Find and replace text in a document."""
    svc = _docs_service()
    request = {
        "replaceAllText": {
            "containsText": {
                "text": args.find,
                "matchCase": not args.ignore_case,
            },
            "replaceText": args.replace,
        }
    }
    resp = svc.documents().batchUpdate(
        documentId=args.document_id, body={"requests": [request]}
    ).execute()
    count = resp.get("replies", [{}])[0].get("replaceAllText", {}).get("occurrencesChanged", 0)
    print(json.dumps({"replaced": count, "find": args.find, "replaceWith": args.replace}))


def cmd_docs_delete_range(args):
    """Delete content between two indices in a document."""
    svc = _docs_service()

    start = args.start_index
    end = args.end_index

    if end <= start:
        print("ERROR: --end must be greater than --start", file=sys.stderr)
        sys.exit(1)

    svc.documents().batchUpdate(
        documentId=args.document_id,
        body={"requests": [{"deleteContentRange": {"range": {"startIndex": start, "endIndex": end}}}]},
    ).execute()
    print(json.dumps({"deleted": True, "startIndex": start, "endIndex": end, "chars": end - start}))


# ── Doc spec validation ──────────────────────────────────────────────
# Valid element types in the rich-doc-builder (Node) RENDERERS map.
_VALID_DOC_ELEMENT_TYPES = {
    "heading", "subtitle", "paragraph", "richParagraph", "accentBar", "divider",
    "kpiRow", "callout", "table", "richTable", "bullets",
    "numberedList", "personaCard", "conceptHeader", "tag",
    "pageBreak", "spacer", "image", "hyperlink", "linkRow",
    "statusLine", "creatorCard",
}

# Common mistakes agents make -- map to correct type.
_DOC_TYPE_ALIASES = {
    "text": "paragraph",
    "list": "bullets",
    "bullet": "bullets",
    "bullet_list": "bullets",
    "bulletList": "bullets",
    "numbered": "numberedList",
    "numbered_list": "numberedList",
    "break": "pageBreak",
    "page_break": "pageBreak",
    "hr": "divider",
    "separator": "divider",
    "h1": "heading",
    "h2": "heading",
    "h3": "heading",
    "kpi": "kpiRow",
    "kpis": "kpiRow",
    "link": "hyperlink",
    "links": "linkRow",
}


def _validate_and_normalize_doc_spec(spec):
    """Validate and normalize a docs build-rich JSON spec.

    Fixes two agent mistakes:
    1. Using {"body": [...]} instead of {"sections": [{"children": [...]}]}
    2. Using invalid element types like "text" or "list"

    Returns the normalized spec. Raises ValueError on unfixable errors.
    """
    if not isinstance(spec, dict):
        raise ValueError("Doc spec must be a JSON object")

    # ── Fix structure: "body" -> "sections"/"children" ──
    if "body" in spec and "sections" not in spec:
        body = spec.pop("body")
        if isinstance(body, list):
            # body is a flat list of elements -> wrap in one section
            spec["sections"] = [{"children": body}]
            print("WARNING: Normalized 'body' array to sections[0].children", file=sys.stderr)
        elif isinstance(body, dict):
            # body might be a single section dict
            children = body.get("children", [])
            spec["sections"] = [{"children": children}]
            print("WARNING: Normalized 'body' object to sections[0].children", file=sys.stderr)

    sections = spec.get("sections")
    if not sections or not isinstance(sections, list):
        raise ValueError(
            "Doc spec requires 'sections' array. "
            "Expected: {\"sections\": [{\"children\": [...elements...]}]}. "
            "Got keys: " + ", ".join(sorted(spec.keys()))
        )

    # ── Validate and fix element types in each section ──
    unknown_types = []
    fixes_applied = []
    for si, section in enumerate(sections):
        if not isinstance(section, dict):
            raise ValueError(f"sections[{si}] must be an object, got {type(section).__name__}")

        children = section.get("children")
        if children is None:
            # Maybe elements are directly in the section dict (wrong nesting)
            # Check if section has element-like keys
            if "type" in section:
                # The section IS an element -- wrap it
                section_copy = dict(section)
                section.clear()
                section["children"] = [section_copy]
                children = section["children"]
                print(f"WARNING: sections[{si}] was an element, wrapped in children", file=sys.stderr)
            elif section.get("heading") or section.get("body"):
                # Shorthand format: {heading: "...", body: "..."} -> normalize to children
                elems = []
                if section.get("heading"):
                    elems.append({"type": "heading", "level": 1, "text": section["heading"]})
                if section.get("body"):
                    elems.append({"type": "paragraph", "text": section["body"]})
                section.clear()
                section["children"] = elems
                children = elems
                print(f"WARNING: sections[{si}] used shorthand {{heading, body}}, normalized to children", file=sys.stderr)
            else:
                section["children"] = []
                children = []

        if not isinstance(children, list):
            raise ValueError(f"sections[{si}].children must be an array")

        for ci, child in enumerate(children):
            if not isinstance(child, dict):
                continue
            elem_type = child.get("type", "")

            # Apply aliases for common agent mistakes
            if elem_type in _DOC_TYPE_ALIASES:
                new_type = _DOC_TYPE_ALIASES[elem_type]
                # For heading aliases, set level if not present
                if elem_type in ("h1", "h2", "h3") and "level" not in child:
                    child["level"] = int(elem_type[1])
                child["type"] = new_type
                fixes_applied.append(f"sections[{si}].children[{ci}]: '{elem_type}' -> '{new_type}'")
                elem_type = new_type

            if elem_type not in _VALID_DOC_ELEMENT_TYPES:
                unknown_types.append(f"sections[{si}].children[{ci}]: '{elem_type}'")

    if fixes_applied:
        print(f"WARNING: Auto-fixed {len(fixes_applied)} element type(s): {'; '.join(fixes_applied)}", file=sys.stderr)

    if unknown_types:
        valid_list = ", ".join(sorted(_VALID_DOC_ELEMENT_TYPES))
        raise ValueError(
            f"Unknown element type(s): {'; '.join(unknown_types)}. "
            f"Valid types: {valid_list}"
        )

    return spec


def _build_rich_document_python(spec, output_path):  # noqa: C901
    """Build a rich .docx from a JSON spec using python-docx (sandbox fallback).

    Supports all element types used in creative reports:
    heading, subtitle, paragraph, accentBar, divider, spacer,
    kpiRow, table, bullets, callout, image, linkRow, hyperlink.
    """
    import shutil as _shutil
    import urllib.request
    from docx import Document
    from docx.shared import Pt, RGBColor, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    def _hex_rgb(hex_color):
        h = (hex_color or "000000").lstrip("#")
        if len(h) != 6:
            h = "000000"
        try:
            return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
        except ValueError:
            return RGBColor(0, 0, 0)

    def _cell_bg(cell, hex_color):
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), (hex_color or "FFFFFF").lstrip("#"))
        tcPr.append(shd)

    def _cell_border(cell, sides):
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcBorders = OxmlElement("w:tcBorders")
        for side, attrs in sides.items():
            el = OxmlElement(f"w:{side}")
            el.set(qn("w:val"), attrs.get("val", "single"))
            el.set(qn("w:sz"), str(attrs.get("sz", 4)))
            el.set(qn("w:color"), str(attrs.get("color", "000000")).lstrip("#"))
            tcBorders.append(el)
        tcPr.append(tcBorders)

    def _cell_margins(cell, top=80, bottom=80, left=120, right=120):
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcMar = OxmlElement("w:tcMar")
        for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
            el = OxmlElement(f"w:{side}")
            el.set(qn("w:w"), str(val))
            el.set(qn("w:type"), "dxa")
            tcMar.append(el)
        tcPr.append(tcMar)

    def _para_spacing(para, before=0, after=0):
        pPr = para._p.get_or_add_pPr()
        spacing = OxmlElement("w:spacing")
        spacing.set(qn("w:before"), str(before))
        spacing.set(qn("w:after"), str(after))
        pPr.append(spacing)

    def _no_borders():
        return {s: {"val": "none", "sz": "0", "color": "FFFFFF"} for s in ("top", "bottom", "left", "right")}

    def _thin_borders(color="DADCE0"):
        c = (color or "DADCE0").lstrip("#")
        return {s: {"val": "single", "sz": "4", "color": c} for s in ("top", "bottom", "left", "right")}

    def _fixed_layout(tbl):
        tbl_pr = tbl._tbl.tblPr
        if tbl_pr is None:
            tbl_pr = OxmlElement("w:tblPr")
            tbl._tbl.insert(0, tbl_pr)
        tbl_layout = OxmlElement("w:tblLayout")
        tbl_layout.set(qn("w:type"), "fixed")
        tbl_pr.append(tbl_layout)

    def _hyperlink_run(para, url, text):
        r_id = para.part.relate_to(
            url,
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
            is_external=True,
        )
        hyperlink = OxmlElement("w:hyperlink")
        hyperlink.set(qn("r:id"), r_id)
        wr = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        color_el = OxmlElement("w:color")
        color_el.set(qn("w:val"), "1155CC")
        rPr.append(color_el)
        u_el = OxmlElement("w:u")
        u_el.set(qn("w:val"), "single")
        rPr.append(u_el)
        sz_el = OxmlElement("w:sz")
        sz_el.set(qn("w:val"), "22")
        rPr.append(sz_el)
        wr.append(rPr)
        t_el = OxmlElement("w:t")
        t_el.text = text
        wr.append(t_el)
        hyperlink.append(wr)
        para._p.append(hyperlink)

    def _download_img(url, tmp_dir_path):
        import hashlib
        name = hashlib.md5(url.encode()).hexdigest()[:12]
        ext = url.split("?")[0].rsplit(".", 1)[-1].lower()
        if ext not in ("jpg", "jpeg", "png", "gif", "bmp"):
            ext = "jpg"
        dest = pathlib.Path(tmp_dir_path) / f"img_{name}.{ext}"
        if dest.exists():
            return str(dest)
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Hermes/1.0"})
            with urllib.request.urlopen(req, timeout=15) as resp:
                dest.write_bytes(resp.read())
            return str(dest)
        except Exception:
            return None

    theme = {
        "dark": "1A1A2E",
        "accent": "E94560",
        "accent2": "0F3460",
        "lightBg": "F5F5F5",
        "medGray": "666666",
    }
    for k, v in (spec.get("theme") or {}).items():
        theme[k] = str(v).lstrip("#")

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11)
    sec.left_margin = Inches(0.8)
    sec.right_margin = Inches(0.8)
    sec.top_margin = Inches(0.7)
    sec.bottom_margin = Inches(0.7)
    content_width = sec.page_width - sec.left_margin - sec.right_margin

    tmp_img_dir = tempfile.mkdtemp(prefix="docx_imgs_")
    heading_pt = [15, 11.5, 14, 12, 11, 10]

    def render_heading(e):
        level = max(1, min(6, e.get("level", 1)))
        pt_val = heading_pt[level - 1]
        # Google Docs ALWAYS overrides font size on heading-styled paragraphs
        # during .docx import. Use plain paragraphs with bold text instead.
        # Set pStyle to "Heading N" in XML so Google Docs outline picks them up,
        # but set the font size explicitly on the run (Google Docs respects
        # run-level size when pStyle is set via XML rather than python-docx API).
        para = doc.add_paragraph()
        pPr = para._p.get_or_add_pPr()
        pStyle = OxmlElement("w:pStyle")
        pStyle.set(qn("w:val"), f"Heading{level}")
        # Insert pStyle as first child of pPr
        pPr.insert(0, pStyle)
        run = para.add_run(e.get("text", ""))
        run.bold = True
        run.font.size = Pt(pt_val)
        run.font.color.rgb = _hex_rgb("1A1A2E")
        # Force size via XML to ensure it sticks
        rPr = run._r.get_or_add_rPr()
        half_pts = str(int(pt_val * 2))
        for tag in ("w:sz", "w:szCs"):
            existing = rPr.find(qn(tag))
            if existing is not None:
                rPr.remove(existing)
            el = OxmlElement(tag)
            el.set(qn("w:val"), half_pts)
            rPr.append(el)
        _para_spacing(para, before=240, after=80)

    def render_subtitle(e):
        para = doc.add_paragraph()
        run = para.add_run(e.get("text", ""))
        run.font.size = Pt(14)
        run.font.color.rgb = _hex_rgb(e.get("color") or theme["medGray"])
        _para_spacing(para, before=0, after=160)

    def render_paragraph(e):
        para = doc.add_paragraph()
        runs = e.get("runs") or []
        if isinstance(runs, str):
            runs = [{"text": runs}]
        if not runs and e.get("text"):
            runs = [{"text": e["text"]}]
        for r in runs:
            if isinstance(r, str):
                run = para.add_run(r)
                run.font.size = Pt(11)
            else:
                run = para.add_run(r.get("text", ""))
                if r.get("bold"):
                    run.bold = True
                if r.get("italic"):
                    run.italic = True
                if r.get("color"):
                    run.font.color.rgb = _hex_rgb(r["color"])
                run.font.size = Pt(r["size"] if r.get("size") else 11)
        _para_spacing(para, before=40, after=80)

    def render_rich_paragraph(e):
        para = doc.add_paragraph()
        bg = e.get("bg")
        if bg:
            shd = OxmlElement("w:shd")
            shd.set(qn("w:fill"), bg.lstrip("#"))
            shd.set(qn("w:val"), "clear")
            para._element.get_or_add_pPr().append(shd)
        for run_data in (e.get("runs") or []):
            r = para.add_run(run_data.get("text", ""))
            if run_data.get("bold"):
                r.bold = True
            if run_data.get("italic"):
                r.italic = True
            if run_data.get("size"):
                r.font.size = Pt(run_data["size"])
            if run_data.get("color"):
                r.font.color.rgb = _hex_rgb(run_data["color"])
            if run_data.get("font"):
                r.font.name = run_data["font"]
            # Run-level background (inline chip/highlight)
            run_bg = run_data.get("bg")
            if run_bg:
                bg_hex = str(run_bg).lstrip("#").lower()
                rPr = r._r.get_or_add_rPr()
                # w:highlight MUST come first for Google Docs to pick it up
                _HIGHLIGHT_MAP = {
                    "7b1fa2": "magenta", "6a1b9a": "magenta",
                    "e65100": "darkYellow", "c62828": "red",
                    "1565c0": "blue", "00695c": "cyan",
                    "0f3460": "darkBlue", "3949ab": "blue",
                    "2e7d32": "green",
                }
                hl_name = _HIGHLIGHT_MAP.get(bg_hex)
                if hl_name:
                    hl_el = OxmlElement("w:highlight")
                    hl_el.set(qn("w:val"), hl_name)
                    rPr.insert(0, hl_el)
                # w:shd as fallback for Word/LibreOffice (exact color)
                shd_el = OxmlElement("w:shd")
                shd_el.set(qn("w:val"), "clear")
                shd_el.set(qn("w:color"), "auto")
                shd_el.set(qn("w:fill"), bg_hex)
                rPr.append(shd_el)

    def render_accent_bar(e):
        para = doc.add_paragraph()
        pPr = para._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        color = (e.get("color") or theme["accent"]).lstrip("#")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "18")
        bottom.set(qn("w:color"), color)
        pBdr.append(bottom)
        pPr.append(pBdr)
        _para_spacing(para, before=120, after=80)

    def render_divider(e):
        para = doc.add_paragraph()
        pPr = para._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "6")
        bottom.set(qn("w:color"), (theme.get("lightBg") or "E0E0E0").lstrip("#"))
        pBdr.append(bottom)
        pPr.append(pBdr)
        _para_spacing(para, before=80, after=80)

    def render_spacer(e):
        para = doc.add_paragraph()
        _para_spacing(para, before=int(e.get("height", 12) * 20), after=0)

    def render_kpi_row(e):
        items = e.get("items") or []
        if not items:
            return
        n = len(items)
        col_w = content_width // n
        tbl = doc.add_table(rows=2, cols=n)
        _fixed_layout(tbl)
        tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
        for ci, item in enumerate(items):
            bg = (item.get("bg") or theme["accent2"]).lstrip("#")
            fg = (item.get("textColor") or "FFFFFF").lstrip("#")
            for ri, (text, bold, pt) in enumerate([(str(item.get("value", "")), True, 22),
                                                    (str(item.get("label", "")), False, 10)]):
                cell = tbl.rows[ri].cells[ci]
                cell.width = col_w
                _cell_bg(cell, bg)
                _cell_margins(cell)
                _cell_border(cell, _no_borders())
                para = cell.paragraphs[0]
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run = para.add_run(text)
                run.bold = bold
                run.font.size = Pt(pt)
                run.font.color.rgb = _hex_rgb(fg)
        doc.add_paragraph()

    def render_table(e):
        headers = e.get("headers") or []
        rows = e.get("rows") or []
        # Support both legacy nested style object and new flat properties
        style = e.get("style") or {}
        hdr_bg = (e.get("headerBg") or style.get("headerBg") or theme["dark"]).lstrip("#")
        hdr_fg = (e.get("headerColor") or style.get("headerTextColor") or "FFFFFF").lstrip("#")
        hdr_size = e.get("headerSize") or style.get("headerSize") or 10
        font_size = e.get("fontSize") or style.get("fontSize") or 10
        row_bg_default = (e.get("rowBg") or style.get("rowBg") or "").lstrip("#")
        alt_row_bg = (e.get("altRowBg") or style.get("altRowBg") or "").lstrip("#")
        # Legacy zebra support
        if not alt_row_bg and style.get("zebra", False):
            alt_row_bg = (style.get("zebraColor") or "F8F9FA").lstrip("#")
        status_bold = e.get("statusBold", False)
        total_cols = len(headers) or (len(rows[0]) if rows else 1)
        col_w = content_width // total_cols
        tbl = doc.add_table(rows=0, cols=total_cols)
        _fixed_layout(tbl)
        tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
        if headers:
            hdr_row = tbl.add_row()
            for ci, h in enumerate(headers):
                cell = hdr_row.cells[ci]
                cell.width = col_w
                _cell_bg(cell, hdr_bg)
                _cell_margins(cell)
                _cell_border(cell, _thin_borders(hdr_bg))
                para = cell.paragraphs[0]
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run = para.add_run(str(h))
                run.bold = True
                run.font.size = Pt(hdr_size)
                run.font.color.rgb = _hex_rgb(hdr_fg)
        for ri, row in enumerate(rows):
            data_row = tbl.add_row()
            if alt_row_bg and ri % 2 == 1:
                effective_bg = alt_row_bg
            elif row_bg_default:
                effective_bg = row_bg_default
            else:
                effective_bg = None
            last_ci = total_cols - 1
            for ci in range(total_cols):
                val = row[ci] if ci < len(row) else ""
                cell = data_row.cells[ci]
                cell.width = col_w
                if effective_bg:
                    _cell_bg(cell, effective_bg)
                _cell_margins(cell)
                _cell_border(cell, _thin_borders())
                run = cell.paragraphs[0].add_run(str(val))
                run.font.size = Pt(font_size)
                if status_bold and ci == last_ci:
                    run.bold = True
        doc.add_paragraph()

    def render_rich_table(e):
        rows = e.get("rows") or []
        if not rows:
            return
        total_cols = max(len(r) for r in rows)
        total_rows = len(rows)
        col_w = content_width // total_cols if total_cols else content_width
        tbl = doc.add_table(rows=total_rows, cols=total_cols)
        _fixed_layout(tbl)
        tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
        for ri, row in enumerate(rows):
            for ci in range(total_cols):
                cell_def = row[ci] if ci < len(row) else {}
                if isinstance(cell_def, str):
                    cell_def = {"text": cell_def}
                cell = tbl.rows[ri].cells[ci]
                cell.width = col_w
                bg = (cell_def.get("bg") or "FFFFFF").lstrip("#")
                fg = (cell_def.get("color") or "000000").lstrip("#")
                size = cell_def.get("size") or 11
                bold = cell_def.get("bold", False)
                text = cell_def.get("text", "")
                _cell_bg(cell, bg)
                _cell_margins(cell)
                _cell_border(cell, _no_borders())
                # Split on \n to render each line as a separate paragraph in the cell
                # First line uses cell size, subsequent lines use 60% size (label)
                lines = str(text).split("\n") if "\n" in str(text) else [str(text)]
                for li, line in enumerate(lines):
                    if li == 0:
                        para = cell.paragraphs[0]
                    else:
                        para = cell.add_paragraph()
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    run = para.add_run(line)
                    if li == 0:
                        run.bold = bold
                        run.font.size = Pt(size)
                    else:
                        run.bold = False
                        run.font.size = Pt(max(7, int(size * 0.55)))
                    run.font.color.rgb = _hex_rgb(fg)
        doc.add_paragraph()

    def render_bullets(e):
        for item in (e.get("items") or []):
            para = doc.add_paragraph(style="List Bullet")
            run = para.add_run(str(item))
            run.font.size = Pt(11)
            _para_spacing(para, before=20, after=20)

    def render_callout(e):
        bg = (e.get("bg") or theme["lightBg"]).lstrip("#")
        border_color = (e.get("borderColor") or bg).lstrip("#")
        title = e.get("title", "")
        body = e.get("body", "")
        tbl = doc.add_table(rows=1, cols=1)
        _fixed_layout(tbl)
        cell = tbl.rows[0].cells[0]
        cell.width = content_width
        _cell_bg(cell, bg)
        _cell_margins(cell, top=120, bottom=120, left=200, right=200)
        _cell_border(cell, {
            "top":    {"val": "single", "sz": "4",  "color": border_color},
            "bottom": {"val": "single", "sz": "4",  "color": border_color},
            "left":   {"val": "single", "sz": "12", "color": border_color},
            "right":  {"val": "single", "sz": "4",  "color": border_color},
        })
        if title:
            para = cell.add_paragraph()
            run = para.add_run(title)
            run.bold = True
            run.font.size = Pt(11)
            _para_spacing(para, before=80, after=40)
        if body:
            para = cell.add_paragraph()
            run = para.add_run(body)
            run.font.size = Pt(10)
            _para_spacing(para, before=0, after=80)
        for para in list(cell.paragraphs):
            if not para.text and len(cell.paragraphs) > 1:
                para._p.getparent().remove(para._p)
                break
        doc.add_paragraph()

    def render_image(e):
        img_path = e.get("path", "")
        img_url = e.get("url", "")
        width_in = e.get("width", 5)
        resolved = None
        if img_path and pathlib.Path(img_path).exists():
            resolved = img_path
        elif img_url:
            resolved = _download_img(img_url, tmp_img_dir)
        if not resolved:
            para = doc.add_paragraph()
            run = para.add_run(f"[Image not available: {img_path or img_url}]")
            run.italic = True
            run.font.color.rgb = _hex_rgb("CC0000")
            return
        try:
            doc.add_picture(resolved, width=Inches(min(width_in, 6.9)))
        except Exception as exc:
            para = doc.add_paragraph()
            run = para.add_run(f"[Image load error: {exc}]")
            run.italic = True
            run.font.color.rgb = _hex_rgb("CC0000")

    def render_link_row(e):
        links = e.get("links") or []
        if not links:
            return
        para = doc.add_paragraph()
        first = True
        for lnk in links:
            if not first:
                sep = para.add_run("  |  ")
                sep.font.size = Pt(11)
                sep.font.color.rgb = _hex_rgb("999999")
            first = False
            url = lnk.get("url", "")
            text = lnk.get("text") or url
            if url:
                _hyperlink_run(para, url, text)
            else:
                run = para.add_run(text)
                run.font.size = Pt(11)
        _para_spacing(para, before=40, after=80)

    def render_hyperlink(e):
        url = e.get("url", "")
        text = e.get("text") or url
        if not url:
            para = doc.add_paragraph()
            run = para.add_run("[Link: no URL]")
            run.italic = True
            return
        para = doc.add_paragraph()
        _hyperlink_run(para, url, text)
        _para_spacing(para, before=40, after=80)

    def render_page_break():
        para = doc.add_paragraph()
        run = para.add_run()
        run.add_break(__import__("docx").enum.text.WD_BREAK.PAGE)

    renderers = {
        "heading":        render_heading,
        "subtitle":       render_subtitle,
        "paragraph":      render_paragraph,
        "richParagraph":  render_rich_paragraph,
        "accentBar":      render_accent_bar,
        "divider":        render_divider,
        "spacer":         render_spacer,
        "kpiRow":         render_kpi_row,
        "table":          render_table,
        "richTable":      render_rich_table,
        "bullets":        render_bullets,
        "numberedList":   render_bullets,
        "callout":        render_callout,
        "image":          render_image,
        "linkRow":        render_link_row,
        "hyperlink":      render_hyperlink,
        "pageBreak":      lambda e: render_page_break(),
    }

    try:
        for si, section_data in enumerate(spec.get("sections") or []):
            if si > 0 and section_data.get("pageBreak") is not False:
                render_page_break()
            for child in (section_data.get("children") or []):
                fn = renderers.get(child.get("type", ""))
                if fn:
                    fn(child)
        doc.save(str(output_path))
    finally:
        _shutil.rmtree(tmp_img_dir, ignore_errors=True)

    return output_path


def _build_rich_document(spec, output_path):
    """Build a rich .docx file from a JSON spec.

    Tries Node.js (docx-js) first for full fidelity. Falls back to
    python-docx when node is not available (e.g. Docker sandbox on Linux).
    """
    import shutil
    import subprocess

    # Validate and normalize spec before building (fixes agent mistakes)
    spec = _validate_and_normalize_doc_spec(spec)

    if not shutil.which("node"):
        return _build_rich_document_python(spec, output_path)

    builder = SCRIPTS_DIR / "rich-doc-builder" / "index.js"
    if not builder.exists():
        return _build_rich_document_python(spec, output_path)

    tmp_dir = tempfile.mkdtemp()
    spec_file = pathlib.Path(tmp_dir) / "spec.json"
    spec_file.write_text(json.dumps(spec))
    try:
        result = subprocess.run(
            ["node", str(builder), "--spec", str(spec_file), "--output", str(output_path)],
            capture_output=True, text=True, timeout=60,
        )
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    if result.returncode != 0:
        raise RuntimeError(f"Rich doc builder failed: {result.stderr.strip()}")
    return output_path


def _normalize_pptx_chart_categories(pptx_path):
    """Rewrite one-level chart categories for Google Slides compatibility.

    PptxGenJS 3.x serializes even a flat label list as multiLvlStrRef. Google
    Slides imports that chart but replaces the category labels with 1..N.
    A true single-level list is equivalent OOXML as strRef/strCache and is
    preserved by both PowerPoint/LibreOffice and Google Slides.
    """
    import os
    import zipfile

    source = pathlib.Path(pptx_path)
    replacement_count = 0
    temp_path = source.with_name(f".{source.name}.{uuid.uuid4().hex}.tmp")
    pattern = re.compile(
        r"<c:multiLvlStrRef>(.*?)<c:multiLvlStrCache>(.*?)"
        r"</c:multiLvlStrCache>\s*</c:multiLvlStrRef>",
        re.DOTALL,
    )

    def normalize(match):
        nonlocal replacement_count
        cache = match.group(2)
        levels = re.findall(r"<c:lvl>(.*?)</c:lvl>", cache, re.DOTALL)
        if len(levels) != 1:
            return match.group(0)
        cache_prefix = re.sub(
            r"<c:lvl>.*?</c:lvl>", "", cache, flags=re.DOTALL
        )
        replacement_count += 1
        return (
            "<c:strRef>" + match.group(1) + "<c:strCache>" +
            cache_prefix + levels[0] + "</c:strCache></c:strRef>"
        )

    try:
        with zipfile.ZipFile(source, "r") as src, zipfile.ZipFile(
            temp_path, "w"
        ) as dst:
            for info in src.infolist():
                data = src.read(info.filename)
                if info.filename.startswith("ppt/charts/chart") and info.filename.endswith(".xml"):
                    text = data.decode("utf-8")
                    data = pattern.sub(normalize, text).encode("utf-8")
                dst.writestr(info, data)
        os.replace(temp_path, source)
    finally:
        if temp_path.exists():
            temp_path.unlink()
    return replacement_count


def _build_rich_presentation(spec, output_path):
    """Build a rich .pptx file from a JSON spec using pptxgenjs (Node).

    Returns (output_path, spec_warnings) where spec_warnings is a list of
    warning strings parsed from the builder's stderr output.
    """
    import shutil
    import subprocess

    builder = SCRIPTS_DIR / "rich-slide-builder" / "index.js"
    if not shutil.which("node"):
        raise RuntimeError("Node.js is required for rich presentation building but 'node' was not found in PATH")
    if not builder.exists():
        raise RuntimeError(f"Rich slide builder not found at {builder}")

    tmp_dir = tempfile.mkdtemp()
    spec_file = pathlib.Path(tmp_dir) / "spec.json"
    spec_file.write_text(json.dumps(spec))
    try:
        result = subprocess.run(
            ["node", str(builder), "--spec", str(spec_file), "--output", str(output_path)],
            capture_output=True, text=True, timeout=120,
        )
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    if result.returncode != 0:
        raise RuntimeError(f"Rich slide builder failed: {result.stderr.strip()}")

    _normalize_pptx_chart_categories(output_path)

    # Parse spec warnings from stderr lines
    spec_warnings = []
    in_warnings = False
    for line in result.stderr.splitlines():
        if "SPEC WARNINGS" in line or line.strip().startswith("[SPEC WARNINGS"):
            in_warnings = True
            continue
        if in_warnings:
            stripped = line.strip()
            if not stripped or stripped.startswith("Fix these"):
                in_warnings = False
                continue
            # Strip leading "  N. " numbering
            clean_line = re.sub(r"^\s*\d+\.\s*", "", stripped)
            if clean_line:
                spec_warnings.append(clean_line)

    # Also forward non-warning stderr lines to our stderr
    for line in result.stderr.splitlines():
        if "SPEC WARNINGS" not in line and not line.strip().startswith("Fix these"):
            if not re.match(r"^\s*\d+\.\s+", line.strip()):
                print(line, file=sys.stderr)

    return output_path, spec_warnings


def _upload_pptx_to_drive(pptx_path, title, folder_id=None, convert=True):
    """Upload .pptx to Drive. By default converts to a NATIVE Google Slides
    presentation (editable, works with slides get/export/thumbnails).
    Pass convert=False to keep the raw .pptx file."""
    from googleapiclient.http import MediaFileUpload
    drive = _drive_service()

    metadata = {
        "name": title,
        "mimeType": ("application/vnd.google-apps.presentation" if convert else
                     "application/vnd.openxmlformats-officedocument.presentationml.presentation"),
    }
    if folder_id:
        metadata["parents"] = [folder_id]

    media = MediaFileUpload(
        str(pptx_path),
        mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        resumable=True,
    )
    uploaded = drive.files().create(
        body=metadata,
        media_body=media,
        fields="id, name, webViewLink",
    ).execute()
    return uploaded


def _upload_docx_as_doc(docx_path, title, folder_id=None):
    """Upload .docx to Drive, converting to Google Docs. Returns file metadata."""
    from googleapiclient.http import MediaFileUpload
    drive = _drive_service()

    metadata = {
        "name": title,
        "mimeType": "application/vnd.google-apps.document",
    }
    if folder_id:
        metadata["parents"] = [folder_id]

    media = MediaFileUpload(
        str(docx_path),
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        resumable=True,
    )
    uploaded = drive.files().create(
        body=metadata,
        media_body=media,
        fields="id, name, webViewLink",
    ).execute()
    return uploaded


def _read_spec(args):
    """Read JSON spec from --spec (inline JSON), --spec-file, or stdin."""
    if hasattr(args, "spec") and args.spec:
        try:
            return json.loads(args.spec)
        except json.JSONDecodeError as e:
            print(f"ERROR: Invalid JSON for --spec: {e}", file=sys.stderr)
            sys.exit(1)
    if hasattr(args, "spec_file") and args.spec_file:
        p = pathlib.Path(args.spec_file)
        if not p.exists():
            print(f"ERROR: Spec file not found: {args.spec_file}", file=sys.stderr)
            sys.exit(1)
        return json.loads(p.read_text())
    else:
        data = sys.stdin.read()
        if not data.strip():
            print("ERROR: No spec provided. Use --spec, --spec-file, or pipe JSON to stdin.", file=sys.stderr)
            sys.exit(1)
        try:
            return json.loads(data)
        except json.JSONDecodeError as e:
            print(f"ERROR: Invalid JSON from stdin: {e}", file=sys.stderr)
            sys.exit(1)


def _link_share_file(file_id, role="reader"):
    """Make a Drive file link-shareable. Returns share URL.

    Supports shared-drive files and preserves the requested role.
    """
    drive = _drive_service()
    drive.permissions().create(
        fileId=file_id,
        body={"type": "anyone", "role": role},
        fields="id",
        supportsAllDrives=True,
    ).execute()
    info = drive.files().get(
        fileId=file_id,
        fields="webViewLink",
        supportsAllDrives=True,
    ).execute()
    return info["webViewLink"]


def cmd_docs_build_rich(args):
    """Build a rich document from JSON spec, upload to Drive as Google Doc.

    With --doc-id: replaces the content of an existing Google Doc (keeps same URL).
    Without --doc-id: creates a new Google Doc.
    """
    spec = _read_spec(args)
    title = args.title or spec.get("title", "Untitled Document")

    # Build .docx locally
    if args.output:
        output_path = pathlib.Path(args.output)
        _build_rich_document(spec, str(output_path))
        print(json.dumps({"localPath": str(output_path), "title": title}))
        return

    with tempfile.TemporaryDirectory() as tmp_dir:
        output_path = pathlib.Path(tmp_dir) / f"{title}.docx"
        _build_rich_document(spec, str(output_path))

        doc_id = getattr(args, "doc_id", None)

        if doc_id:
            # Update existing doc -- replace content via Drive API
            from googleapiclient.http import MediaFileUpload
            drive = _drive_service()
            media = MediaFileUpload(
                str(output_path),
                mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                resumable=True,
            )
            drive.files().update(
                fileId=doc_id,
                media_body=media,
            ).execute()
            url = f"https://docs.google.com/document/d/{doc_id}/edit"
            result = {"documentId": doc_id, "url": url, "title": title, "updated": True}
        else:
            # Create new doc
            uploaded = _upload_docx_as_doc(str(output_path), title, folder_id=args.folder)
            doc_id = uploaded["id"]
            _auto_share_org(doc_id)
            url = uploaded.get("webViewLink", f"https://docs.google.com/document/d/{doc_id}/edit")
            result = {"documentId": doc_id, "url": url, "title": title, "orgShared": True}

        if args.link_share:
            result["linkShare"] = _link_share_file(doc_id)

        if args.share:
            drive = _drive_service()
            drive.permissions().create(
                fileId=doc_id,
                body={"type": "user", "role": "reader", "emailAddress": args.share},
                sendNotificationEmail=True,
                fields="id",
            ).execute()
            result["sharedWith"] = args.share

    print(json.dumps(result, indent=2))


def cmd_docs_build_rich_batch(args):
    """Build multiple rich documents in parallel from JSON spec array."""
    from concurrent.futures import ThreadPoolExecutor, as_completed

    specs = _read_spec(args)
    if not isinstance(specs, list):
        print("ERROR: Batch spec must be a JSON array of specs.", file=sys.stderr)
        sys.exit(1)

    max_workers = args.parallel
    results = {"total": len(specs), "succeeded": 0, "failed": 0, "documents": []}

    def build_one(spec):
        title = spec.get("title", "Untitled Document")
        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp_path = pathlib.Path(tmp_dir) / f"{title}.docx"
            try:
                _build_rich_document(spec, str(tmp_path))
                uploaded = _upload_docx_as_doc(str(tmp_path), title, folder_id=args.folder)
                doc_id = uploaded["id"]
                _auto_share_org(doc_id)
                url = uploaded.get("webViewLink", f"https://docs.google.com/document/d/{doc_id}/edit")
                entry = {"documentId": doc_id, "url": url, "title": title, "orgShared": True}
                if args.link_share:
                    entry["linkShare"] = _link_share_file(doc_id)
                if hasattr(args, "share") and args.share:
                    drive = _drive_service()
                    drive.permissions().create(
                        fileId=doc_id,
                        body={"type": "user", "role": "reader", "emailAddress": args.share},
                        sendNotificationEmail=True,
                        fields="id",
                    ).execute()
                    entry["sharedWith"] = args.share
                return entry
            except Exception as e:
                return {"title": title, "error": str(e)}

    with ThreadPoolExecutor(max_workers=max_workers) as pool:
        futures = {pool.submit(build_one, s): s for s in specs}
        for future in as_completed(futures):
            entry = future.result()
            if "error" in entry:
                results["failed"] += 1
            else:
                results["succeeded"] += 1
            results["documents"].append(entry)

    print(json.dumps(results, indent=2))


# ============================================================
# SHEETS commands
# ============================================================

def cmd_sheets_create(args):
    """Create a new spreadsheet."""
    svc = _sheets_service()
    body = {
        "properties": {"title": args.title},
        "sheets": [{"properties": {"title": "Sheet1"}}],
    }
    if args.frozen_rows:
        body["sheets"][0]["properties"]["gridProperties"] = {
            "frozenRowCount": args.frozen_rows
        }
    ss = svc.spreadsheets().create(body=body).execute()
    ss_id = ss["spreadsheetId"]

    folder_id = getattr(args, "folder", None)
    if folder_id:
        drive = _drive_service()
        drive.files().update(
            fileId=ss_id,
            addParents=folder_id,
            removeParents="root",
            fields="id, parents",
        ).execute()

    url = f"https://docs.google.com/spreadsheets/d/{ss_id}/edit"
    print(json.dumps({"spreadsheetId": ss_id, "url": url, "folder": folder_id}))


def cmd_sheets_get(args):
    """Get spreadsheet metadata and sheet list."""
    svc = _sheets_service()
    ss = svc.spreadsheets().get(spreadsheetId=args.spreadsheet_id).execute()
    summary = {
        "spreadsheetId": ss["spreadsheetId"],
        "title": ss["properties"]["title"],
        "url": f"https://docs.google.com/spreadsheets/d/{ss['spreadsheetId']}/edit",
        "sheets": [
            {
                "sheetId": s["properties"]["sheetId"],
                "title": s["properties"]["title"],
                "rowCount": s["properties"].get("gridProperties", {}).get("rowCount"),
                "columnCount": s["properties"].get("gridProperties", {}).get("columnCount"),
            }
            for s in ss.get("sheets", [])
        ],
    }
    print(json.dumps(summary, indent=2))


def cmd_sheets_read(args):
    """Read data from a spreadsheet."""
    svc = _sheets_service()
    range_str = args.range or "Sheet1"
    render_map = {"formatted": "FORMATTED_VALUE", "raw": "UNFORMATTED_VALUE", "formula": "FORMULA"}
    render = render_map.get(args.render, "FORMATTED_VALUE")

    result = svc.spreadsheets().values().get(
        spreadsheetId=args.spreadsheet_id,
        range=range_str,
        valueRenderOption=render,
    ).execute()
    print(json.dumps(result.get("values", []), indent=2))


def cmd_sheets_write(args):
    """Write data to a spreadsheet."""
    svc = _sheets_service()
    data = _parse_json_arg(args.data, "data")
    input_option = "RAW" if args.input_type == "raw" else "USER_ENTERED"

    result = svc.spreadsheets().values().update(
        spreadsheetId=args.spreadsheet_id,
        range=args.range,
        valueInputOption=input_option,
        body={"values": data},
    ).execute()
    print(json.dumps({
        "updatedRange": result.get("updatedRange"),
        "updatedRows": result.get("updatedRows"),
        "updatedCells": result.get("updatedCells"),
    }))


def cmd_sheets_format(args):
    """Format cells in a spreadsheet."""
    svc = _sheets_service()
    style = _parse_json_arg(args.style, "style")

    # Parse range like A1:D1 to grid range
    grid_range = _parse_a1_to_grid(args.spreadsheet_id, args.range, svc)

    # Build a PRECISE field mask so untouched properties are preserved.
    # A blanket "userEnteredFormat" mask would erase every format property
    # not present in cell_format (bg, number format, wrap, ...).
    cell_format = {}
    fields = []
    if style.get("bold") is not None:
        cell_format.setdefault("textFormat", {})["bold"] = bool(style["bold"])
        fields.append("userEnteredFormat.textFormat.bold")
    if style.get("italic") is not None:
        cell_format.setdefault("textFormat", {})["italic"] = bool(style["italic"])
        fields.append("userEnteredFormat.textFormat.italic")
    if style.get("fontSize"):
        cell_format.setdefault("textFormat", {})["fontSize"] = style["fontSize"]
        fields.append("userEnteredFormat.textFormat.fontSize")
    if style.get("fontFamily"):
        cell_format.setdefault("textFormat", {})["fontFamily"] = style["fontFamily"]
        fields.append("userEnteredFormat.textFormat.fontFamily")
    if style.get("textColor"):
        cell_format.setdefault("textFormat", {})["foregroundColorStyle"] = {
            "rgbColor": _hex_to_rgb(style["textColor"])
        }
        fields.append("userEnteredFormat.textFormat.foregroundColorStyle")
    if style.get("backgroundColor"):
        cell_format["backgroundColorStyle"] = {
            "rgbColor": _hex_to_rgb(style["backgroundColor"])
        }
        fields.append("userEnteredFormat.backgroundColorStyle")
    if style.get("horizontalAlignment"):
        cell_format["horizontalAlignment"] = style["horizontalAlignment"]
        fields.append("userEnteredFormat.horizontalAlignment")
    if style.get("numberFormat"):
        cell_format["numberFormat"] = style["numberFormat"]
        fields.append("userEnteredFormat.numberFormat")
    if style.get("wrapStrategy"):
        cell_format["wrapStrategy"] = style["wrapStrategy"]
        fields.append("userEnteredFormat.wrapStrategy")

    if not fields:
        print(json.dumps({"formatted": args.range, "note": "no style keys recognized"}))
        return

    requests = [{
        "repeatCell": {
            "range": grid_range,
            "cell": {"userEnteredFormat": cell_format},
            "fields": ",".join(fields),
        }
    }]

    svc.spreadsheets().batchUpdate(
        spreadsheetId=args.spreadsheet_id, body={"requests": requests}
    ).execute()
    print(json.dumps({"formatted": args.range}))


def _parse_a1_to_grid(spreadsheet_id, a1_range, svc):
    """Parse A1 notation (e.g. 'Sheet1!A1:D5') to a GridRange dict."""
    import re

    sheet_title = "Sheet1"
    cell_range = a1_range
    if "!" in a1_range:
        sheet_title, cell_range = a1_range.split("!", 1)
        sheet_title = sheet_title.strip("'")

    # Get sheet ID from title
    ss = svc.spreadsheets().get(spreadsheetId=spreadsheet_id, fields="sheets.properties").execute()
    sheet_id = 0
    for s in ss.get("sheets", []):
        if s["properties"]["title"] == sheet_title:
            sheet_id = s["properties"]["sheetId"]
            break

    # Parse A1:B2 -> column/row indices
    match = re.match(r"([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?", cell_range)
    if not match:
        return {"sheetId": sheet_id}

    def col_to_idx(col_str):
        idx = 0
        for c in col_str:
            idx = idx * 26 + (ord(c) - ord("A") + 1)
        return idx - 1

    start_col = col_to_idx(match.group(1))
    start_row = int(match.group(2)) - 1
    end_col = col_to_idx(match.group(3)) + 1 if match.group(3) else start_col + 1
    end_row = int(match.group(4)) if match.group(4) else start_row + 1

    return {
        "sheetId": sheet_id,
        "startRowIndex": start_row,
        "endRowIndex": end_row,
        "startColumnIndex": start_col,
        "endColumnIndex": end_col,
    }


def cmd_sheets_add_chart(args):
    """Add a native chart to a spreadsheet."""
    svc = _sheets_service()
    grid_range = _parse_a1_to_grid(args.spreadsheet_id, args.range, svc)

    chart_type_map = {
        "bar": "BAR", "line": "LINE", "pie": "PIE",
        "column": "COLUMN", "area": "AREA", "scatter": "SCATTER",
    }
    chart_type = chart_type_map.get(args.chart_type, "BAR")

    # Split range: first column = domain, rest = series
    start_col = grid_range["startColumnIndex"]
    end_col = grid_range["endColumnIndex"]

    domain_range = {**grid_range, "startColumnIndex": start_col, "endColumnIndex": start_col + 1}
    series_list = []
    for col in range(start_col + 1, end_col):
        series_list.append({
            "series": {"sourceRange": {"sources": [{**grid_range, "startColumnIndex": col, "endColumnIndex": col + 1}]}},
            "targetAxis": "BOTTOM_AXIS" if chart_type == "BAR" else "LEFT_AXIS",
        })

    chart_spec = {
        "basicChart": {
            "chartType": chart_type,
            "legendPosition": "BOTTOM_LEGEND",
            "domains": [{"domain": {"sourceRange": {"sources": [domain_range]}}}],
            "series": series_list,
            "headerCount": 1,
        }
    }

    if chart_type == "PIE":
        chart_spec = {
            "pieChart": {
                "legendPosition": "RIGHT_LEGEND",
                "domain": {"sourceRange": {"sources": [domain_range]}},
                "series": {"sourceRange": {"sources": [{
                    **grid_range,
                    "startColumnIndex": start_col + 1,
                    "endColumnIndex": start_col + 2,
                }]}},
            }
        }

    request = {
        "addChart": {
            "chart": {
                "spec": chart_spec,
                "position": {
                    "overlayPosition": {
                        "anchorCell": {
                            "sheetId": grid_range["sheetId"],
                            "rowIndex": grid_range.get("endRowIndex", 0) + 1,
                            "columnIndex": start_col,
                        },
                        "widthPixels": 600,
                        "heightPixels": 400,
                    }
                },
            }
        }
    }

    resp = svc.spreadsheets().batchUpdate(
        spreadsheetId=args.spreadsheet_id, body={"requests": [request]}
    ).execute()
    chart_id = resp["replies"][0]["addChart"]["chart"]["chartId"]
    print(json.dumps({"chartId": chart_id, "type": chart_type}))


def cmd_sheets_add_tab(args):
    """Add a new tab/sheet to a spreadsheet."""
    svc = _sheets_service()
    props = {"title": args.tab_title}
    if args.color:
        props["tabColorStyle"] = {"rgbColor": _hex_to_rgb(args.color)}

    resp = svc.spreadsheets().batchUpdate(
        spreadsheetId=args.spreadsheet_id,
        body={"requests": [{"addSheet": {"properties": props}}]},
    ).execute()
    sheet_id = resp["replies"][0]["addSheet"]["properties"]["sheetId"]
    print(json.dumps({"sheetId": sheet_id, "title": args.tab_title}))


def _quote_sheet_a1_title(title):
    return "'" + str(title).replace("'", "''") + "'"


def _parse_spreadsheet_id(value):
    """Accept a raw spreadsheet ID, a Sheets URL, or a Drive URL."""
    text = str(value).strip()
    match = re.search(r"/spreadsheets/d/([a-zA-Z0-9_-]+)", text)
    if match:
        return match.group(1)
    if re.fullmatch(r"[a-zA-Z0-9_-]{20,}", text):
        return text
    return None


def _escape_drive_query_text(value):
    return str(value).replace("\\", "\\\\").replace("'", "\\'")


def _resolve_spreadsheet_book(book):
    """Resolve <book> as a spreadsheet ID/URL or Drive spreadsheet title search."""
    spreadsheet_id = _parse_spreadsheet_id(book)
    if spreadsheet_id:
        return spreadsheet_id, None

    drive = _drive_service()
    query = _escape_drive_query_text(book)
    result = drive.files().list(
        q=(
            "trashed = false "
            "and mimeType = 'application/vnd.google-apps.spreadsheet' "
            f"and name contains '{query}'"
        ),
        pageSize=10,
        fields="files(id, name, modifiedTime, webViewLink)",
        orderBy="modifiedTime desc",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
        corpora="allDrives",
    ).execute()
    files = result.get("files", [])
    if not files:
        print(f"ERROR: No spreadsheet found for book query '{book}'.", file=sys.stderr)
        sys.exit(1)

    exact = [f for f in files if f.get("name") == book]
    chosen = exact[0] if exact else files[0]
    return chosen["id"], chosen


def _parse_iso_date(value):
    if not value:
        return date.today()
    try:
        return datetime.strptime(value, "%Y-%m-%d").date()
    except ValueError:
        print("ERROR: --date must use YYYY-MM-DD format.", file=sys.stderr)
        sys.exit(1)


def _render_dated_tab_title(pattern, target_date, country=None):
    if "<COUNTRY>" in pattern and not country:
        print("ERROR: pattern contains <COUNTRY>; pass --country.", file=sys.stderr)
        sys.exit(1)

    title = pattern.replace("<COUNTRY>", country or "")
    replacements = {
        "YYYY": target_date.strftime("%Y"),
        "YY": target_date.strftime("%y"),
        "MM": target_date.strftime("%m"),
        "DD": target_date.strftime("%d"),
    }
    for token in ("YYYY", "YY", "MM", "DD"):
        title = title.replace(token, replacements[token])
    return re.sub(r"\s+", " ", title).strip()


def _dated_tab_pattern_regex(pattern, country=None):
    marker = "__COUNTRY__"
    text = pattern.replace("<COUNTRY>", marker)
    escaped = re.escape(text)
    escaped = escaped.replace(re.escape(marker), re.escape(country) if country else r".+?")
    escaped = escaped.replace("YYYY", r"\d{4}")
    escaped = escaped.replace("YY", r"\d{2}")
    escaped = escaped.replace("MM", r"\d{2}")
    escaped = escaped.replace("DD", r"\d{2}")
    return re.compile(f"^{escaped}$")


def _find_dated_source_sheet(sheets, pattern, target_title, country=None, source_tab=None):
    if source_tab:
        for sheet in sheets:
            if sheet["properties"]["title"] == source_tab:
                return sheet
        print(f"ERROR: Source tab '{source_tab}' not found.", file=sys.stderr)
        sys.exit(1)

    pattern_re = _dated_tab_pattern_regex(pattern, country)
    matches = [
        sheet
        for sheet in sheets
        if sheet["properties"]["title"] != target_title
        and pattern_re.match(sheet["properties"]["title"])
    ]
    if matches:
        return sorted(matches, key=lambda s: s["properties"].get("index", 0))[-1]

    existing = [sheet for sheet in sheets if sheet["properties"]["title"] != target_title]
    if not existing:
        print("ERROR: Spreadsheet has no existing tab to copy headers from.", file=sys.stderr)
        sys.exit(1)
    return sorted(existing, key=lambda s: s["properties"].get("index", 0))[-1]


def _detect_header_rows(svc, spreadsheet_id, source_title, source_props, header_rows_arg):
    if header_rows_arg != "auto":
        return int(header_rows_arg)

    frozen = source_props.get("gridProperties", {}).get("frozenRowCount") or 0
    if frozen >= 2:
        return 2

    range_name = f"{_quote_sheet_a1_title(source_title)}!1:2"
    try:
        result = svc.spreadsheets().values().get(
            spreadsheetId=spreadsheet_id,
            range=range_name,
            valueRenderOption="FORMATTED_VALUE",
        ).execute()
        rows = result.get("values", [])
    except Exception:
        rows = []

    if len(rows) >= 2:
        first = rows[0]
        second = rows[1]
        first_nonempty = sum(1 for value in first if str(value).strip())
        second_nonempty = sum(1 for value in second if str(value).strip())
        first_width = len(first)
        has_merged_like_blanks = first_width > first_nonempty
        if second_nonempty >= 2 and (has_merged_like_blanks or first_nonempty <= second_nonempty):
            return 2

    return 1


def cmd_sheets_add_dated_tab(args):
    """Add a new date-named tab and copy header structure from the prior tab."""
    svc = _sheets_service()
    spreadsheet_id, matched_file = _resolve_spreadsheet_book(args.book)
    target_date = _parse_iso_date(args.date)
    target_title = _render_dated_tab_title(args.pattern, target_date, args.country)

    ss = svc.spreadsheets().get(
        spreadsheetId=spreadsheet_id,
        fields="spreadsheetId,properties.title,sheets.properties",
    ).execute()
    sheets = ss.get("sheets", [])
    for sheet in sheets:
        if sheet["properties"]["title"] == target_title:
            if args.if_exists == "skip":
                print(json.dumps({
                    "created": False,
                    "skipped": True,
                    "reason": "tab_exists",
                    "spreadsheetId": spreadsheet_id,
                    "title": target_title,
                    "sheetId": sheet["properties"]["sheetId"],
                }))
                return
            print(f"ERROR: Tab '{target_title}' already exists.", file=sys.stderr)
            sys.exit(1)

    source_sheet = _find_dated_source_sheet(
        sheets,
        args.pattern,
        target_title,
        country=args.country,
        source_tab=args.source_tab,
    )
    source_props = source_sheet["properties"]
    grid = source_props.get("gridProperties", {})
    header_rows = _detect_header_rows(
        svc,
        spreadsheet_id,
        source_props["title"],
        source_props,
        args.header_rows,
    )
    column_count = max(1, int(grid.get("columnCount") or 26))
    row_count = max(header_rows, int(grid.get("rowCount") or 1000))
    frozen_rows = max(header_rows, int(grid.get("frozenRowCount") or 0))

    result = {
        "created": False,
        "spreadsheetId": spreadsheet_id,
        "spreadsheetTitle": ss.get("properties", {}).get("title"),
        "matchedBook": matched_file,
        "title": target_title,
        "pattern": args.pattern,
        "date": target_date.isoformat(),
        "sourceTitle": source_props["title"],
        "sourceSheetId": source_props["sheetId"],
        "headerRows": header_rows,
    }

    if args.dry_run:
        print(json.dumps(result, indent=2))
        return

    add_props = {
        "title": target_title,
        "index": source_props.get("index", len(sheets)) + 1,
        "gridProperties": {
            "rowCount": row_count,
            "columnCount": column_count,
            "frozenRowCount": frozen_rows,
        },
    }
    if args.color:
        add_props["tabColorStyle"] = {"rgbColor": _hex_to_rgb(args.color)}

    add_resp = svc.spreadsheets().batchUpdate(
        spreadsheetId=spreadsheet_id,
        body={"requests": [{"addSheet": {"properties": add_props}}]},
    ).execute()
    new_sheet_id = add_resp["replies"][0]["addSheet"]["properties"]["sheetId"]

    svc.spreadsheets().batchUpdate(
        spreadsheetId=spreadsheet_id,
        body={"requests": [{
            "copyPaste": {
                "source": {
                    "sheetId": source_props["sheetId"],
                    "startRowIndex": 0,
                    "endRowIndex": header_rows,
                    "startColumnIndex": 0,
                    "endColumnIndex": column_count,
                },
                "destination": {
                    "sheetId": new_sheet_id,
                    "startRowIndex": 0,
                    "endRowIndex": header_rows,
                    "startColumnIndex": 0,
                    "endColumnIndex": column_count,
                },
                "pasteType": "PASTE_NORMAL",
                "pasteOrientation": "NORMAL",
            }
        }]},
    ).execute()

    result.update({
        "created": True,
        "sheetId": new_sheet_id,
        "url": f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit#gid={new_sheet_id}",
    })
    print(json.dumps(result, indent=2))


def cmd_sheets_delete_tab(args):
    """Delete a tab/sheet from a spreadsheet."""
    svc = _sheets_service()

    sheet_id = args.sheet_id
    # If a title was given instead of numeric ID, resolve it
    if args.title:
        ss = svc.spreadsheets().get(spreadsheetId=args.spreadsheet_id).execute()
        found = None
        for s in ss.get("sheets", []):
            if s["properties"]["title"] == args.title:
                found = s["properties"]["sheetId"]
                break
        if found is None:
            print(f"ERROR: Tab '{args.title}' not found.", file=sys.stderr)
            sys.exit(1)
        sheet_id = found

    if sheet_id is None:
        print("ERROR: Provide --sheet-id or --title to identify the tab.", file=sys.stderr)
        sys.exit(1)

    svc.spreadsheets().batchUpdate(
        spreadsheetId=args.spreadsheet_id,
        body={"requests": [{"deleteSheet": {"sheetId": sheet_id}}]},
    ).execute()
    print(json.dumps({"deleted": True, "sheetId": sheet_id}))


def _resolve_sheet_id(svc, spreadsheet_id, sheet_name=None):
    """Resolve a sheet/tab ID. Returns first sheet if no name given."""
    ss = svc.spreadsheets().get(spreadsheetId=spreadsheet_id, fields="sheets.properties").execute()
    sheets = ss.get("sheets", [])
    if not sheets:
        print("ERROR: Spreadsheet has no sheets.", file=sys.stderr)
        sys.exit(1)
    if sheet_name:
        for s in sheets:
            if s["properties"]["title"] == sheet_name:
                return s["properties"]["sheetId"]
        print(f"ERROR: Tab '{sheet_name}' not found.", file=sys.stderr)
        sys.exit(1)
    return sheets[0]["properties"]["sheetId"]


def cmd_sheets_insert_rows(args):
    """Insert blank rows into an existing spreadsheet."""
    svc = _sheets_service()
    sheet_id = _resolve_sheet_id(svc, args.spreadsheet_id, getattr(args, "sheet_name", None))
    at = args.at
    count = args.count

    svc.spreadsheets().batchUpdate(
        spreadsheetId=args.spreadsheet_id,
        body={"requests": [{
            "insertDimension": {
                "range": {
                    "sheetId": sheet_id,
                    "dimension": "ROWS",
                    "startIndex": at - 1,
                    "endIndex": at - 1 + count,
                },
                "inheritFromBefore": False,
            }
        }]},
    ).execute()
    print(json.dumps({"inserted": count, "atRow": at, "spreadsheetId": args.spreadsheet_id}))


def cmd_sheets_delete_rows(args):
    """Delete rows from an existing spreadsheet."""
    svc = _sheets_service()
    sheet_id = _resolve_sheet_id(svc, args.spreadsheet_id, getattr(args, "sheet_name", None))
    from_row = getattr(args, "from_row")
    to_row = args.to

    if from_row < 1 or to_row < from_row:
        print("ERROR: --from must be >= 1 and --to must be >= --from.", file=sys.stderr)
        sys.exit(1)

    svc.spreadsheets().batchUpdate(
        spreadsheetId=args.spreadsheet_id,
        body={"requests": [{
            "deleteDimension": {
                "range": {
                    "sheetId": sheet_id,
                    "dimension": "ROWS",
                    "startIndex": from_row - 1,
                    "endIndex": to_row,
                }
            }
        }]},
    ).execute()
    deleted = to_row - from_row + 1
    print(json.dumps({"deleted": deleted, "fromRow": from_row, "toRow": to_row, "spreadsheetId": args.spreadsheet_id}))


def cmd_sheets_prepend_row(args):
    """Insert a row at the top (after header) and write data into it."""
    svc = _sheets_service()
    sheet_id = _resolve_sheet_id(svc, args.spreadsheet_id, getattr(args, "sheet_name", None))
    data = _parse_json_arg(args.data, "data")

    # Step 1: Insert a blank row at position 2 (after header row 1)
    svc.spreadsheets().batchUpdate(
        spreadsheetId=args.spreadsheet_id,
        body={"requests": [{
            "insertDimension": {
                "range": {
                    "sheetId": sheet_id,
                    "dimension": "ROWS",
                    "startIndex": 1,
                    "endIndex": 2,
                },
                "inheritFromBefore": False,
            }
        }]},
    ).execute()

    # Step 2: Write data into the new row 2
    # data should be a list of lists, e.g. [["val1", "val2", ...]]
    values = data if isinstance(data[0], list) else [data]
    num_cols = len(values[0])
    end_col = chr(ord("A") + num_cols - 1) if num_cols <= 26 else "Z"
    write_range = f"A2:{end_col}2"

    result = svc.spreadsheets().values().update(
        spreadsheetId=args.spreadsheet_id,
        range=write_range,
        valueInputOption="USER_ENTERED",
        body={"values": values},
    ).execute()

    print(json.dumps({
        "prepended": True,
        "range": result.get("updatedRange", write_range),
        "values": values,
        "spreadsheetId": args.spreadsheet_id,
    }))


def cmd_sheets_conditional_format(args):
    """Add conditional formatting rules."""
    svc = _sheets_service()
    rule = _parse_json_arg(args.rule, "rule")
    grid_range = _parse_a1_to_grid(args.spreadsheet_id, args.range, svc)

    request = {
        "addConditionalFormatRule": {
            "rule": {
                "ranges": [grid_range],
                **rule,
            },
            "index": 0,
        }
    }

    svc.spreadsheets().batchUpdate(
        spreadsheetId=args.spreadsheet_id, body={"requests": [request]}
    ).execute()
    print(json.dumps({"conditionalFormatAdded": True}))


def cmd_sheets_auto_resize(args):
    """Auto-resize columns to fit content."""
    svc = _sheets_service()

    # Parse column range like "0:10"
    start_col = 0
    end_col = 26
    if args.columns:
        parts = args.columns.split(":")
        start_col = int(parts[0])
        end_col = int(parts[1]) + 1 if len(parts) > 1 else start_col + 1

    # Get first sheet ID
    ss = svc.spreadsheets().get(spreadsheetId=args.spreadsheet_id, fields="sheets.properties").execute()
    sheet_id = ss["sheets"][0]["properties"]["sheetId"]

    svc.spreadsheets().batchUpdate(
        spreadsheetId=args.spreadsheet_id,
        body={"requests": [{
            "autoResizeDimensions": {
                "dimensions": {
                    "sheetId": sheet_id,
                    "dimension": "COLUMNS",
                    "startIndex": start_col,
                    "endIndex": end_col,
                }
            }
        }]},
    ).execute()
    print(json.dumps({"autoResized": True, "columns": f"{start_col}:{end_col - 1}"}))


def _col_letter_to_idx(col_str):
    """Convert column letter(s) to 0-based index. A=0, B=1, Z=25, AA=26."""
    idx = 0
    for c in col_str.upper():
        idx = idx * 26 + (ord(c) - ord("A") + 1)
    return idx - 1


def _parse_range_to_cells(range_str):
    """Parse 'A1:D5' into ((row_start, col_start), (row_end, col_end)) as 1-based."""
    import re
    m = re.match(r"([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?", range_str.upper())
    if not m:
        return None
    c1 = _col_letter_to_idx(m.group(1)) + 1
    r1 = int(m.group(2))
    if m.group(3):
        c2 = _col_letter_to_idx(m.group(3)) + 1
        r2 = int(m.group(4))
    else:
        c2, r2 = c1, r1
    return ((r1, c1), (r2, c2))


def _hex_to_openpyxl_color(hex_str):
    """Convert hex color (with or without #) to openpyxl aRGB string."""
    h = hex_str.lstrip("#")
    if len(h) == 6:
        return "FF" + h.upper()
    if len(h) == 8:
        return h.upper()
    return "FF000000"


def _build_rich_spreadsheet(spec, output_path):
    """Build a rich .xlsx file from a JSON spec using openpyxl.

    spec format:
    {
      "title": "...",
      "sheets": [{
        "name": "Sheet1",
        "tabColor": "1a73e8",
        "frozenRows": 1, "frozenCols": 0,
        "autoFilter": "A1:D1",
        "columnWidths": {"A": 25, "B": 15},
        "data": [[...], [...]],
        "formulas": {"D2": "=B2*C2"},
        "styles": [{"range": "A1:D1", "bold": true, ...}],
        "conditionalFormats": [{"range": "...", "type": "greaterThan", ...}],
        "charts": [{"type": "bar", "title": "...", "dataRange": "A1:B4", ...}]
      }]
    }
    """
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
    from openpyxl.chart import BarChart, LineChart, PieChart, AreaChart, ScatterChart, Reference
    from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule
    from openpyxl.utils import get_column_letter

    wb = Workbook()

    # Professional defaults
    default_font = Font(name="Arial", size=10)
    thin_border_side = Side(style="thin", color="FFDADCE0")

    sheets_spec = spec.get("sheets", [])
    if not sheets_spec:
        sheets_spec = [{"name": "Sheet1", "data": []}]

    for i, sheet_spec in enumerate(sheets_spec):
        if i == 0:
            ws = wb.active
            ws.title = sheet_spec.get("name", "Sheet1")
        else:
            ws = wb.create_sheet(title=sheet_spec.get("name", f"Sheet{i+1}"))

        # Tab color
        if sheet_spec.get("tabColor"):
            ws.sheet_properties.tabColor = sheet_spec["tabColor"].lstrip("#")

        # Write data
        data = sheet_spec.get("data", [])
        for r_idx, row in enumerate(data, 1):
            for c_idx, val in enumerate(row, 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                if val is not None:
                    cell.value = val
                cell.font = default_font

        # Apply formulas
        for cell_ref, formula in sheet_spec.get("formulas", {}).items():
            ws[cell_ref] = formula

        # Apply thin borders on data range
        if data:
            max_row = len(data)
            max_col = max(len(row) for row in data) if data else 0
            thin_border = Border(
                left=thin_border_side, right=thin_border_side,
                top=thin_border_side, bottom=thin_border_side,
            )
            for r in range(1, max_row + 1):
                for c in range(1, max_col + 1):
                    ws.cell(row=r, column=c).border = thin_border

        # Apply styles
        for style_spec in sheet_spec.get("styles", []):
            rng = style_spec.get("range")
            if not rng:
                continue
            parsed = _parse_range_to_cells(rng)
            if not parsed:
                continue
            (r1, c1), (r2, c2) = parsed

            # Build style objects
            font_kwargs = {"name": "Arial", "size": 10}
            if style_spec.get("bold"):
                font_kwargs["bold"] = True
            if style_spec.get("italic"):
                font_kwargs["italic"] = True
            if style_spec.get("fontSize"):
                font_kwargs["size"] = style_spec["fontSize"]
            if style_spec.get("fontFamily"):
                font_kwargs["name"] = style_spec["fontFamily"]
            if style_spec.get("textColor"):
                font_kwargs["color"] = _hex_to_openpyxl_color(style_spec["textColor"])

            fill = None
            if style_spec.get("backgroundColor"):
                fill = PatternFill(
                    start_color=_hex_to_openpyxl_color(style_spec["backgroundColor"]),
                    end_color=_hex_to_openpyxl_color(style_spec["backgroundColor"]),
                    fill_type="solid",
                )

            alignment = None
            align_kwargs = {}
            if style_spec.get("alignment"):
                align_kwargs["horizontal"] = style_spec["alignment"]
            if style_spec.get("wrapText"):
                align_kwargs["wrap_text"] = True
            if align_kwargs:
                alignment = Alignment(**align_kwargs)

            num_fmt = style_spec.get("numberFormat")

            font = Font(**font_kwargs)
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    cell = ws.cell(row=r, column=c)
                    cell.font = font
                    if fill:
                        cell.fill = fill
                    if alignment:
                        cell.alignment = alignment
                    if num_fmt:
                        cell.number_format = num_fmt

        # Column widths -- explicit or auto-fit from content
        explicit_widths = sheet_spec.get("columnWidths", {})
        if explicit_widths:
            for col_letter, width in explicit_widths.items():
                ws.column_dimensions[col_letter.upper()].width = width
        elif data:
            # Auto-fit: measure max content length per column, clamp 8-60
            max_col = max(len(row) for row in data) if data else 0
            for c_idx in range(1, max_col + 1):
                max_len = 0
                for row in data:
                    if c_idx <= len(row) and row[c_idx - 1] is not None:
                        cell_len = len(str(row[c_idx - 1]))
                        if cell_len > max_len:
                            max_len = cell_len
                # width ~= chars + padding; clamp between 8 and 60
                col_width = min(60, max(8, max_len + 3))
                ws.column_dimensions[get_column_letter(c_idx)].width = col_width

        # Auto-style header row when frozenRows >= 1 and no explicit header styles
        frozen_rows = sheet_spec.get("frozenRows", 0)
        if frozen_rows >= 1 and data and not sheet_spec.get("styles"):
            header_font = Font(name="Arial", size=10, bold=True, color="FFFFFFFF")
            header_fill = PatternFill(start_color="FF1a73e8", end_color="FF1a73e8", fill_type="solid")
            header_align = Alignment(horizontal="center", wrap_text=True)
            max_col = max(len(row) for row in data) if data else 0
            for c in range(1, max_col + 1):
                cell = ws.cell(row=1, column=c)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_align

        # Frozen rows/cols
        frozen_cols = sheet_spec.get("frozenCols", 0)
        if frozen_rows or frozen_cols:
            freeze_cell = f"{get_column_letter(frozen_cols + 1)}{frozen_rows + 1}"
            ws.freeze_panes = freeze_cell

        # Auto-filter (auto-set when frozenRows >= 1 and data present)
        auto_filter = sheet_spec.get("autoFilter")
        if auto_filter:
            ws.auto_filter.ref = auto_filter
        elif frozen_rows >= 1 and data:
            max_col = max(len(row) for row in data) if data else 0
            if max_col > 0:
                last_col_letter = get_column_letter(max_col)
                ws.auto_filter.ref = f"A1:{last_col_letter}{len(data)}"

        # Conditional formats
        for cf_spec in sheet_spec.get("conditionalFormats", []):
            cf_range = cf_spec.get("range")
            cf_type = cf_spec.get("type")
            if not cf_range or not cf_type:
                continue

            cf_fill = None
            cf_font = None
            if cf_spec.get("fill"):
                cf_fill = PatternFill(
                    start_color=_hex_to_openpyxl_color(cf_spec["fill"]),
                    end_color=_hex_to_openpyxl_color(cf_spec["fill"]),
                    fill_type="solid",
                )
            if cf_spec.get("fontColor"):
                cf_font = Font(color=_hex_to_openpyxl_color(cf_spec["fontColor"]))

            if cf_type == "colorScale":
                rule = ColorScaleRule(
                    start_type="min", start_color=_hex_to_openpyxl_color(cf_spec.get("startColor", "FF0000")),
                    end_type="max", end_color=_hex_to_openpyxl_color(cf_spec.get("endColor", "00FF00")),
                )
                ws.conditional_formatting.add(cf_range, rule)
            elif cf_type == "dataBar":
                rule = DataBarRule(
                    start_type="min", end_type="max",
                    color=_hex_to_openpyxl_color(cf_spec.get("color", "638EC6")),
                )
                ws.conditional_formatting.add(cf_range, rule)
            elif cf_type in ("greaterThan", "lessThan", "equal", "between"):
                op_map = {
                    "greaterThan": "greaterThan",
                    "lessThan": "lessThan",
                    "equal": "equal",
                    "between": "between",
                }
                val = cf_spec.get("value")
                if cf_type == "between":
                    formula = [cf_spec.get("start", 0), cf_spec.get("end", 0)]
                else:
                    formula = [val]
                rule = CellIsRule(
                    operator=op_map[cf_type],
                    formula=formula,
                    fill=cf_fill,
                    font=cf_font,
                )
                ws.conditional_formatting.add(cf_range, rule)
            elif cf_type == "containsText":
                text = cf_spec.get("text", "")
                rule = FormulaRule(
                    formula=[f'NOT(ISERROR(SEARCH("{text}",{cf_range.split(":")[0]})))'],
                    fill=cf_fill,
                    font=cf_font,
                )
                ws.conditional_formatting.add(cf_range, rule)

        # Charts
        for chart_spec in sheet_spec.get("charts", []):
            chart_type = chart_spec.get("type", "bar")
            chart_title = chart_spec.get("title", "")
            data_range = chart_spec.get("dataRange", "")
            position = chart_spec.get("position", "F2")
            width = chart_spec.get("width", 15)
            height = chart_spec.get("height", 10)

            if not data_range:
                continue
            parsed = _parse_range_to_cells(data_range)
            if not parsed:
                continue
            (dr1, dc1), (dr2, dc2) = parsed

            chart_class_map = {
                "bar": BarChart, "line": LineChart, "pie": PieChart,
                "area": AreaChart, "scatter": ScatterChart,
            }
            ChartClass = chart_class_map.get(chart_type, BarChart)
            chart_obj = ChartClass()
            chart_obj.title = chart_title
            chart_obj.width = width
            chart_obj.height = height

            if chart_type == "pie":
                data_ref = Reference(ws, min_col=dc1 + 1, min_row=dr1, max_row=dr2)
                cats = Reference(ws, min_col=dc1, min_row=dr1 + 1, max_row=dr2)
                chart_obj.add_data(data_ref, titles_from_data=True)
                chart_obj.set_categories(cats)
            else:
                data_ref = Reference(ws, min_col=dc1 + 1, max_col=dc2, min_row=dr1, max_row=dr2)
                cats = Reference(ws, min_col=dc1, min_row=dr1 + 1, max_row=dr2)
                chart_obj.add_data(data_ref, titles_from_data=True)
                chart_obj.set_categories(cats)

            ws.add_chart(chart_obj, position)

    wb.save(output_path)
    return output_path


def _upload_xlsx_as_sheets(xlsx_path, title, folder_id=None):
    """Upload .xlsx to Drive, converting to Google Sheets. Returns file metadata."""
    from googleapiclient.http import MediaFileUpload
    drive = _drive_service()

    metadata = {
        "name": title,
        "mimeType": "application/vnd.google-apps.spreadsheet",
    }
    if folder_id:
        metadata["parents"] = [folder_id]

    media = MediaFileUpload(str(xlsx_path), mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", resumable=True)
    uploaded = drive.files().create(
        body=metadata,
        media_body=media,
        fields="id, name, webViewLink",
    ).execute()
    return uploaded


def cmd_sheets_build_rich(args):
    """Build a rich spreadsheet from JSON spec, upload to Drive as Google Sheets."""
    spec = _read_spec(args)
    title = args.title or spec.get("title", "Untitled Spreadsheet")

    # Build .xlsx locally and upload
    if args.output:
        output_path = pathlib.Path(args.output)
        _build_rich_spreadsheet(spec, str(output_path))
        uploaded = _upload_xlsx_as_sheets(str(output_path), title, folder_id=args.folder)
    else:
        with tempfile.TemporaryDirectory() as tmp_dir:
            output_path = pathlib.Path(tmp_dir) / f"{title}.xlsx"
            _build_rich_spreadsheet(spec, str(output_path))
            uploaded = _upload_xlsx_as_sheets(str(output_path), title, folder_id=args.folder)

    ss_id = uploaded["id"]
    _auto_share_org(ss_id)

    # Auto-resize all columns in Google Sheets after upload (fixes conversion width loss)
    try:
        svc = _sheets_service()
        ss_meta = svc.spreadsheets().get(spreadsheetId=ss_id, fields="sheets.properties").execute()
        resize_requests = []
        for sheet in ss_meta.get("sheets", []):
            sheet_id = sheet["properties"]["sheetId"]
            col_count = sheet["properties"].get("gridProperties", {}).get("columnCount", 26)
            resize_requests.append({
                "autoResizeDimensions": {
                    "dimensions": {
                        "sheetId": sheet_id,
                        "dimension": "COLUMNS",
                        "startIndex": 0,
                        "endIndex": col_count,
                    }
                }
            })
        if resize_requests:
            svc.spreadsheets().batchUpdate(
                spreadsheetId=ss_id, body={"requests": resize_requests}
            ).execute()
    except Exception as e:
        print(f"WARNING: auto-resize failed (non-fatal): {e}", file=sys.stderr)

    url = uploaded.get("webViewLink", f"https://docs.google.com/spreadsheets/d/{ss_id}/edit")

    result = {"spreadsheetId": ss_id, "url": url, "title": title, "orgShared": True}

    if args.link_share:
        share_url = _link_share_file(ss_id)
        result["linkShare"] = share_url

    if hasattr(args, "share") and args.share:
        drive = _drive_service()
        drive.permissions().create(
            fileId=ss_id,
            body={"type": "user", "role": "reader", "emailAddress": args.share},
            sendNotificationEmail=True,
            fields="id",
        ).execute()
        result["sharedWith"] = args.share

    print(json.dumps(result, indent=2))


def cmd_sheets_build_rich_batch(args):
    """Build multiple rich spreadsheets in parallel from JSON spec array."""
    from concurrent.futures import ThreadPoolExecutor, as_completed

    specs = _read_spec(args)
    if not isinstance(specs, list):
        print("ERROR: Batch spec must be a JSON array of specs.", file=sys.stderr)
        sys.exit(1)

    max_workers = args.parallel
    results = {"total": len(specs), "succeeded": 0, "failed": 0, "spreadsheets": []}

    def build_one(spec):
        title = spec.get("title", "Untitled Spreadsheet")
        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp_path = pathlib.Path(tmp_dir) / f"{title}.xlsx"
            try:
                _build_rich_spreadsheet(spec, str(tmp_path))
                uploaded = _upload_xlsx_as_sheets(str(tmp_path), title, folder_id=args.folder)
                ss_id = uploaded["id"]
                _auto_share_org(ss_id)
                url = uploaded.get("webViewLink", f"https://docs.google.com/spreadsheets/d/{ss_id}/edit")
                entry = {"spreadsheetId": ss_id, "url": url, "title": title, "orgShared": True}
                if args.link_share:
                    entry["linkShare"] = _link_share_file(ss_id)
                if hasattr(args, "share") and args.share:
                    drive = _drive_service()
                    drive.permissions().create(
                        fileId=ss_id,
                        body={"type": "user", "role": "reader", "emailAddress": args.share},
                        sendNotificationEmail=True,
                        fields="id",
                    ).execute()
                    entry["sharedWith"] = args.share
                return entry
            except Exception as e:
                return {"title": title, "error": str(e)}

    with ThreadPoolExecutor(max_workers=max_workers) as pool:
        futures = {pool.submit(build_one, s): s for s in specs}
        for future in as_completed(futures):
            entry = future.result()
            if "error" in entry:
                results["failed"] += 1
            else:
                results["succeeded"] += 1
            results["spreadsheets"].append(entry)

    print(json.dumps(results, indent=2))


def _download_sheet_as_xlsx(spreadsheet_id, output_path):
    """Download a Google Sheet as .xlsx via Drive export."""
    drive = _drive_service()
    request = drive.files().export_media(
        fileId=spreadsheet_id,
        mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    with open(output_path, "wb") as f:
        from googleapiclient.http import MediaIoBaseDownload
        downloader = MediaIoBaseDownload(f, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()


def _themes_dir():
    return str(SKILL_DIR / "themes")


def cmd_sheets_build_native(args):
    """Build a native Google Sheet from spec v2 (tables, native charts, formulas, themes)."""
    import sheets_native
    spec = _read_spec(args)
    if getattr(args, "theme", None):
        spec["theme"] = args.theme
    dry = getattr(args, "dry_run", False)
    sheets = _sheets_service() if not dry else None
    drive = _drive_service() if not dry else None
    result = sheets_native.build_native(
        sheets, drive, spec, title=args.title, folder=args.folder,
        link_share=args.link_share, dry_run=dry, themes_dir=_themes_dir(),
        share_org=None if dry else _auto_share_org,
        link_share_fn=None if dry else _link_share_file)
    if not dry and getattr(args, "share", None):
        _drive_service().permissions().create(
            fileId=result["spreadsheetId"],
            body={"type": "user", "emailAddress": args.share, "role": "writer"},
            fields="id", supportsAllDrives=True, sendNotificationEmail=False).execute()
        result["sharedWith"] = args.share
    print(json.dumps(result, indent=2))


def cmd_sheets_apply(args):
    """Apply spec v2 blocks to an existing spreadsheet (adds tabs/blocks, keeps formatting doctrine)."""
    import sheets_native
    spec = _read_spec(args)
    if getattr(args, "theme", None):
        spec["theme"] = args.theme
    result = sheets_native.apply_spec(
        _sheets_service(), args.spreadsheet_id, spec,
        dry_run=getattr(args, "dry_run", False), themes_dir=_themes_dir())
    print(json.dumps(result, indent=2))


def cmd_sheets_append_rows(args):
    """Append typed rows with formatting hygiene (inherit formats, extend table/banding, re-fill formulas)."""
    import sheets_native
    if getattr(args, "data", None):
        try:
            data = json.loads(args.data)
        except json.JSONDecodeError as e:
            print(f"ERROR: Invalid JSON for --data: {e}", file=sys.stderr)
            sys.exit(1)
    else:
        data = _read_spec(args)
    if isinstance(data, dict):
        data = data.get("rows", [])
    result = sheets_native.append_rows(
        _sheets_service(), args.spreadsheet_id, args.sheet, data,
        dry_run=getattr(args, "dry_run", False),
        table_name=getattr(args, "table", None))
    print(json.dumps(result, indent=2))


def cmd_sheets_restyle(args):
    """Run the full design pass over an existing tab: infer types, apply theme formats/banding/widths."""
    import sheets_native
    result = sheets_native.restyle(
        _sheets_service(), args.spreadsheet_id, sheet_name=getattr(args, "sheet", None),
        theme_input=getattr(args, "theme", None), as_table=getattr(args, "as_table", False),
        dry_run=getattr(args, "dry_run", False), themes_dir=_themes_dir())
    print(json.dumps(result, indent=2))


def cmd_sheets_qa(args):
    """Export spreadsheet to PDF+PNGs for visual QA."""
    import sheets_native
    result = sheets_native.qa_export(
        _sheets_service(), _drive_service(), args.spreadsheet_id,
        args.output_dir or "./sheet-qa")
    print(json.dumps(result, indent=2))


def cmd_sheets_analyze(args):
    """Analyze a spreadsheet's structure and data statistics."""
    import pandas as pd
    from openpyxl import load_workbook

    with tempfile.TemporaryDirectory() as tmp_dir:
        if args.file:
            xlsx_path = args.file
        else:
            xlsx_path = os.path.join(tmp_dir, "analyze.xlsx")
            _download_sheet_as_xlsx(args.spreadsheet_id, xlsx_path)

        wb = load_workbook(xlsx_path, data_only=True)
        structure = {"sheetNames": wb.sheetnames, "sheets": []}

        target_sheets = [args.sheet] if args.sheet else wb.sheetnames
        for sheet_name in target_sheets:
            if sheet_name not in wb.sheetnames:
                continue
            ws = wb[sheet_name]
            sheet_info = {
                "name": sheet_name,
                "dimensions": ws.dimensions,
                "maxRow": ws.max_row,
                "maxColumn": ws.max_column,
                "mergedCells": [str(m) for m in ws.merged_cells.ranges],
                "frozenPanes": str(ws.freeze_panes) if ws.freeze_panes else None,
            }
            wb_formulas = load_workbook(xlsx_path, data_only=False)
            ws_f = wb_formulas[sheet_name]
            formulas = {}
            for row in ws_f.iter_rows():
                for cell in row:
                    if cell.value and isinstance(cell.value, str) and cell.value.startswith("="):
                        formulas[cell.coordinate] = cell.value
            sheet_info["formulaCount"] = len(formulas)
            if formulas:
                sheet_info["formulaSample"] = dict(list(formulas.items())[:20])
            wb_formulas.close()
            structure["sheets"].append(sheet_info)
        wb.close()

        pandas_info = {}
        for sheet_name in target_sheets:
            try:
                df = pd.read_excel(xlsx_path, sheet_name=sheet_name)
                pandas_info[sheet_name] = {
                    "shape": list(df.shape),
                    "columns": list(df.columns),
                    "dtypes": {col: str(dtype) for col, dtype in df.dtypes.items()},
                    "nullCounts": {col: int(cnt) for col, cnt in df.isnull().sum().items() if cnt > 0},
                    "head": df.head(5).to_dict(orient="records"),
                    "describe": json.loads(df.describe(include="all").to_json()),
                }
            except Exception as e:
                pandas_info[sheet_name] = {"error": str(e)}

        result = {"structure": structure, "data": pandas_info}
    print(json.dumps(result, indent=2, default=str))


def cmd_sheets_query(args):
    """Query/filter/aggregate data from a spreadsheet using pandas."""
    import pandas as pd

    with tempfile.TemporaryDirectory() as tmp_dir:
        if args.file:
            xlsx_path = args.file
        else:
            xlsx_path = os.path.join(tmp_dir, "query.xlsx")
            _download_sheet_as_xlsx(args.spreadsheet_id, xlsx_path)

        sheet_name = args.sheet or 0
        df = pd.read_excel(xlsx_path, sheet_name=sheet_name)

    if args.filter:
        filters = _parse_json_arg(args.filter, "filter")
        for col, condition in filters.items():
            if isinstance(condition, dict):
                for op, val in condition.items():
                    if op == ">":
                        df = df[df[col] > val]
                    elif op == "<":
                        df = df[df[col] < val]
                    elif op == ">=":
                        df = df[df[col] >= val]
                    elif op == "<=":
                        df = df[df[col] <= val]
                    elif op == "!=":
                        df = df[df[col] != val]
                    elif op == "contains":
                        df = df[df[col].astype(str).str.contains(str(val), case=False, na=False)]
            else:
                df = df[df[col] == condition]

    if args.groupby:
        agg_spec = _parse_json_arg(args.agg, "agg") if args.agg else "count"
        df = df.groupby(args.groupby).agg(agg_spec).reset_index()

    if args.sort:
        ascending = not args.sort.startswith("-")
        sort_col = args.sort.lstrip("-")
        df = df.sort_values(sort_col, ascending=ascending)

    if args.limit:
        df = df.head(args.limit)

    result = {
        "rowCount": len(df),
        "columns": list(df.columns),
        "data": json.loads(df.to_json(orient="records", date_format="iso", default_handler=str)),
    }
    print(json.dumps(result, indent=2))


def cmd_sheets_download(args):
    """Download a Google Sheet as .xlsx."""
    output = args.output or f"/tmp/{args.spreadsheet_id}.xlsx"
    _download_sheet_as_xlsx(args.spreadsheet_id, output)
    print(json.dumps({"downloaded": output, "spreadsheetId": args.spreadsheet_id}))


def cmd_sheets_edit(args):
    """Edit an existing Google Sheet: download -> apply edits -> re-upload."""
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment

    spec = _read_spec(args)
    ss_id = args.spreadsheet_id

    with tempfile.TemporaryDirectory() as tmp_dir:
        xlsx_path = os.path.join(tmp_dir, "edit.xlsx")
        _download_sheet_as_xlsx(ss_id, xlsx_path)

        wb = load_workbook(xlsx_path)

        target_sheets = spec.get("sheets", [spec]) if "sheets" in spec else [spec]
        for edit_spec in target_sheets:
            sheet_name = edit_spec.get("name")
            if sheet_name and sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
            else:
                ws = wb.active

            for cell_ref, value in edit_spec.get("data", {}).items():
                ws[cell_ref] = value

            for cell_ref, formula in edit_spec.get("formulas", {}).items():
                ws[cell_ref] = formula

            for style_spec in edit_spec.get("styles", []):
                rng = style_spec.get("range")
                if not rng:
                    continue
                parsed = _parse_range_to_cells(rng)
                if not parsed:
                    continue
                (r1, c1), (r2, c2) = parsed

                font_kwargs = {}
                if style_spec.get("bold"):
                    font_kwargs["bold"] = True
                if style_spec.get("italic"):
                    font_kwargs["italic"] = True
                if style_spec.get("fontSize"):
                    font_kwargs["size"] = style_spec["fontSize"]
                if style_spec.get("fontFamily"):
                    font_kwargs["name"] = style_spec["fontFamily"]
                if style_spec.get("textColor"):
                    font_kwargs["color"] = _hex_to_openpyxl_color(style_spec["textColor"])

                fill = None
                if style_spec.get("backgroundColor"):
                    fill = PatternFill(
                        start_color=_hex_to_openpyxl_color(style_spec["backgroundColor"]),
                        end_color=_hex_to_openpyxl_color(style_spec["backgroundColor"]),
                        fill_type="solid",
                    )

                alignment = None
                align_kwargs = {}
                if style_spec.get("alignment"):
                    align_kwargs["horizontal"] = style_spec["alignment"]
                if style_spec.get("wrapText"):
                    align_kwargs["wrap_text"] = True
                if align_kwargs:
                    alignment = Alignment(**align_kwargs)

                num_fmt = style_spec.get("numberFormat")

                for r in range(r1, r2 + 1):
                    for c in range(c1, c2 + 1):
                        cell = ws.cell(row=r, column=c)
                        if font_kwargs:
                            cell.font = Font(**font_kwargs)
                        if fill:
                            cell.fill = fill
                        if alignment:
                            cell.alignment = alignment
                        if num_fmt:
                            cell.number_format = num_fmt

        edited_path = os.path.join(tmp_dir, "edited.xlsx")
        wb.save(edited_path)
        wb.close()

        drive = _drive_service()
        old_info = drive.files().get(fileId=ss_id, fields="name, parents").execute()
        title = old_info.get("name", "Edited Spreadsheet")
        parents = old_info.get("parents", [])

        drive.files().update(fileId=ss_id, body={"trashed": True}).execute()

        uploaded = _upload_xlsx_as_sheets(edited_path, title, folder_id=parents[0] if parents else None)
        new_id = uploaded["id"]
        _auto_share_org(new_id)
        url = uploaded.get("webViewLink", f"https://docs.google.com/spreadsheets/d/{new_id}/edit")

        result = {"spreadsheetId": new_id, "url": url, "title": title, "previousId": ss_id, "orgShared": True}
        if args.link_share:
            result["linkShare"] = _link_share_file(new_id)
        if hasattr(args, "share") and args.share:
            drive_svc = _drive_service()
            drive_svc.permissions().create(
                fileId=new_id,
                body={"type": "user", "role": "reader", "emailAddress": args.share},
                sendNotificationEmail=True,
                fields="id",
            ).execute()
            result["sharedWith"] = args.share

    print(json.dumps(result, indent=2))


# ============================================================
# DRIVE commands
# ============================================================

def cmd_drive_list(args):
    """List files in Drive."""
    drive = _drive_service()
    q_parts = ["trashed = false"]
    if args.folder:
        q_parts.append(f"'{args.folder}' in parents")
    if args.file_type:
        mime_map = {
            "slides": "application/vnd.google-apps.presentation",
            "docs": "application/vnd.google-apps.document",
            "sheets": "application/vnd.google-apps.spreadsheet",
        }
        if args.file_type in mime_map:
            q_parts.append(f"mimeType = '{mime_map[args.file_type]}'")

    results = drive.files().list(
        q=" and ".join(q_parts),
        pageSize=50,
        fields="files(id, name, mimeType, modifiedTime, webViewLink)",
        orderBy="modifiedTime desc",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
        corpora="allDrives",
    ).execute()

    files = results.get("files", [])
    print(json.dumps(files, indent=2))


def cmd_drive_share(args):
    """Share a file with a user or make it public (anyone with link)."""
    if args.anyone and args.email:
        print("ERROR: --anyone and --email are mutually exclusive", file=sys.stderr)
        sys.exit(1)
    if args.anyone:
        url = _link_share_file(args.file_id, args.role)
        print(json.dumps({"shared": True, "type": "anyone", "role": args.role, "url": url}))
    elif args.email:
        drive = _drive_service()
        drive.permissions().create(
            fileId=args.file_id,
            body={"type": "user", "role": args.role, "emailAddress": args.email},
            sendNotificationEmail=True,
        ).execute()
        print(json.dumps({"shared": True, "email": args.email, "role": args.role}))
    else:
        print("ERROR: Must specify --email or --anyone", file=sys.stderr)
        sys.exit(1)


def cmd_drive_link_share(args):
    """Make a file shareable via link (anyone with link can view)."""
    url = _link_share_file(args.file_id)
    print(json.dumps({"shared": True, "type": "anyone", "url": url}))


def cmd_drive_move(args):
    """Move a file to a different folder."""
    drive = _drive_service()
    # Get current parents
    f = drive.files().get(fileId=args.file_id, fields="parents").execute()
    prev_parents = ",".join(f.get("parents", []))

    drive.files().update(
        fileId=args.file_id,
        addParents=args.to,
        removeParents=prev_parents,
        fields="id, parents",
    ).execute()
    print(json.dumps({"moved": True, "newParent": args.to}))


def cmd_drive_upload(args):
    """Upload a local file to Drive."""
    from googleapiclient.http import MediaFileUpload
    drive = _drive_service()

    file_path = pathlib.Path(args.local_path)
    if not file_path.exists():
        print(f"ERROR: File not found: {args.local_path}", file=sys.stderr)
        sys.exit(1)

    metadata = {"name": file_path.name}
    if args.folder:
        metadata["parents"] = [args.folder]
    if args.mime_type:
        metadata["mimeType"] = args.mime_type

    media = MediaFileUpload(str(file_path), resumable=True)
    uploaded = drive.files().create(
        body=metadata,
        media_body=media,
        fields="id, name, webViewLink",
    ).execute()
    print(json.dumps(uploaded, indent=2))


def cmd_drive_create_folder(args):
    """Create a folder in Drive."""
    drive = _drive_service()
    metadata = {
        "name": args.name,
        "mimeType": "application/vnd.google-apps.folder",
    }
    if args.parent:
        metadata["parents"] = [args.parent]

    folder = drive.files().create(
        body=metadata,
        fields="id, name, webViewLink",
        supportsAllDrives=True,
    ).execute()
    print(json.dumps(folder, indent=2))


def cmd_drive_rename(args):
    """Rename a file or folder in Drive."""
    drive = _drive_service()
    updated = drive.files().update(
        fileId=args.file_id,
        body={"name": args.new_name},
        fields="id, name, webViewLink",
    ).execute()
    print(json.dumps(updated, indent=2))


def cmd_drive_trash(args):
    """Move a file to Google Drive trash."""
    drive = _drive_service()
    updated = drive.files().update(
        fileId=args.file_id,
        body={"trashed": True},
        fields="id, name, trashed",
        supportsAllDrives=True,
    ).execute()
    print(json.dumps({"trashed": True, **updated}, indent=2))


def cmd_drive_search(args):
    """Search files in Drive by name query."""
    drive = _drive_service()
    q_parts = ["trashed = false"]
    q_parts.append(f"name contains '{args.query}'")
    if args.parent:
        q_parts.append(f"'{args.parent}' in parents")
    if args.folder_only:
        q_parts.append("mimeType = 'application/vnd.google-apps.folder'")

    limit = args.limit or 25
    results = drive.files().list(
        q=" and ".join(q_parts),
        pageSize=limit,
        fields="files(id, name, mimeType, modifiedTime, webViewLink, parents)",
        orderBy="modifiedTime desc",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
        corpora="allDrives",
    ).execute()

    files = results.get("files", [])
    print(json.dumps(files, indent=2))


def cmd_drive_download(args):
    """Download a single file from Drive."""
    from googleapiclient.http import MediaIoBaseDownload
    drive = _drive_service()

    # supportsAllDrives=True is required for files living in Shared Drives —
    # without it the API returns 404 even for files the auth'd user can see
    # in the browser via a link-share.
    meta = drive.files().get(
        fileId=args.file_id,
        fields="id, name, mimeType, size",
        supportsAllDrives=True,
    ).execute()
    file_name = meta.get("name", args.file_id)

    if args.output and getattr(args, "output_dir", None):
        print(json.dumps({"error": "--output and --output-dir are mutually exclusive"}))
        sys.exit(1)

    if args.output:
        out_path = pathlib.Path(args.output)
    elif getattr(args, "output_dir", None):
        # Use the real Drive filename so downstream mime-sniffers see a
        # real extension (e.g. .png / .mp4). Fixes preupload_worker's
        # "<file_id>.bin" path which made Meta reject images with
        # "Invalid parameter" because it had no type signal.
        out_path = pathlib.Path(args.output_dir) / file_name
    else:
        media_dir = _workspace_root() / "media"
        media_dir.mkdir(parents=True, exist_ok=True)
        out_path = media_dir / file_name

    out_path.parent.mkdir(parents=True, exist_ok=True)

    # Google Docs/Sheets/Slides need export, not direct download
    mime = meta.get("mimeType", "")
    if mime.startswith("application/vnd.google-apps."):
        export_map = {
            "application/vnd.google-apps.document": ("application/pdf", ".pdf"),
            "application/vnd.google-apps.spreadsheet": ("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ".xlsx"),
            "application/vnd.google-apps.presentation": ("application/pdf", ".pdf"),
        }
        if mime in export_map:
            export_mime, ext = export_map[mime]
            if not out_path.suffix:
                out_path = out_path.with_suffix(ext)
            request = drive.files().export_media(fileId=args.file_id, mimeType=export_mime)
        else:
            print(json.dumps({"error": f"Cannot download Google type: {mime}"}))
            sys.exit(1)
    else:
        request = drive.files().get_media(fileId=args.file_id, supportsAllDrives=True)

    # Chunked download (8MB chunks)
    with open(out_path, "wb") as f:
        downloader = MediaIoBaseDownload(f, request, chunksize=8 * 1024 * 1024)
        done = False
        while not done:
            status, done = downloader.next_chunk()

    size = out_path.stat().st_size
    print(json.dumps({
        "downloaded": True,
        "file_id": args.file_id,
        "name": file_name,
        "path": str(out_path),
        "size_bytes": size,
        "mime_type": meta.get("mimeType", ""),
    }))


def cmd_drive_download_folder(args):
    """Download all files from a Drive folder.

    With --recursive, also walks subfolders breadth-first up to --max-depth
    levels. Media files from nested folders are flattened into output_dir
    with a "__<parentName>" filename suffix on collision so callers that
    expect a flat listing (e.g. dashboard-staging-worker) still work.
    """
    from googleapiclient.http import MediaIoBaseDownload
    drive = _drive_service()

    if args.output_dir:
        out_dir = pathlib.Path(args.output_dir)
    else:
        out_dir = _workspace_root() / "media" / "drive-download"
    out_dir.mkdir(parents=True, exist_ok=True)

    VIDEO_MIMES = ["video/mp4", "video/quicktime", "video/x-msvideo", "video/webm", "video/mpeg"]
    IMAGE_MIMES = ["image/jpeg", "image/png", "image/webp", "image/gif", "image/tiff"]
    FOLDER_MIME = "application/vnd.google-apps.folder"
    recurse = getattr(args, "recursive", False)
    max_depth = getattr(args, "max_depth", 5)

    def list_folder(folder_id):
        files_only: list[dict] = []
        subfolders: list[dict] = []
        q_parts = [f"'{folder_id}' in parents", "trashed = false"]
        # Note: we can't mime-filter at query level if we also want subfolders.
        # Pull everything then filter in Python below.
        page_token = None
        while True:
            resp = drive.files().list(
                q=" and ".join(q_parts),
                pageSize=100,
                fields="nextPageToken, files(id, name, mimeType, size)",
                pageToken=page_token,
                supportsAllDrives=True,
                includeItemsFromAllDrives=True,
            ).execute()
            for f in resp.get("files", []):
                mime = f.get("mimeType", "")
                if mime == FOLDER_MIME:
                    subfolders.append(f)
                elif mime.startswith("application/vnd.google-apps."):
                    continue  # skip Docs/Sheets/Slides
                elif args.filter == "video" and mime not in VIDEO_MIMES:
                    continue
                elif args.filter == "image" and mime not in IMAGE_MIMES:
                    continue
                else:
                    files_only.append(f)
            page_token = resp.get("nextPageToken")
            if not page_token:
                break
        return files_only, subfolders

    # BFS walk: (folder_id, folder_name_chain, depth)
    all_files: list[dict] = []
    visited: set[str] = set()
    queue: list[tuple[str, list[str], int]] = [(args.folder_id, [], 0)]
    while queue:
        fid, parent_chain, depth = queue.pop(0)
        if fid in visited:
            continue
        visited.add(fid)
        files, subfolders = list_folder(fid)
        for f in files:
            # Stash the parent chain so we can de-collide filenames downstream.
            f["_parent_chain"] = list(parent_chain)
            all_files.append(f)
        if recurse and depth < max_depth:
            for sub in subfolders:
                queue.append((sub["id"], parent_chain + [sub.get("name", sub["id"])], depth + 1))

    manifest = []
    for file_meta in all_files:
        fid = file_meta["id"]
        fname_original = file_meta.get("name", fid)
        # De-collision for flattened recursive walk: if two subfolders have
        # files with the same name, suffix the second+ with __<parent>.
        parent_chain = file_meta.get("_parent_chain") or []
        candidate = out_dir / fname_original
        fname = fname_original
        if candidate.exists() and parent_chain:
            stem = pathlib.Path(fname_original).stem
            suffix = pathlib.Path(fname_original).suffix
            parent_tag = "__".join(parent_chain).replace("/", "_")
            fname = f"{stem}__{parent_tag}{suffix}"
            candidate = out_dir / fname
        out_path = candidate

        # Skip if already exists and same size
        if out_path.exists():
            existing_size = out_path.stat().st_size
            remote_size = int(file_meta.get("size", 0))
            if remote_size and existing_size == remote_size:
                manifest.append({
                    "file_id": fid,
                    "name": fname,
                    "path": str(out_path),
                    "size_bytes": existing_size,
                    "mime_type": file_meta.get("mimeType", ""),
                    "parent_chain": parent_chain,
                    "skipped": True,
                })
                continue

        try:
            request = drive.files().get_media(fileId=fid, supportsAllDrives=True)
            with open(out_path, "wb") as f:
                downloader = MediaIoBaseDownload(f, request, chunksize=8 * 1024 * 1024)
                done = False
                while not done:
                    status, done = downloader.next_chunk()

            manifest.append({
                "file_id": fid,
                "name": fname,
                "path": str(out_path),
                "size_bytes": out_path.stat().st_size,
                "mime_type": file_meta.get("mimeType", ""),
                "parent_chain": parent_chain,
                "skipped": False,
            })
        except Exception as exc:
            manifest.append({
                "file_id": fid,
                "name": fname,
                "error": str(exc),
                "parent_chain": parent_chain,
                "skipped": False,
            })

    downloaded = [f for f in manifest if not f.get("skipped") and not f.get("error")]
    skipped = [f for f in manifest if f.get("skipped")]
    errors = [f for f in manifest if f.get("error")]

    print(json.dumps({
        "folder_id": args.folder_id,
        "output_dir": str(out_dir),
        "total": len(all_files),
        "downloaded": len(downloaded),
        "skipped": len(skipped),
        "errors": len(errors),
        "files": manifest,
    }, indent=2))


# ============================================================
# GMAIL commands
# ============================================================

def _gmail_extract_body(payload):
    """Recursively extract plain text body from a message payload."""
    import base64
    mime_type = payload.get("mimeType", "")
    if mime_type == "text/plain":
        data = payload.get("body", {}).get("data", "")
        if data:
            return base64.urlsafe_b64decode(data + "==").decode("utf-8", errors="replace")
        return ""
    if mime_type == "text/html":
        # Return as fallback; will only be used if no text/plain found
        data = payload.get("body", {}).get("data", "")
        if data:
            return base64.urlsafe_b64decode(data + "==").decode("utf-8", errors="replace")
        return ""
    # Multipart: recurse into parts, prefer text/plain
    parts = payload.get("parts", [])
    plain = ""
    html = ""
    for part in parts:
        result = _gmail_extract_body(part)
        if part.get("mimeType") == "text/plain" and result:
            plain = result
        elif part.get("mimeType") == "text/html" and result and not html:
            html = result
        elif result and not plain:
            plain = result
    return plain or html


def _gmail_header(headers, name):
    """Extract a single header value by name (case-insensitive)."""
    name_lower = name.lower()
    for h in headers:
        if h.get("name", "").lower() == name_lower:
            return h.get("value", "")
    return ""


def _plain_to_html(text):
    """Convert plain text to simple HTML to prevent MIME line-wrapping artifacts."""
    import html as html_mod
    # Normalize literal \n sequences to actual newlines (agents pass these as strings)
    text = text.replace("\\n", "\n")
    escaped = html_mod.escape(text)
    paragraphs = escaped.split("\n\n")
    html_parts = []
    for p in paragraphs:
        lines = p.strip().split("\n")
        html_parts.append("<p>" + "<br>".join(ln for ln in lines if ln.strip()) + "</p>")
    return (
        '<div style="font-family:sans-serif;font-size:14px;color:#333">'
        + "".join(part for part in html_parts if part != "<p></p>")
        + "</div>"
    )


def cmd_gmail_send(args):
    """Send a new email."""
    import base64
    from email.mime.multipart import MIMEMultipart
    from email.mime.text import MIMEText

    plain_body = args.body
    html_body = _plain_to_html(plain_body)

    msg = MIMEMultipart("alternative")
    msg["To"] = args.to
    msg["Subject"] = args.subject
    if args.cc:
        msg["Cc"] = args.cc
    if args.bcc:
        msg["Bcc"] = args.bcc
    if args.from_alias:
        msg["From"] = args.from_alias

    # Threading headers: set Message-ID for first email, In-Reply-To for follow-ups
    if getattr(args, "in_reply_to", None):
        msg["In-Reply-To"] = args.in_reply_to
        msg["References"] = args.in_reply_to

    msg.attach(MIMEText(plain_body, "plain", "utf-8"))
    msg.attach(MIMEText(html_body, "html", "utf-8"))

    raw = base64.urlsafe_b64encode(msg.as_bytes()).decode("ascii")
    send_body = {"raw": raw}
    # Adding threadId keeps this message inside an existing Gmail thread
    if getattr(args, "thread_id", None):
        send_body["threadId"] = args.thread_id

    try:
        svc = _gmail_service()
        sent = svc.users().messages().send(
            userId="me",
            body=send_body,
        ).execute()
        print(json.dumps({
            "messageId": sent["id"],
            "threadId": sent["threadId"],
            "status": "sent",
        }, indent=2))
    except Exception as e:
        print(json.dumps({"error": str(e)}), file=sys.stderr)
        sys.exit(1)


def cmd_gmail_reply(args):
    """Reply to an existing email thread."""
    import base64
    from email.mime.text import MIMEText

    svc = _gmail_service()
    try:
        original = svc.users().messages().get(
            userId="me",
            id=args.id,
            format="metadata",
            metadataHeaders=["Subject", "From", "To", "Message-ID", "References"],
        ).execute()
    except Exception as e:
        print(json.dumps({"error": f"Failed to fetch original message: {e}"}), file=sys.stderr)
        sys.exit(1)

    headers = original.get("payload", {}).get("headers", [])
    thread_id = original["threadId"]
    orig_subject = _gmail_header(headers, "Subject")
    orig_message_id = _gmail_header(headers, "Message-ID")
    orig_references = _gmail_header(headers, "References")
    orig_from = _gmail_header(headers, "From")
    orig_to = _gmail_header(headers, "To")
    labels = original.get("labelIds", [])

    # If replying to our own sent message, send to original recipient (not ourselves)
    if "SENT" in labels:
        reply_to = orig_to
    else:
        reply_to = orig_from

    subject = orig_subject if orig_subject.lower().startswith("re:") else f"Re: {orig_subject}"
    references = f"{orig_references} {orig_message_id}".strip() if orig_references else orig_message_id

    html_body = _plain_to_html(args.body)
    msg = MIMEText(html_body, "html", "utf-8")
    msg["To"] = reply_to
    msg["Subject"] = subject
    msg["In-Reply-To"] = orig_message_id
    msg["References"] = references
    if getattr(args, "cc", None):
        msg["Cc"] = args.cc
    if getattr(args, "bcc", None):
        msg["Bcc"] = args.bcc

    raw = base64.urlsafe_b64encode(msg.as_bytes()).decode("ascii")
    try:
        sent = svc.users().messages().send(
            userId="me",
            body={"raw": raw, "threadId": thread_id},
        ).execute()
        print(json.dumps({
            "messageId": sent["id"],
            "threadId": sent["threadId"],
            "status": "sent",
        }, indent=2))
    except Exception as e:
        print(json.dumps({"error": str(e)}), file=sys.stderr)
        sys.exit(1)


def cmd_gmail_list(args):
    """List messages matching a query."""
    svc = _gmail_service()
    try:
        params = {"userId": "me", "maxResults": args.limit}
        if args.query:
            params["q"] = args.query
        if args.label:
            params["labelIds"] = [args.label]

        response = svc.users().messages().list(**params).execute()
        message_stubs = response.get("messages", [])

        messages = []
        for stub in message_stubs:
            try:
                msg = svc.users().messages().get(
                    userId="me",
                    id=stub["id"],
                    format="metadata",
                    metadataHeaders=["From", "Subject", "Date"],
                ).execute()
                hdrs = msg.get("payload", {}).get("headers", [])
                messages.append({
                    "id": msg["id"],
                    "threadId": msg["threadId"],
                    "from": _gmail_header(hdrs, "From"),
                    "subject": _gmail_header(hdrs, "Subject"),
                    "date": _gmail_header(hdrs, "Date"),
                    "snippet": msg.get("snippet", ""),
                })
            except Exception:
                messages.append({"id": stub["id"], "threadId": stub.get("threadId", ""), "error": "failed to fetch"})

        print(json.dumps({"messages": messages}, indent=2))
    except Exception as e:
        print(json.dumps({"error": str(e)}), file=sys.stderr)
        sys.exit(1)


def cmd_gmail_read(args):
    """Read a single message in full."""
    svc = _gmail_service()
    try:
        msg = svc.users().messages().get(
            userId="me",
            id=args.id,
            format="full",
        ).execute()
        hdrs = msg.get("payload", {}).get("headers", [])
        body = _gmail_extract_body(msg.get("payload", {}))
        print(json.dumps({
            "id": msg["id"],
            "threadId": msg["threadId"],
            "from": _gmail_header(hdrs, "From"),
            "to": _gmail_header(hdrs, "To"),
            "subject": _gmail_header(hdrs, "Subject"),
            "date": _gmail_header(hdrs, "Date"),
            "body": body,
            "labels": msg.get("labelIds", []),
        }, indent=2))
    except Exception as e:
        print(json.dumps({"error": str(e)}), file=sys.stderr)
        sys.exit(1)


def cmd_gmail_labels(args):
    """List all Gmail labels."""
    svc = _gmail_service()
    try:
        response = svc.users().labels().list(userId="me").execute()
        labels = [
            {"id": lbl["id"], "name": lbl["name"], "type": lbl.get("type", "")}
            for lbl in response.get("labels", [])
        ]
        print(json.dumps({"labels": labels}, indent=2))
    except Exception as e:
        print(json.dumps({"error": str(e)}), file=sys.stderr)
        sys.exit(1)


def cmd_gmail_mark_read(args):
    """Mark a message as read (remove UNREAD label)."""
    svc = _gmail_service()
    try:
        svc.users().messages().modify(
            userId="me",
            id=args.id,
            body={"removeLabelIds": ["UNREAD"]},
        ).execute()
        print(json.dumps({"id": args.id, "status": "marked_read"}, indent=2))
    except Exception as e:
        print(json.dumps({"error": str(e)}), file=sys.stderr)
        sys.exit(1)


def cmd_gmail_mark_unread(args):
    """Mark a message as unread (add UNREAD label)."""
    svc = _gmail_service()
    try:
        svc.users().messages().modify(
            userId="me",
            id=args.id,
            body={"addLabelIds": ["UNREAD"]},
        ).execute()
        print(json.dumps({"id": args.id, "status": "marked_unread"}, indent=2))
    except Exception as e:
        print(json.dumps({"error": str(e)}), file=sys.stderr)
        sys.exit(1)


# ============================================================
# Argument parser
# ============================================================

def build_parser():
    parser = argparse.ArgumentParser(
        description="Google Workspace API helper (Slides, Docs, Sheets, Drive)",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    sub = parser.add_subparsers(dest="service", help="Service to interact with")

    # --- AUTH ---
    auth_p = sub.add_parser("auth", help="Authentication management")
    auth_sub = auth_p.add_subparsers(dest="auth_cmd")
    auth_sub.add_parser("status", help="Check credential status")

    # --- SLIDES ---
    slides_p = sub.add_parser("slides", help="Google Slides operations")
    slides_sub = slides_p.add_subparsers(dest="slides_cmd")

    # slides get
    p = slides_sub.add_parser("get", help="Get presentation structure")
    p.add_argument("presentation_id", help="Presentation ID")

    # slides export
    p = slides_sub.add_parser("export", help="Export presentation")
    p.add_argument("presentation_id")
    p.add_argument("--format", required=True, choices=["pdf", "pptx", "png"])
    p.add_argument(
        "--output",
        help="Output file path; for PNG, directory or filename stem for all pages",
    )

    # slides build-rich
    p = slides_sub.add_parser("build-rich", help="Build complete presentation from JSON spec (pptxgenjs)")
    p.add_argument("--keep-pptx", dest="keep_pptx", action="store_true",
                   help="Upload as raw .pptx instead of converting to native Google Slides")
    p.add_argument("--title", help="Presentation title (overrides spec title)")
    p.add_argument("--spec", help="JSON spec as inline string")
    p.add_argument("--spec-file", dest="spec_file", help="JSON spec file path (or pipe via stdin)")
    p.add_argument("--folder", help="Drive folder ID to upload into")
    p.add_argument("--output", help="Save .pptx locally (skip upload)")
    p.add_argument("--link-share", dest="link_share", action="store_true", help="Make link-shareable after upload")
    p.add_argument("--share", help="Share with this email address")
    p.add_argument("--skip-qa", dest="skip_qa", action="store_true", help="Skip auto-QA step before Drive upload")

    # slides qa
    p = slides_sub.add_parser("qa", help="QA a .pptx file (content + visual)")
    p.add_argument("pptx_path", help="Path to .pptx file")
    p.add_argument("--output-dir", dest="output_dir", help="Directory for QA images")

    # --- DOCS ---
    docs_p = sub.add_parser("docs", help="Google Docs operations")
    docs_sub = docs_p.add_subparsers(dest="docs_cmd")

    # docs create
    p = docs_sub.add_parser("create", help="Create a document")
    p.add_argument("title")

    # docs get
    p = docs_sub.add_parser("get", help="Get document structure")
    p.add_argument("document_id")

    # docs add-text
    p = docs_sub.add_parser("add-text", help="Add styled text")
    p.add_argument("document_id")
    p.add_argument("text")
    p.add_argument("--style", choices=["heading1", "heading2", "heading3", "heading4",
                                       "heading5", "heading6", "title", "subtitle", "normal"])
    p.add_argument("--text-style", help="JSON text style overrides")
    p.add_argument("--index", type=int, help="Insert at this document index (from docs get)")
    p.add_argument("--after-heading", help="Insert after heading containing this text")

    # docs add-table
    p = docs_sub.add_parser("add-table", help="Add a styled table")
    p.add_argument("document_id")
    p.add_argument("--data", required=True, help="2D JSON array")
    p.add_argument("--style", help="JSON style object")
    p.add_argument("--index", type=int, help="Insert at this document index")
    p.add_argument("--after-heading", help="Insert after heading containing this text")

    # docs add-image
    p = docs_sub.add_parser("add-image", help="Insert inline image")
    p.add_argument("document_id")
    p.add_argument("--url", required=True)
    p.add_argument("--width", type=float, help="Width in pt")
    p.add_argument("--height", type=float, help="Height in pt")
    p.add_argument("--index", type=int, help="Insert at this document index")
    p.add_argument("--after-heading", help="Insert after heading containing this text")

    # docs add-section
    p = docs_sub.add_parser("add-section", help="Add section break + heading")
    p.add_argument("document_id")
    p.add_argument("--title", required=True)

    # docs add-list
    p = docs_sub.add_parser("add-list", help="Add bulleted/numbered list")
    p.add_argument("document_id")
    p.add_argument("--items", required=True, help="JSON array of strings")
    p.add_argument("--type", dest="list_type", default="bullet", choices=["bullet", "numbered"])
    p.add_argument("--index", type=int, help="Insert at this document index")
    p.add_argument("--after-heading", help="Insert after heading containing this text")

    # docs add-page-break
    p = docs_sub.add_parser("add-page-break", help="Insert page break")
    p.add_argument("document_id")

    # docs add-divider
    p = docs_sub.add_parser("add-divider", help="Add visual divider")
    p.add_argument("document_id")

    # docs add-header
    p = docs_sub.add_parser("add-header", help="Add page header")
    p.add_argument("document_id")
    p.add_argument("--text", required=True)

    # docs add-footer
    p = docs_sub.add_parser("add-footer", help="Add page footer")
    p.add_argument("document_id")
    p.add_argument("--text", required=True)

    # docs replace-text
    p = docs_sub.add_parser("replace-text", help="Find and replace text")
    p.add_argument("document_id")
    p.add_argument("--find", required=True, help="Text to find")
    p.add_argument("--replace", required=True, help="Replacement text")
    p.add_argument("--ignore-case", action="store_true", help="Case-insensitive matching")

    # docs delete-range
    p = docs_sub.add_parser("delete-range", help="Delete content between indices")
    p.add_argument("document_id")
    p.add_argument("--start", type=int, required=True, dest="start_index", help="Start index")
    p.add_argument("--end", type=int, required=True, dest="end_index", help="End index")

    # docs export
    p = docs_sub.add_parser("export", help="Export document")
    p.add_argument("document_id")
    p.add_argument("--format", required=True, choices=["pdf", "docx", "md", "html", "epub"])
    p.add_argument("--output", help="Output file path")

    # docs add-tab
    p = docs_sub.add_parser("add-tab", help="Add a Google Docs tab")
    p.add_argument("document_id")
    p.add_argument("--title", required=True, help="Tab title")
    p.add_argument("--text", help="Optional plain text to insert into the tab")

    # docs build-rich
    p = docs_sub.add_parser("build-rich", help="Build rich document from JSON spec")
    p.add_argument("--title", help="Document title (overrides spec title)")
    p.add_argument("--spec", help="JSON spec as inline string")
    p.add_argument("--spec-file", dest="spec_file", help="JSON spec file path (or pipe via stdin)")
    p.add_argument("--folder", help="Drive folder ID")
    p.add_argument("--doc-id", dest="doc_id", help="Update existing doc instead of creating new (replaces content)")
    p.add_argument("--link-share", dest="link_share", action="store_true", help="Make link-shareable")
    p.add_argument("--share", help="Share with this email address")
    p.add_argument("--output", help="Save .docx locally (skip upload)")

    # docs build-rich-batch
    p = docs_sub.add_parser("build-rich-batch", help="Build multiple rich documents in parallel")
    p.add_argument("--spec", help="JSON array of specs as inline string")
    p.add_argument("--spec-file", dest="spec_file", help="JSON spec file path (or pipe via stdin)")
    p.add_argument("--folder", help="Drive folder ID")
    p.add_argument("--link-share", dest="link_share", action="store_true", help="Make link-shareable")
    p.add_argument("--share", help="Share with this email address")
    p.add_argument("--parallel", type=int, default=3, help="Max parallel workers (default: 3)")

    # --- SHEETS ---
    sheets_p = sub.add_parser("sheets", help="Google Sheets operations")
    sheets_sub = sheets_p.add_subparsers(dest="sheets_cmd")

    # sheets create
    p = sheets_sub.add_parser("create", help="Create a spreadsheet")
    p.add_argument("title")
    p.add_argument("--frozen-rows", type=int, help="Number of frozen header rows")
    p.add_argument("--folder", help="Drive folder ID to place the spreadsheet in")

    # sheets get
    p = sheets_sub.add_parser("get", help="Get spreadsheet metadata")
    p.add_argument("spreadsheet_id")

    # sheets read
    p = sheets_sub.add_parser("read", help="Read spreadsheet data")
    p.add_argument("spreadsheet_id")
    p.add_argument("--range", help="A1 range notation")
    p.add_argument("--render", choices=["formatted", "raw", "formula"], default="formatted")

    # sheets write
    p = sheets_sub.add_parser("write", help="Write data to spreadsheet")
    p.add_argument("spreadsheet_id")
    p.add_argument("--range", required=True, help="Starting cell (e.g. A1)")
    p.add_argument("--data", required=True, help="2D JSON array")
    p.add_argument("--input", dest="input_type", choices=["raw", "user-entered"], default="user-entered")

    # sheets format
    p = sheets_sub.add_parser("format", help="Format cells")
    p.add_argument("spreadsheet_id")
    p.add_argument("--range", required=True)
    p.add_argument("--style", required=True, help="JSON style object")

    # sheets add-chart
    p = sheets_sub.add_parser("add-chart", help="Add native chart")
    p.add_argument("spreadsheet_id")
    p.add_argument("--range", required=True)
    p.add_argument("--type", dest="chart_type", default="bar",
                   choices=["bar", "line", "pie", "column", "area", "scatter"])

    # sheets add-tab
    p = sheets_sub.add_parser("add-tab", help="Add a new tab")
    p.add_argument("spreadsheet_id")
    p.add_argument("--title", dest="tab_title", required=True)
    p.add_argument("--color", help="Tab color (#RRGGBB)")

    # sheets add-dated-tab
    p = sheets_sub.add_parser("add-dated-tab", help="Add a date-named tab and copy prior header rows")
    p.add_argument("book", help="Spreadsheet ID, Sheets URL, or Drive title search")
    p.add_argument("pattern", help="Tab title pattern, e.g. MM/DD/YY, MM/DD, '<COUNTRY> Overview MM/DD'")
    p.add_argument("--date", help="Date to render into the pattern (YYYY-MM-DD; default today)")
    p.add_argument("--country", help="Replacement for <COUNTRY> in pattern")
    p.add_argument("--source-tab", help="Existing tab to copy headers from (default auto-detect prior matching tab)")
    p.add_argument("--header-rows", default="auto", choices=["auto", "1", "2"], help="Header rows to copy (default auto)")
    p.add_argument("--if-exists", default="error", choices=["error", "skip"], help="What to do when target tab already exists")
    p.add_argument("--color", help="Tab color (#RRGGBB)")
    p.add_argument("--dry-run", action="store_true", help="Resolve target/source without creating a tab")

    # sheets delete-tab
    p = sheets_sub.add_parser("delete-tab", help="Delete a tab/sheet")
    p.add_argument("spreadsheet_id")
    p.add_argument("--sheet-id", type=int, help="Numeric sheet ID")
    p.add_argument("--title", help="Tab title (alternative to --sheet-id)")

    # sheets conditional-format
    p = sheets_sub.add_parser("conditional-format", help="Add conditional formatting")
    p.add_argument("spreadsheet_id")
    p.add_argument("--range", required=True)
    p.add_argument("--rule", required=True, help="JSON rule object")

    # sheets auto-resize
    p = sheets_sub.add_parser("auto-resize", help="Auto-resize columns")
    p.add_argument("spreadsheet_id")
    p.add_argument("--columns", help="Column range (e.g. 0:10)")

    # sheets build-rich
    p = sheets_sub.add_parser("build-rich", help="Build rich spreadsheet from JSON spec")
    p.add_argument("--title", help="Spreadsheet title (overrides spec title)")
    p.add_argument("--folder", help="Drive folder ID")
    p.add_argument("--link-share", dest="link_share", action="store_true", help="Make link-shareable")
    p.add_argument("--share", help="Share with this email address")
    p.add_argument("--output", help="Save .xlsx locally instead of only uploading")
    p.add_argument("--spec", help="JSON spec as inline string")
    p.add_argument("--spec-file", dest="spec_file", help="JSON spec file path (or pipe via stdin)")

    # sheets build-rich-batch
    p = sheets_sub.add_parser("build-rich-batch", help="Build multiple rich spreadsheets in parallel")
    p.add_argument("--spec", help="JSON array of specs as inline string")
    p.add_argument("--spec-file", dest="spec_file", help="JSON spec file path (or pipe via stdin)")
    p.add_argument("--folder", help="Drive folder ID")
    p.add_argument("--link-share", dest="link_share", action="store_true", help="Make link-shareable")
    p.add_argument("--share", help="Share with this email address")
    p.add_argument("--parallel", type=int, default=4, help="Max parallel workers (default: 4)")

    # sheets build-native (PRIMARY for new spreadsheets)
    p = sheets_sub.add_parser("build-native", help="Build native Google Sheet from spec v2 (tables, charts, formulas, themes)")
    p.add_argument("--title", help="Spreadsheet title (overrides spec title)")
    p.add_argument("--folder", help="Drive folder ID")
    p.add_argument("--link-share", dest="link_share", action="store_true", help="Make link-shareable")
    p.add_argument("--share", help="Share with this email address (writer)")
    p.add_argument("--theme", help="Theme name (clean|midnight|boardroom|forest|ember or themes/*.json)")
    p.add_argument("--dry-run", dest="dry_run", action="store_true", help="Print API requests without calling Google")
    p.add_argument("--spec", help="JSON spec as inline string")
    p.add_argument("--spec-file", dest="spec_file", help="JSON spec file path (or pipe via stdin)")

    # sheets apply
    p = sheets_sub.add_parser("apply", help="Apply spec v2 blocks to an existing spreadsheet")
    p.add_argument("spreadsheet_id")
    p.add_argument("--theme", help="Theme name")
    p.add_argument("--dry-run", dest="dry_run", action="store_true")
    p.add_argument("--spec", help="JSON spec as inline string")
    p.add_argument("--spec-file", dest="spec_file", help="JSON spec file path (or pipe via stdin)")

    # sheets append-rows
    p = sheets_sub.add_parser("append-rows", help="Append typed rows with formatting hygiene (extends tables/banding, re-fills formulas)")
    p.add_argument("spreadsheet_id")
    p.add_argument("--sheet", required=True, help="Tab name")
    p.add_argument("--table", help="Target table name (required when the tab has multiple tables)")
    p.add_argument("--data", help="JSON array of rows (arrays or {header: value} objects)")
    p.add_argument("--spec", help="Alternative to --data")
    p.add_argument("--spec-file", dest="spec_file", help="JSON file with rows (or pipe via stdin)")
    p.add_argument("--dry-run", dest="dry_run", action="store_true")

    # sheets restyle
    p = sheets_sub.add_parser("restyle", help="Re-run the full design pass over an existing tab (types, formats, banding, widths)")
    p.add_argument("spreadsheet_id")
    p.add_argument("--sheet", help="Tab name (default: all tabs)")
    p.add_argument("--theme", help="Theme name")
    p.add_argument("--as-table", dest="as_table", action="store_true", help="Convert data range to a native Sheets table")
    p.add_argument("--dry-run", dest="dry_run", action="store_true")

    # sheets qa
    p = sheets_sub.add_parser("qa", help="Export spreadsheet to PDF + per-page PNGs for visual QA")
    p.add_argument("spreadsheet_id")
    p.add_argument("--output-dir", dest="output_dir", help="Output directory (default ./sheet-qa)")

    # sheets analyze
    p = sheets_sub.add_parser("analyze", help="Analyze spreadsheet structure and data")
    p.add_argument("spreadsheet_id", nargs="?", help="Google Sheets ID")
    p.add_argument("--file", help="Local .xlsx file path")
    p.add_argument("--sheet", help="Specific sheet name to analyze")

    # sheets query
    p = sheets_sub.add_parser("query", help="Filter/aggregate spreadsheet data")
    p.add_argument("spreadsheet_id", nargs="?", help="Google Sheets ID")
    p.add_argument("--file", help="Local .xlsx file path")
    p.add_argument("--filter", help="JSON filter conditions")
    p.add_argument("--groupby", help="Column name to group by")
    p.add_argument("--agg", help="JSON aggregation spec (e.g. '{\"Revenue\": \"sum\"}')")
    p.add_argument("--sort", help="Column to sort by (prefix - for descending)")
    p.add_argument("--limit", type=int, help="Max rows to return")
    p.add_argument("--sheet", help="Specific sheet name")

    # sheets download
    p = sheets_sub.add_parser("download", help="Download Google Sheet as .xlsx")
    p.add_argument("spreadsheet_id")
    p.add_argument("--output", help="Local output path")

    # sheets edit
    p = sheets_sub.add_parser("edit", help="Edit existing spreadsheet (download, modify, re-upload)")
    p.add_argument("spreadsheet_id")
    p.add_argument("--spec", help="JSON edit spec as inline string")
    p.add_argument("--spec-file", dest="spec_file", help="JSON edit spec file (or pipe via stdin)")
    p.add_argument("--link-share", dest="link_share", action="store_true", help="Make link-shareable")
    p.add_argument("--share", help="Share with this email address")

    # sheets insert-rows
    p = sheets_sub.add_parser("insert-rows", help="Insert blank rows into existing sheet")
    p.add_argument("spreadsheet_id")
    p.add_argument("--at", type=int, default=2, help="Row number to insert at (1-indexed, default 2 = after header)")
    p.add_argument("--count", type=int, default=1, help="Number of rows to insert")
    p.add_argument("--sheet-name", dest="sheet_name", help="Tab name (default: first sheet)")

    # sheets delete-rows
    p = sheets_sub.add_parser("delete-rows", help="Delete rows from existing sheet")
    p.add_argument("spreadsheet_id")
    p.add_argument("--from", type=int, required=True, dest="from_row", help="Start row (1-indexed, inclusive)")
    p.add_argument("--to", type=int, required=True, help="End row (1-indexed, inclusive)")
    p.add_argument("--sheet-name", dest="sheet_name", help="Tab name (default: first sheet)")

    # sheets prepend-row
    p = sheets_sub.add_parser("prepend-row", help="Insert row at top (after header) and write data")
    p.add_argument("spreadsheet_id")
    p.add_argument("--data", required=True, help="JSON array of cell values, e.g. '[[\"a\",\"b\"]]'")
    p.add_argument("--sheet-name", dest="sheet_name", help="Tab name (default: first sheet)")

    # --- DRIVE ---
    drive_p = sub.add_parser("drive", help="Google Drive operations")
    drive_sub = drive_p.add_subparsers(dest="drive_cmd")

    # drive list
    p = drive_sub.add_parser("list", help="List files")
    p.add_argument("--folder", help="Parent folder ID")
    p.add_argument("--type", dest="file_type", choices=["slides", "docs", "sheets"])

    # drive share
    p = drive_sub.add_parser("share", help="Share a file")
    p.add_argument("file_id")
    p.add_argument("--email", required=False)
    p.add_argument("--anyone", action="store_true", help="Make file viewable by anyone with link")
    p.add_argument("--role", default="reader", choices=["reader", "writer", "commenter"])

    # drive link-share
    p = drive_sub.add_parser("link-share", help="Make a file shareable via link")
    p.add_argument("file_id")

    # drive move
    p = drive_sub.add_parser("move", help="Move a file")
    p.add_argument("file_id")
    p.add_argument("--to", required=True, help="Destination folder ID")

    # drive upload
    p = drive_sub.add_parser("upload", help="Upload a local file")
    p.add_argument("local_path")
    p.add_argument("--folder", help="Destination folder ID")
    p.add_argument("--mime-type", help="MIME type override")

    # drive create-folder
    p = drive_sub.add_parser("create-folder", help="Create a folder")
    p.add_argument("name")
    p.add_argument("--parent", help="Parent folder ID")

    # drive rename
    p = drive_sub.add_parser("rename", help="Rename a file or folder")
    p.add_argument("file_id")
    p.add_argument("new_name")

    # drive trash
    p = drive_sub.add_parser("trash", help="Move a file to Google Drive trash")
    p.add_argument("file_id")

    # drive search
    p = drive_sub.add_parser("search", help="Search files by name")
    p.add_argument("query", help="Search term (matches name contains)")
    p.add_argument("--parent", help="Filter to parent folder ID")
    p.add_argument("--folder-only", action="store_true", help="Only return folders")
    p.add_argument("--limit", type=int, help="Max results (default: 25)")

    # drive download
    p = drive_sub.add_parser("download", help="Download a single file")
    p.add_argument("file_id")
    p.add_argument("--output", help="Output file path (default: media/<filename>)")
    p.add_argument(
        "--output-dir",
        help="Directory to save into using the file's real name + extension (mutually exclusive with --output). Preferred when the caller doesn't know the mime up front.",
    )

    # drive download-folder
    p = drive_sub.add_parser("download-folder", help="Download all files from a folder")
    p.add_argument("folder_id")
    p.add_argument("--output-dir", help="Output directory (default: media/drive-download/)")
    p.add_argument("--filter", choices=["video", "image", "all"], default="all", help="File type filter")
    p.add_argument(
        "--recursive",
        action="store_true",
        help="Recurse into subfolders. Files from nested folders are flattened into output_dir; filename collisions get a '__<parentName>' suffix.",
    )
    p.add_argument(
        "--max-depth",
        type=int,
        default=5,
        help="Max subfolder depth when --recursive (default: 5). Safety cap against cycles.",
    )

    # --- GMAIL ---
    gmail_p = sub.add_parser("gmail", help="Gmail operations")
    gmail_sub = gmail_p.add_subparsers(dest="gmail_cmd")

    # gmail send
    p = gmail_sub.add_parser("send", help="Send a new email")
    p.add_argument("--to", required=True, help="Recipient email address")
    p.add_argument("--subject", required=True, help="Email subject")
    p.add_argument("--body", required=True, help="Email body (plain text)")
    p.add_argument("--cc", help="CC email addresses (comma-separated)")
    p.add_argument("--bcc", help="BCC email address")
    p.add_argument("--from", dest="from_alias", help="From alias address")
    p.add_argument("--thread-id", dest="thread_id", help="Gmail thread ID — adds this message to an existing thread")
    p.add_argument("--in-reply-to", dest="in_reply_to", help="Gmail message ID of the previous email — sets In-Reply-To/References headers for RFC 2822 threading")

    # gmail reply
    p = gmail_sub.add_parser("reply", help="Reply to an existing email")
    p.add_argument("--id", required=True, help="Message ID to reply to")
    p.add_argument("--body", required=True, help="Reply body (plain text)")
    p.add_argument("--cc", help="CC email addresses (comma-separated)")
    p.add_argument("--bcc", help="BCC email addresses (comma-separated)")

    # gmail list
    p = gmail_sub.add_parser("list", help="List messages")
    p.add_argument("--query", help="Gmail search query (e.g. 'from:user@example.com')")
    p.add_argument("--limit", type=int, default=10, help="Max messages to return (default: 10)")
    p.add_argument("--label", help="Label ID to filter by (e.g. INBOX, UNREAD)")

    # gmail read
    p = gmail_sub.add_parser("read", help="Read a single message")
    p.add_argument("--id", required=True, help="Message ID")

    # gmail labels
    gmail_sub.add_parser("labels", help="List all Gmail labels")

    # gmail mark-read
    p = gmail_sub.add_parser("mark-read", help="Mark a message as read")
    p.add_argument("--id", required=True, help="Message ID")

    # gmail mark-unread
    p = gmail_sub.add_parser("mark-unread", help="Mark a message as unread")
    p.add_argument("--id", required=True, help="Message ID")

    return parser


# ============================================================
# Dispatch
# ============================================================

DISPATCH = {
    ("auth", "status"): cmd_auth_status,
    ("slides", "get"): cmd_slides_get,
    ("slides", "export"): cmd_slides_export,
    ("slides", "build-rich"): cmd_slides_build_rich,
    ("slides", "qa"): cmd_slides_qa,
    ("docs", "create"): cmd_docs_create,
    ("docs", "get"): cmd_docs_get,
    ("docs", "add-text"): cmd_docs_add_text,
    ("docs", "add-table"): cmd_docs_add_table,
    ("docs", "add-image"): cmd_docs_add_image,
    ("docs", "add-section"): cmd_docs_add_section,
    ("docs", "add-list"): cmd_docs_add_list,
    ("docs", "add-page-break"): cmd_docs_add_page_break,
    ("docs", "add-divider"): cmd_docs_add_divider,
    ("docs", "add-header"): cmd_docs_add_header,
    ("docs", "add-footer"): cmd_docs_add_footer,
    ("docs", "replace-text"): cmd_docs_replace_text,
    ("docs", "delete-range"): cmd_docs_delete_range,
    ("docs", "export"): cmd_docs_export,
    ("docs", "add-tab"): cmd_docs_add_tab,
    ("docs", "build-rich"): cmd_docs_build_rich,
    ("docs", "build-rich-batch"): cmd_docs_build_rich_batch,
    ("sheets", "create"): cmd_sheets_create,
    ("sheets", "get"): cmd_sheets_get,
    ("sheets", "read"): cmd_sheets_read,
    ("sheets", "write"): cmd_sheets_write,
    ("sheets", "format"): cmd_sheets_format,
    ("sheets", "add-chart"): cmd_sheets_add_chart,
    ("sheets", "add-tab"): cmd_sheets_add_tab,
    ("sheets", "add-dated-tab"): cmd_sheets_add_dated_tab,
    ("sheets", "delete-tab"): cmd_sheets_delete_tab,
    ("sheets", "conditional-format"): cmd_sheets_conditional_format,
    ("sheets", "auto-resize"): cmd_sheets_auto_resize,
    ("sheets", "build-rich"): cmd_sheets_build_rich,
    ("sheets", "build-rich-batch"): cmd_sheets_build_rich_batch,
    ("sheets", "build-native"): cmd_sheets_build_native,
    ("sheets", "apply"): cmd_sheets_apply,
    ("sheets", "append-rows"): cmd_sheets_append_rows,
    ("sheets", "restyle"): cmd_sheets_restyle,
    ("sheets", "qa"): cmd_sheets_qa,
    ("sheets", "analyze"): cmd_sheets_analyze,
    ("sheets", "query"): cmd_sheets_query,
    ("sheets", "download"): cmd_sheets_download,
    ("sheets", "edit"): cmd_sheets_edit,
    ("sheets", "insert-rows"): cmd_sheets_insert_rows,
    ("sheets", "delete-rows"): cmd_sheets_delete_rows,
    ("sheets", "prepend-row"): cmd_sheets_prepend_row,
    ("drive", "list"): cmd_drive_list,
    ("drive", "share"): cmd_drive_share,
    ("drive", "link-share"): cmd_drive_link_share,
    ("drive", "move"): cmd_drive_move,
    ("drive", "upload"): cmd_drive_upload,
    ("drive", "create-folder"): cmd_drive_create_folder,
    ("drive", "rename"): cmd_drive_rename,
    ("drive", "trash"): cmd_drive_trash,
    ("drive", "search"): cmd_drive_search,
    ("drive", "download"): cmd_drive_download,
    ("drive", "download-folder"): cmd_drive_download_folder,
    ("gmail", "send"): cmd_gmail_send,
    ("gmail", "reply"): cmd_gmail_reply,
    ("gmail", "list"): cmd_gmail_list,
    ("gmail", "read"): cmd_gmail_read,
    ("gmail", "labels"): cmd_gmail_labels,
    ("gmail", "mark-read"): cmd_gmail_mark_read,
    ("gmail", "mark-unread"): cmd_gmail_mark_unread,
}


def main():
    parser = build_parser()
    args = parser.parse_args()

    if not args.service:
        parser.print_help()
        sys.exit(1)

    # Determine subcommand
    cmd_attr = f"{args.service}_cmd"
    sub_cmd = getattr(args, cmd_attr, None)
    if not sub_cmd:
        parser.parse_args([args.service, "--help"])
        sys.exit(1)

    key = (args.service, sub_cmd)
    handler = DISPATCH.get(key)
    if not handler:
        print(f"ERROR: Unknown command: {args.service} {sub_cmd}", file=sys.stderr)
        sys.exit(1)

    handler(args)


if __name__ == "__main__":
    main()
