#!/usr/bin/env bash
# Safe wrapper for google_workspace.py
# Validates credentials exist before running. Does NOT require Slack env vars
# (unlike ad-gen scripts) because Workspace output goes to Google, not Slack.
#
# Usage:
#   ./google_workspace_safe.sh slides create "My Presentation"
#   ./google_workspace_safe.sh docs create "My Document"
#   ./google_workspace_safe.sh auth status

set -euo pipefail

SCRIPT_PATH="$0"
SKILL_DIR="${SCRIPT_PATH%/scripts/*}"
SCRIPT_DIR="${SKILL_DIR}/scripts"
SKILL_ROOT="${SKILL_DIR%/*}"
PROFILE_ROOT="${SKILL_ROOT%/*}"
CREDS_FILE="$PROFILE_ROOT/credentials/google-workspace-oauth.json"

if [ ! -f "$CREDS_FILE" ]; then
    echo "ERROR: Google Workspace credentials not found at $CREDS_FILE" >&2
    echo "Run: uv run --no-sync $SCRIPT_DIR/setup_oauth.py" >&2
    exit 1
fi

exec uv run --no-sync "$SCRIPT_DIR/google_workspace.py" "$@"
