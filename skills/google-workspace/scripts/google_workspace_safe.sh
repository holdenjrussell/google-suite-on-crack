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
case "$SKILL_DIR" in
    */skills/*)
        PROFILE_ROOT="${SKILL_DIR%%/skills/*}"
        ;;
    *)
        PROFILE_ROOT="${HERMES_STATE_DIR:-${HERMES_PROFILE_ROOT:-$HOME/.hermes}}"
        ;;
esac
CREDS_FILE="$PROFILE_ROOT/credentials/google-workspace-oauth.json"

if [ ! -f "$CREDS_FILE" ]; then
    echo "ERROR: Google Workspace credentials not found at $CREDS_FILE" >&2
    echo "Run: uv run --no-sync $SCRIPT_DIR/setup_oauth.py" >&2
    exit 1
fi

if [ "${1:-}" = "drive" ] && [ "${2:-}" = "inventory" ]; then
    shift 2
    exec uv run --no-sync "$SCRIPT_DIR/drive_inventory.py" "$@"
fi

exec uv run --no-sync "$SCRIPT_DIR/google_workspace.py" "$@"
