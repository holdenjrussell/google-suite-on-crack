#!/usr/bin/env bash
set -euo pipefail

REPO_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
PROFILE_ROOT="${HERMES_PROFILE_ROOT:-$HOME/.hermes}"
SKILL_SRC="$REPO_ROOT/skills/google-workspace"
SKILL_DEST="$PROFILE_ROOT/skills/google-workspace"
BIN_DIR="$HOME/.local/bin"

if [ ! -d "$SKILL_SRC" ]; then
  echo "ERROR: skill source not found at $SKILL_SRC" >&2
  exit 1
fi

mkdir -p "$PROFILE_ROOT/skills" "$PROFILE_ROOT/credentials" "$BIN_DIR"

rsync -a --delete \
  --exclude ".env" \
  --exclude ".oauth-client.json" \
  --exclude "node_modules" \
  --exclude "__pycache__" \
  "$SKILL_SRC/" "$SKILL_DEST/"

chmod +x \
  "$SKILL_DEST/scripts/gog" \
  "$SKILL_DEST/scripts/google_workspace.py" \
  "$SKILL_DEST/scripts/google_workspace_safe.sh" \
  "$SKILL_DEST/scripts/setup_oauth.py"

if command -v npm >/dev/null 2>&1; then
  (
    cd "$SKILL_DEST/scripts/rich-doc-builder"
    npm install
  )

  (
    cd "$SKILL_DEST/scripts/rich-slide-builder"
    npm install
  )
else
  echo "WARNING: npm not found. Install Node.js and run npm install in the rich-* builder folders." >&2
fi

BIN_LINK_STATUS="created"
if [ -e "$BIN_DIR/gog" ] || [ -L "$BIN_DIR/gog" ]; then
  if [ -L "$BIN_DIR/gog" ] && [ "$(readlink "$BIN_DIR/gog")" = "$SKILL_DEST/scripts/gog" ]; then
    BIN_LINK_STATUS="already points to this install"
  elif [ "${GOG_OVERWRITE_BIN:-0}" = "1" ]; then
    ln -sfn "$SKILL_DEST/scripts/gog" "$BIN_DIR/gog"
    BIN_LINK_STATUS="overwritten"
  else
    BIN_LINK_STATUS="skipped because $BIN_DIR/gog already exists; set GOG_OVERWRITE_BIN=1 to replace it"
  fi
else
  ln -s "$SKILL_DEST/scripts/gog" "$BIN_DIR/gog"
fi

if command -v uv >/dev/null 2>&1; then
  uv run --with playwright python -m playwright install chromium >/dev/null || true
else
  echo "WARNING: uv not found. Install uv so gog can resolve Python dependencies automatically." >&2
fi

cat <<EOF
Installed google-workspace skill.

Skill path:
  $SKILL_DEST

Wrapper:
  $SKILL_DEST/scripts/gog

Optional PATH helper:
  $BIN_DIR/gog ($BIN_LINK_STATUS)

Next steps:
  1. Create a Google Cloud OAuth Desktop client JSON.
  2. Save it as:
     $SKILL_DEST/.oauth-client.json
  3. Enable Google Drive, Docs, Sheets, Slides, and Gmail APIs.
  4. Run:
     uv run $SKILL_DEST/scripts/setup_oauth.py
  5. Verify:
     $SKILL_DEST/scripts/gog auth status

If $BIN_DIR is not on PATH, add it or call the full wrapper path.
EOF
