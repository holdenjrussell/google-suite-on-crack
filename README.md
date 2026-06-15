# Google Suite On Crack

Portable Hermes-style Google Workspace automation for Docs, Sheets, Slides, Drive, and Gmail.

This repo packages a generic `google-workspace` skill plus the `gog` CLI wrapper used by Hermes-style agents to create polished Google files from JSON specs and HTML slide sources.

## Install

Clone this repo on the new machine:

```bash
git clone https://github.com/holdenjrussell/google-suite-on-crack.git
cd google-suite-on-crack
```

Install basic system tools:

```bash
brew install uv node libreoffice poppler
```

Install the skill into the active Hermes profile:

```bash
./scripts/install-google-workspace-skill.sh
```

By default this installs to:

```bash
~/.hermes/skills/google-workspace
```

To install into a different profile root:

```bash
HERMES_PROFILE_ROOT=/path/to/profile ./scripts/install-google-workspace-skill.sh
```

## Google OAuth Setup

Create or choose a Google Cloud project, then enable:

- Google Drive API
- Google Docs API
- Google Sheets API
- Google Slides API
- Gmail API

Create an OAuth 2.0 Client ID as a Desktop app. Download the client JSON and save it as:

```bash
~/.hermes/skills/google-workspace/.oauth-client.json
```

Run the consent flow:

```bash
uv run ~/.hermes/skills/google-workspace/scripts/setup_oauth.py
```

Verify:

```bash
~/.hermes/skills/google-workspace/scripts/gog auth status
```

## Quick Examples

Create a Google Doc:

```bash
cat examples/doc-spec.json | gog docs build-rich --title "Operating Memo" --link-share
```

Create a Google Sheet:

```bash
cat examples/sheet-spec.json | gog sheets build-rich --title "Performance Tracker" --link-share
```

Create a Google Slides deck:

```bash
gog slides build-rich --spec-file examples/deck-spec.json --output /tmp/deck.pptx
gog slides qa /tmp/deck.pptx --output-dir /tmp/deck-qa
gog slides build-rich --spec-file examples/deck-spec.json --title "Quarterly Review" --link-share
```

Render HTML slides into a deck:

```bash
gog slides build-html ./slides-html --title "Board Deck" --render-dir ./renders --link-share
```

## What Is Included

- `skills/google-workspace/SKILL.md`: agent-facing workflow instructions.
- `skills/google-workspace/scripts/gog`: wrapper command.
- `skills/google-workspace/scripts/google_workspace.py`: Google Workspace CLI.
- `skills/google-workspace/scripts/setup_oauth.py`: one-time OAuth setup.
- `skills/google-workspace/scripts/rich-doc-builder`: Node DOCX builder.
- `skills/google-workspace/scripts/rich-slide-builder`: Node PPTX builder.
- `skills/google-workspace/scripts/html-image-slide-builder`: image-backed deck builder.
- `skills/google-workspace/themes/default.json`: neutral default theme.
- `docs/HERMES_GOOGLE_WORKSPACE.md`: detailed architecture and install notes.

No OAuth client secrets, refresh tokens, credentials, account names, or company-specific branding are committed.
