# Hermes Google Workspace Package

This document describes how a Hermes-style workspace creates Google Docs, Sheets, Slides, Drive files, and Gmail messages using the generic `google-workspace` skill in this repo.

## Components

The package has three moving parts:

1. Agent skill: `skills/google-workspace/SKILL.md`
2. CLI wrapper: `skills/google-workspace/scripts/gog`
3. Runtime implementation: `skills/google-workspace/scripts/google_workspace.py` plus the Node builders under `scripts/rich-*`

The skill tells Codex or another Hermes-compatible agent when and how to use the CLI. The CLI does the actual Google API work.

## Install Targets

Default profile root:

```bash
~/.hermes
```

Installed skill path:

```bash
~/.hermes/skills/google-workspace
```

OAuth credentials path:

```bash
~/.hermes/credentials/google-workspace-oauth.json
```

OAuth client config path:

```bash
~/.hermes/skills/google-workspace/.oauth-client.json
```

The OAuth client file is not committed. It is a local secret-bearing Google Cloud client config.

## What To Install

Install this repo:

```bash
git clone https://github.com/holdenjrussell/google-suite-on-crack.git
cd google-suite-on-crack
```

Install system tools:

```bash
brew install uv node libreoffice poppler
```

Run the repo installer:

```bash
./scripts/install-google-workspace-skill.sh
```

The installer:

- Copies `skills/google-workspace` into the Hermes profile.
- Excludes `.env`, `.oauth-client.json`, `node_modules`, and caches.
- Installs Node dependencies for the DOCX and PPTX builders.
- Creates `~/.local/bin/gog` as a convenience symlink.
- Installs Playwright Chromium when `uv` is available.

## Google Cloud Setup

Use a Google Cloud project that the target Google account can authorize.

Enable these APIs:

- Google Drive API
- Google Docs API
- Google Sheets API
- Google Slides API
- Gmail API

Create OAuth credentials:

1. Open Google Cloud Console.
2. Go to APIs & Services.
3. Configure OAuth consent if needed.
4. Create an OAuth 2.0 Client ID.
5. Choose Desktop app.
6. Download the client JSON.
7. Save it as `~/.hermes/skills/google-workspace/.oauth-client.json`.

Run OAuth:

```bash
uv run ~/.hermes/skills/google-workspace/scripts/setup_oauth.py
```

Verify:

```bash
~/.hermes/skills/google-workspace/scripts/gog auth status
```

## How `gog` Works

`gog` is a small Bash wrapper:

```bash
ROOT="${HERMES_PROFILE_ROOT:-$HOME/.hermes}"
SCRIPT="$ROOT/skills/google-workspace/scripts/google_workspace.py"
export HERMES_PROFILE_ROOT="$ROOT"
uv run "$SCRIPT" "$@"
```

`google_workspace.py` uses inline `uv` script metadata for Python dependencies. That means the user does not need to create a separate virtualenv.

Important Python packages:

- `google-api-python-client`
- `google-auth`
- `google-auth-oauthlib`
- `openpyxl`
- `python-docx`
- `markitdown[pptx]`
- `playwright`
- `Pillow`
- `matplotlib`

Important Node packages:

- `docx`
- `pptxgenjs`
- `react`
- `react-dom`
- `react-icons`
- `sharp`

## Creation Paths

### Google Docs

Command:

```bash
gog docs build-rich --spec-file spec.json --title "Document Title" --link-share
```

Flow:

1. Agent writes a JSON document spec.
2. `google_workspace.py` validates and normalizes the spec.
3. `rich-doc-builder/index.js` creates a `.docx` using `docx`.
4. The Drive API uploads the `.docx` with target MIME type `application/vnd.google-apps.document`.
5. Google converts it into a native Google Doc.
6. The CLI applies optional org, link, or user sharing.

### Google Sheets

Command:

```bash
gog sheets build-rich --spec-file spec.json --title "Spreadsheet Title" --link-share
```

Flow:

1. Agent writes a JSON spreadsheet spec.
2. `google_workspace.py` creates an `.xlsx` using `openpyxl`.
3. The Drive API uploads the `.xlsx` with target MIME type `application/vnd.google-apps.spreadsheet`.
4. Google converts it into a native Google Sheet.
5. The Sheets API auto-resizes columns after upload.
6. The CLI applies optional org, link, or user sharing.

### Google Slides From JSON

Command:

```bash
gog slides build-rich --spec-file deck.json --output /tmp/deck.pptx
gog slides qa /tmp/deck.pptx --output-dir /tmp/deck-qa
gog slides build-rich --spec-file deck.json --title "Deck Title" --link-share
```

Flow:

1. Agent writes a JSON deck spec.
2. `rich-slide-builder/index.js` creates a `.pptx` using `pptxgenjs`.
3. `slides qa` extracts text with `markitdown`.
4. `slides qa` uses LibreOffice and Poppler to render slide images.
5. Optional vision QA runs if `ANTHROPIC_API_KEY` or `GEMINI_API_KEY` exists.
6. The Drive API uploads the `.pptx` with target MIME type `application/vnd.google-apps.presentation`.
7. Google converts it into a native Google Slides deck.

### Google Slides From HTML

Command:

```bash
gog slides build-html ./slides-html --title "Deck Title" --render-dir ./renders --link-share
```

Flow:

1. Agent creates one standalone `.html` file per slide.
2. Playwright renders each HTML slide to a PNG.
3. `html-image-slide-builder/index.js` packages the PNGs into a full-bleed `.pptx`.
4. `slides qa` validates the deck.
5. The Drive API uploads and converts it to Google Slides.

This is the best path for pixel-faithful decks. It produces image-backed slides, so visible text is not natively editable.

### Drive

Drive commands call the Drive API directly:

```bash
gog drive list --type docs
gog drive create-folder "Reports"
gog drive share FILE_ID --email person@example.com --role writer
gog drive link-share FILE_ID
gog drive upload ./local.pdf
gog drive download FILE_ID --output ./file.pdf
```

### Gmail

Gmail commands call the Gmail API directly:

```bash
gog gmail send --to person@example.com --subject "Follow-up" --body "Thanks for the call."
gog gmail list --query "is:unread" --limit 10
gog gmail read --id MESSAGE_ID
gog gmail reply --id MESSAGE_ID --body "Thanks, received."
```

## Theming

The committed default theme is intentionally generic:

```bash
skills/google-workspace/themes/default.json
```

On a new machine, customize by editing:

```bash
~/.hermes/skills/google-workspace/themes/default.json
```

or by setting:

```bash
export GOG_THEME_FILE=/path/to/theme.json
```

Theme JSON can override:

- `colors`
- `fonts`
- `typography`
- `spacing`

Do not commit company-specific colors, logos, account names, or private templates to this generic package.

## Smoke Tests

Before OAuth, local build checks should work:

```bash
gog docs build-rich --spec-file examples/doc-spec.json --output /tmp/example.docx
gog sheets build-rich --spec-file examples/sheet-spec.json --output /tmp/example.xlsx
gog slides build-rich --spec-file examples/deck-spec.json --output /tmp/example.pptx
gog slides qa /tmp/example.pptx --output-dir /tmp/example-qa
```

After OAuth, upload checks:

```bash
gog docs build-rich --spec-file examples/doc-spec.json --title "Example Doc" --link-share
gog sheets build-rich --spec-file examples/sheet-spec.json --title "Example Sheet" --link-share
gog slides build-rich --spec-file examples/deck-spec.json --title "Example Deck" --link-share
```

## Troubleshooting

`Not configured for this profile`:

Run `setup_oauth.py` and confirm credentials exist under `~/.hermes/credentials`.

`OAuth client file not found`:

Save the Google Cloud Desktop OAuth JSON at `~/.hermes/skills/google-workspace/.oauth-client.json`.

`Node.js is required`:

Install Node and rerun `./scripts/install-google-workspace-skill.sh`.

`soffice or pdftoppm not available`:

Install LibreOffice and Poppler.

`Playwright browser not found`:

Run `uv run --with playwright python -m playwright install chromium`.

`403 Forbidden`:

Check that the relevant Google API is enabled and the OAuth user has access to the destination Drive/folder.
