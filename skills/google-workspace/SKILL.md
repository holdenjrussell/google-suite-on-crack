---
name: google-workspace
description: Create, edit, export, and share Google Docs, Sheets, Slides, Drive files, and Gmail messages through the local Hermes-style `gog` wrapper. Use when the user asks to create polished documents, spreadsheets, presentations, HTML-rendered decks, Drive folders/files, or send/read Gmail through Google Workspace APIs.
---

# Google Workspace

Use this skill to create production-ready Google Workspace files from structured specs. The local CLI is `gog`, backed by `scripts/google_workspace.py`. It stores OAuth credentials under the active profile root and uses Google APIs plus local builders.

## Non-Negotiables

1. Use JSON specs for new Docs, Sheets, and Slides. Do not pass markdown as document content.
2. Use `docs build-rich` for new Google Docs.
3. Use `sheets build-rich` for new Google Sheets.
4. Use `slides build-rich` for normal Google Slides decks.
5. Use `slides build-html` when visual fidelity matters more than native editability.
6. Run `slides qa` on every local `.pptx` before presenting a deck as final.
7. Never print OAuth tokens, client secrets, refresh tokens, or raw private file payloads in chat.

## Setup Assumptions

The package should be installed at:

```bash
${HERMES_PROFILE_ROOT:-$HOME/.hermes}/skills/google-workspace
```

The wrapper is:

```bash
${HERMES_PROFILE_ROOT:-$HOME/.hermes}/skills/google-workspace/scripts/gog
```

Credentials live outside the skill folder:

```bash
${HERMES_PROFILE_ROOT:-$HOME/.hermes}/credentials/google-workspace-oauth.json
```

If `gog auth status` says the profile is not configured, run:

```bash
uv run ${HERMES_PROFILE_ROOT:-$HOME/.hermes}/skills/google-workspace/scripts/setup_oauth.py
```

The OAuth client file must be placed at:

```bash
${HERMES_PROFILE_ROOT:-$HOME/.hermes}/skills/google-workspace/.oauth-client.json
```

Required Google APIs: Drive, Docs, Sheets, Slides, and Gmail.

## How Creation Works

Docs:

1. Build a `.docx` from JSON with the Node `docx` builder.
2. Upload it to Drive with MIME type `application/vnd.google-apps.document`.
3. Google converts it into a native Google Doc.

Sheets:

1. Build an `.xlsx` from JSON with `openpyxl`.
2. Upload it to Drive with MIME type `application/vnd.google-apps.spreadsheet`.
3. Google converts it into a native Google Sheet.
4. The CLI auto-resizes columns after upload.

Slides from JSON:

1. Build a `.pptx` from JSON with `pptxgenjs`.
2. Run local QA on the `.pptx`.
3. Upload it to Drive with MIME type `application/vnd.google-apps.presentation`.
4. Google converts it into a native Google Slides deck.

Slides from HTML:

1. Render standalone HTML files to full-slide PNGs with Playwright.
2. Package the PNGs into a full-bleed `.pptx`.
3. Run local QA.
4. Upload and convert to native Google Slides.

## Docs Pattern

Use `docs build-rich` and provide a JSON spec through stdin or `--spec-file`.

```bash
cat spec.json | gog docs build-rich --title "Operating Memo" --link-share
```

Minimal spec:

```json
{
  "theme": {
    "dark": "1F2937",
    "accent": "2563EB",
    "accent2": "10B981",
    "lightBg": "F8FAFC"
  },
  "sections": [
    {
      "children": [
        {"type": "heading", "level": 1, "text": "Operating Memo"},
        {"type": "subtitle", "text": "Prepared for the leadership team"},
        {"type": "accentBar", "color": "2563EB"},
        {"type": "paragraph", "text": "This memo summarizes the decision, context, and next steps."},
        {"type": "table", "headers": ["Area", "Owner", "Status"], "rows": [["Launch", "Team", "Ready"]]},
        {"type": "callout", "title": "Decision", "body": "Proceed with the next milestone after stakeholder review."}
      ]
    }
  ]
}
```

Common element types: `heading`, `subtitle`, `paragraph`, `richParagraph`, `accentBar`, `divider`, `kpiRow`, `callout`, `table`, `richTable`, `bullets`, `numberedList`, `pageBreak`, `spacer`, `image`, `hyperlink`, `linkRow`.

## Sheets Pattern

Use `sheets build-rich` for new spreadsheets.

```bash
cat spec.json | gog sheets build-rich --title "Performance Tracker" --link-share
```

Minimal spec:

```json
{
  "sheets": [
    {
      "name": "Summary",
      "frozenRows": 1,
      "data": [
        ["Metric", "Value", "Owner"],
        ["Revenue", 42000, "Finance"],
        ["Conversion Rate", 0.041, "Growth"]
      ],
      "styles": [
        {"range": "B2:B100", "numberFormat": "$#,##0"},
        {"range": "B3:B100", "numberFormat": "0.00%"}
      ]
    }
  ]
}
```

Useful features: `frozenRows`, `tabColor`, `columnWidths`, `styles`, `conditionalFormats`, `charts`, formulas in cell values, multiple tabs.

## Slides Pattern

Use `slides build-rich` for normal decks.

```bash
gog slides build-rich --spec-file deck.json --output /tmp/deck.pptx
gog slides qa /tmp/deck.pptx --output-dir /tmp/deck-qa
gog slides build-rich --spec-file deck.json --title "Quarterly Review" --link-share
```

Minimal spec:

```json
{
  "theme": {
    "dark": "1F2937",
    "accent": "2563EB",
    "accent2": "10B981",
    "bg": "FFFFFF"
  },
  "slides": [
    {"layout": "title", "data": {"title": "Quarterly Review", "subtitle": "June 2026"}},
    {"layout": "kpi", "data": {"title": "Key Metrics", "kpis": [
      {"value": "$42K", "label": "Revenue", "icon": "FaDollarSign"},
      {"value": "4.1%", "label": "Conversion", "icon": "FaChartLine"}
    ]}},
    {"layout": "content", "data": {"title": "Findings", "bullets": ["Retention improved", "Paid efficiency declined"]}},
    {"layout": "closing", "data": {"title": "Next Steps", "subtitle": "Review owners and deadlines"}}
  ]
}
```

Layout types: `title`, `section`, `kpi`, `content`, `two-column`, `table`, `dark-table`, `card-grid`, `two-box`, `numbered-cards`, `priority-list`, `action-table`, `image`, `closing`.

## HTML Slide Workflow

Use `slides build-html` for decks where exact visual appearance matters. Create one standalone `.html` file per slide in one folder. Keep each slide at 960 x 540 or pass explicit `--width` and `--height`.

```bash
gog slides build-html ./slides-html \
  --title "Board Deck" \
  --render-dir ./renders \
  --output ./board-deck.pptx

gog slides qa ./board-deck.pptx --output-dir ./qa

gog slides build-html ./slides-html \
  --title "Board Deck" \
  --render-dir ./renders \
  --link-share
```

This produces image-backed slides. They are pixel-faithful, but text and shapes are not natively editable unless a separate editable underlay is built by hand.

## Drive And Gmail

Drive examples:

```bash
gog drive create-folder "Client Reports"
gog drive list --type docs
gog drive share FILE_ID --email person@example.com --role writer
gog drive link-share FILE_ID
gog drive export FILE_ID --format pdf --output report.pdf
```

Gmail examples:

```bash
gog gmail send --to person@example.com --subject "Follow-up" --body "Thanks for the call."
gog gmail list --query "is:unread" --limit 10
gog gmail read --id MESSAGE_ID
```

## Theming

Default output uses a neutral professional palette. To customize it without editing code, add:

```bash
${HERMES_PROFILE_ROOT:-$HOME/.hermes}/skills/google-workspace/themes/default.json
```

or set:

```bash
export GOG_THEME_FILE=/path/to/theme.json
```

Theme JSON can override `colors`, `fonts`, `typography`, and `spacing`. Keep themes brand-generic unless the user explicitly provides brand rules.

## References

Read `references/api-quick-ref.md` when using low-level Docs, Slides, Sheets, or Drive API concepts such as MIME types, coordinate systems, chart types, or exports.
