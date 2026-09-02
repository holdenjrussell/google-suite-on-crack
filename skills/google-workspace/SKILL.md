---
name: google-workspace
description: Create and manage Google Sheets, Slides, Docs, Drive files, and Gmail via the `gog` wrapper with per-profile OAuth. Use for any spreadsheet/deck/document creation or editing, dashboards, reports, native tables, charts, or Drive/Gmail operations.
tags:
  - google-workspace
  - google-sheets
  - google-drive
  - docs
  - slides
---

# Google Workspace

Create polished, presentation-ready Google Sheets, Slides, Docs, and manage Drive files via Google Workspace APIs with per-profile OAuth credentials.

## CRITICAL RULES

1. **NEVER pass markdown to any command.** No `#`, `**`, `- `, `1.`, or ` ``` `. The script REJECTS markdown. Use JSON specs.
2. **Sheets: ALWAYS use `sheets build-native` for new spreadsheets.** It compiles a spec into NATIVE Sheets API objects — real tables, native charts, conditional formats, themes — fully editable afterward. `sheets build-rich` (xlsx-convert) is the legacy fallback only.
3. **Formula-first.** Anything derivable is a LIVE FORMULA, never a baked value: computed columns (`formula` on the column), totals (`totals` block → SUBTOTAL), KPIs (`formula` on the item), deltas, sparklines. A sheet whose numbers don't recalculate is a defect.
4. **Every edit is also a formatting pass.** Use `sheets append-rows` (inherits formats, extends tables/banding, re-fills formula columns), `sheets apply` (spec blocks onto existing files), or `sheets restyle` (full design pass over a raw tab). Never dump raw values with `sheets write` into a styled sheet without following up — and never leave a sheet as unstyled text.
5. **Slides: ALWAYS `slides build-rich`** (uploads convert to a NATIVE Google Slides file). Run `slides qa` on the local .pptx before uploading. **Docs: ALWAYS `docs build-rich`.**
6. **Themes, not ad-hoc colors.** Pass `"theme": "midnight" | "clean" | "boardroom" | "forest" | "ember"` (or a brand JSON in `themes/`). The same theme names work across Sheets, Slides, and Docs. Only Google-available fonts (Montserrat, Inter, Lexend, Playfair Display, Source Sans Pro, Open Sans, Roboto) — Calibri/Aptos/Segoe UI get auto-replaced with a warning.
7. **NEVER bypass the `gog` wrapper with raw Python Google API calls.** It handles OAuth, profile isolation, and org sharing.
8. **Do not treat CGK Sheets/Drive work as blocked until `gog` is tried.** A public `docs.google.com/.../export` 401/403 means the anonymous path failed, not that access is missing. Verify with `gog auth status`, then `gog drive search` / `gog sheets read`.
9. **After ANY change to this skill, mirror it to the GitHub repo** this repo (brand-generic parts) and to the `~/.claude/skills/` + `~/.codex/skills/` copies. The profile dir is the live source of truth; the repo is the portable mirror.

## Sheets — Native Builder (PRIMARY)

```bash
cat spec.json | gog sheets build-native --title "Ad Dashboard" --theme midnight --link-share
# add --dry-run to print the exact API requests without touching Google
```

### Spec v2 (block-based, per tab)

```json
{
  "title": "Ad Performance Command Center",
  "theme": "midnight",
  "tabs": [
    {
      "name": "Dashboard", "hideGridlines": true,
      "blocks": [
        {"type": "titleBar", "title": "Ad Performance", "subtitle": "auto-date"},
        {"type": "kpiRow", "items": [
          {"label": "Revenue", "formula": "=SUM(Data!C2:C)", "format": "currency0",
           "delta": {"formula": "=(SUM(Data!C2:C)-98000)/98000", "goodIsUp": true}},
          {"label": "ROAS", "formula": "=IFERROR(SUM(Data!C2:C)/SUM(Data!B2:B),0)", "format": "ratio"}]},
        {"type": "chart", "chart": "combo", "title": "Spend vs Revenue", "data": "Data!A1:C13",
         "position": {"cell": "A8", "wCells": 6, "hRows": 17},
         "series": [{"type": "column"}, {"type": "line"}]}
      ]
    },
    {
      "name": "Data",
      "blocks": [{
        "type": "table", "name": "Campaigns", "native": true,
        "columns": [
          {"header": "Campaign", "type": "text"},
          {"header": "Spend", "type": "currency"},
          {"header": "Revenue", "type": "currency"},
          {"header": "ROAS", "type": "ratio", "formula": "=IFERROR({col:Revenue}{row}/{col:Spend}{row},0)"},
          {"header": "Status", "type": "dropdown", "options": [
            {"value": "Scaling", "color": "good"}, {"value": "Watch", "color": "warn"}, {"value": "Kill", "color": "bad"}]},
          {"header": "Launched", "type": "date"},
          {"header": "Verified", "type": "checkbox"}],
        "rows": [["Prospecting — Broad", 18432.11, 41290.55, null, "Scaling", "2026-05-14", true]],
        "totals": {"label": "Total", "aggregates": {"Spend": "SUM", "Revenue": "SUM",
          "ROAS": "FORMULA:=IFERROR(SUBTOTAL(109,{colrange:Revenue})/SUBTOTAL(109,{colrange:Spend}),0)"}},
        "conditionalFormats": [{"columns": ["ROAS"], "preset": "goodBad", "midpoint": 1.5}]
      }]
    }
  ]
}
```

**Block types:** `titleBar`, `kpiRow` (formula KPIs + colored delta arrows), `table` (native Sheets table or banding fallback with `native:false`), `chart`, `pivot`, `slicer`, `text`, `spacer`.

**Column types:** `text`, `number`, `integer`, `currency`, `currency0`, `percent`, `ratio` (0.00x), `date`, `datetime`, `checkbox`, `dropdown` (chip UI + per-option color tints), `rating`, `delta` (▲/▼ colored), `sparkline` (formula required), `formula`.

**Formula tokens:** `{row}` (current row), `{col:Header}` (column letter), `{colrange:Header}` (body range), `{firstrow}`, `{lastrow}`. Totals use SUBTOTAL + INDEX anchoring so appends never break them. Prefer open ranges (`Data!C2:C`) in KPIs so they survive appends.

**Chart types:** `column`, `bar`, `line`, `area`, `stepped`, `combo` (per-series `type` overrides), `pie`, `donut`, `scorecard` (`value` + `baseline` ranges), plus raw specs for `treemap|waterfall|histogram|bubble|candlestick`.

**Conditional presets:** `goodBad` (midpoint split), `heatmap` (min/mid/max gradient), `dataBar` (white→accent gradient), `textFlags` (`flags: [{text, style: good|warn|bad}]`), or raw API `rule`.

**Number formats:** `currency`, `currency0`, `currencyCompact`, `currencyM`, `accounting`, `percent`, `percent2`, `ratio`, `integer`, `decimal`, `date`, `dateShort`, `dateTime`, `deltaPercent`, `deltaNumber`, `deltaCurrency`, or any raw pattern string.

### Editing existing spreadsheets (formatting hygiene built in)

```bash
# Append rows: inherits row formats, extends native table/banding, re-fills formula columns
gog sheets append-rows <id> --sheet Campaigns --data '[["New Campaign", 1200, 3400, null, "Watch", "2026-07-10", false]]'

# Apply new blocks/tabs to an existing spreadsheet (same spec vocabulary)
cat blocks.json | gog sheets apply <id>

# Full design pass over a raw/ugly tab: infers column types, applies theme, banding, widths, freeze, filter
gog sheets restyle <id> --sheet "Sheet1" --theme clean [--as-table]

# Visual QA: export tabs → PDF → PNGs (inspect before sharing)
gog sheets qa <id> --output-dir ./sheet-qa
```

Rows may be arrays or `{"Header": value}` objects. The builder stores each tab's column spec as developer metadata (`gog.tabspec`), so appends/restyles know the types and formulas even without the original spec. Dropdown/checkbox validation and conditional formats are written with open-ended ranges so appended rows inherit them automatically.

Offline request validation (no auth needed): `--dry-run` then
`uv run scripts/validate_requests.py out.json --api sheets --dry-run-output` — validates every request against Google's discovery schema.

### Sheets command reference

| Command | Description |
| --- | --- |
| `sheets build-native [--theme N] [--dry-run] [--folder ID] [--link-share] [--share EMAIL]` | **PRIMARY** — native Google Sheet from spec v2 |
| `sheets apply <id> [--dry-run]` | Apply spec blocks to existing spreadsheet |
| `sheets append-rows <id> --sheet S --data JSON` | Typed append + formatting extension |
| `sheets restyle <id> [--sheet S] [--theme N] [--as-table]` | Design pass over existing tab |
| `sheets qa <id> [--output-dir D]` | Export → PNGs for visual QA |
| `sheets read <id> [--range A1:Z100]` | Read data (chunk 500-1000 rows for big sheets) |
| `sheets write <id> --range A1 --data JSON` | Raw write — follow with restyle/format on styled sheets |
| `sheets format <id> --range R --style JSON` | Format cells (precise masks; preserves untouched props) |
| `sheets add-chart / add-tab / add-dated-tab / delete-tab / conditional-format / auto-resize / insert-rows / delete-rows / prepend-row` | Element edits |
| `sheets get / download / analyze / query` | Inspect/export |
| `sheets build-rich [legacy]` | xlsx-convert path (fallback only) |

## Slides — `slides build-rich` (converts to NATIVE Google Slides)

```bash
gog slides build-rich --spec-file deck.json --output deck.pptx   # 1. build locally
gog slides qa deck.pptx --output-dir ./qa/                       # 2. MANDATORY visual QA
gog slides build-rich --spec-file deck.json --title "Final" --link-share   # 3. upload (native Slides)
```

Upload converts to a native, editable Google Slides file (returns `presentationId`; `--keep-pptx` opts out).

**Layouts:** `title`, `agenda`, `section`, `kpi` (delta arrows via `delta`/`change`), `chart` (native pptxgenjs charts + optional side `bullets`), `content`, `two-column`, `table`, `dark-table`, `card-grid`, `two-box`, `numbered-cards`, `priority-list`, `action-table`, `quote`, `image`, `closing`.

**Per-slide speaker notes:** `"notes": "..."` on any slide.

```json
{
  "title": "Q2 Review", "theme": "midnight",
  "slides": [
    {"layout": "title", "data": {"title": "Q2 Review", "subtitle": "Growth — July 2026"}, "notes": "Open with the ROAS recovery."},
    {"layout": "agenda", "data": {"items": [{"title": "Summary", "subtitle": "Quarter at a glance"}, {"title": "Winners"}]}},
    {"layout": "kpi", "data": {"title": "Quarter at a Glance", "kpis": [
      {"value": "$348K", "label": "Revenue", "icon": "FaChartLine", "delta": "+31%"}]}},
    {"layout": "chart", "data": {"title": "Weekly Trend", "chartType": "column",
      "categories": ["W1", "W2"], "series": [{"name": "Revenue", "values": [19100, 20500]}],
      "sideTitle": "What changed", "bullets": ["UGC format unlocked scale"], "source": "Ads Manager"}},
    {"layout": "quote", "data": {"quote": "Scale what works.", "attribution": "Growth sync"}},
    {"layout": "closing", "data": {"title": "Questions?", "subtitle": "growth@brand.com"}}
  ]
}
```

**Hard rules (builder-checked):** name a theme; tables ≤5 columns; ≤2 consecutive same layouts; KPI icons required (`Fa*` names — FaDollarSign, FaChartLine, FaTrophy, FaRocket...); no emoji in titles; start `title`, end `closing`; `section` dividers for >8 slides; ≥3 layout types per deck.

**Authoring guidance (what separates a 9/10 deck from a 6/10):**
- Claim-led titles: "UGC compilations carried the quarter", not "Weekly Spend vs Revenue".
- Every table slide gets a `takeaway` — turn rows into a decision.
- `card-grid` cards accept `imagePath`/`imageUrl` — show the actual winning creative frames.
- KPI deltas: set `goodIsUp: false` on spend-like metrics so growth isn't auto-green.
- Real contacts and brand names on `title` (`brand`) and `closing` — never placeholders.
- Pie/donut silently drop zero/negative slices — filter your data first.
- `section` accepts `number` for oversized index numerals ("02").

## Docs — `docs build-rich`

```bash
cat <<'EOF' | gog docs build-rich --title "Monthly Report" --link-share
{
  "theme": "midnight",
  "header": "Confidential",
  "sections": [{"children": [
    {"type": "heading", "level": 1, "text": "Monthly Performance Report"},
    {"type": "subtitle", "text": "Growth Team — July 2026"},
    {"type": "accentBar"},
    {"type": "kpiRow", "items": [{"value": "$42K", "label": "Revenue"}, {"value": "3.8x", "label": "ROAS"}]},
    {"type": "callout", "title": "Key Insight", "body": "Compilation creative rewrote the brief."},
    {"type": "richTable", "headers": ["Metric", "Value"], "rows": [["Revenue", "$42,000"]], "style": {"zebra": true}},
    {"type": "bullets", "items": ["Organic up 15%", "Paid ROAS up 12%"]}
  ]}]
}
EOF
```

**Element types:** `heading`, `subtitle`, `paragraph`, `accentBar`, `divider`, `kpiRow`, `callout`, `table`, `richTable` (numeric cells auto right-align), `bullets`, `numberedList`, `personaCard`, `conceptHeader`, `tag`, `pageBreak`, `spacer`, `image`, `hyperlink`, `linkRow`.

Element-by-element commands (`docs add-text`, `add-table`, `add-list`, `add-image`, `add-section`, `add-divider`, `add-header`, `add-footer`, `replace-text`, `delete-range`, `add-tab`) are for EDITS to existing docs only.

**Large rewrites of existing Docs:** don't chain `replace-text` through numbered lists/tables (0-row matches, style bleed). Export a backup, delete body content via the API, insert clean text, re-apply paragraph styles, re-export to verify. `deleteParagraphBullets` normalizes accidental inherited bullets.

## Themes

`themes/*.json` at the skill root — shared by Sheets, Slides, and Docs builders. Built-ins: `midnight` (indigo/cyan on slate), `clean` (blue steel), `boardroom` (charcoal/bronze, Playfair), `forest`, `ember`. A brand file drops in as `themes/<brand>.json` with `palette` (primary, accent, accent2, bg, surface, text, muted, good/bad/warn + *Bg variants, chartSeries[6]) and `fonts` {heading, body}. Sheets also sets the native spreadsheet theme (fonts + 9 theme colors), so manual edits inherit the look.

## Auth

| Command | Description |
| --- | --- |
| `auth status` | Check credentials validity |

Re-auth: `uv run ~/.hermes/skills/google-workspace/scripts/setup_oauth.py` (browser flow).

## Drive

| Command | Description |
| --- | --- |
| `drive list [--folder ID] [--type slides\|docs\|sheets]` | List files |
| `drive share <id> --email E --role reader\|writer\|commenter` / `--anyone` | Share |
| `drive link-share <id>` | Anyone-with-link |
| `drive move <id> --to FOLDER` / `upload` / `create-folder` / `rename` / `trash` / `search` / `download` / `download-folder` | File ops |

## Gmail

| Command | Description |
| --- | --- |
| `gmail send --to E --subject S --body B [--cc] [--bcc] [--from ALIAS]` | Send |
| `gmail reply --id MSG --body B` | Reply in-thread |
| `gmail list [--query Q] [--limit N] [--label INBOX]` | List with snippets |
| `gmail read --id MSG` / `labels` / `mark-read` / `mark-unread` | Read/manage |

Gmail needs scopes `gmail.send/readonly/modify` — re-run `setup_oauth.py` if credentials predate Gmail support.

## Human-in-the-loop: "Needs Review" tab

For automated updates involving PDF parsing or external lookups: stage into a `Needs Review` tab with source links, highlight ambiguous matches, wait for human confirmation before merging into `Master`.

## Troubleshooting

| Error | Cause | Fix |
| --- | --- | --- |
| "Markdown detected" | Markdown passed to a command | Use JSON specs |
| "Not configured for this profile" | No OAuth credentials | Run `setup_oauth.py` |
| "invalid_grant: Token has been expired or revoked" | Refresh token dead | Re-run `setup_oauth.py` (browser) |
| 403 on export of big Sheets / `exportSizeLimitExceeded` | Export size cap | `sheets read` in 500-1000 row chunks |
| 404 from Drive permissions on Shared Drive files | Missing `supportsAllDrives=True` | Use gog share paths (already pass it) |
| `Range exceeds grid limits` on write | Tab grid has fewer columns than the target range | Use `updateSheetProperties` to grow `columnCount`, then retry |
| `sheets apply` fails with `Attempting to write row ... beyond the last requested row of: 199` | New tabs created inside `apply` default to 200 rows, but the spec contains a larger table | Confirm the target tabs do not already exist, pre-create each with `gog sheets add-tab <id> --title "Tab Name"` (the command creates a 1000-row grid), rerun `apply --dry-run` plus `validate_requests.py`, then run `apply` |
| `JSONDecodeError` on `sheets read` of 3k+ rows | Truncated output | Chunk reads 500-1000 rows |
| Shell `ARG_MAX` on huge `--data` | Inline JSON too big | Batch writes ~200 rows, or `--spec-file` |
| "Node not found" | Node.js missing | Node ≥22 in PATH |
| Slide builder "Cannot find module" | node_modules missing | `npm ci` in `scripts/rich-slide-builder/` (and `rich-doc-builder/`) |
| `docs build-rich` fails with `ENOENT` in a temp directory | `--title` contains `/` or another path-separator character and is reused as a temp filename | Use a filename-safe title (for example, `FBA Feb 15 Plus`, not `FBA 2/15+`) |
| Need to verify a built Google Doc | Current wrapper has no `docs info`, `docs read`, or `docs render` subcommands | Use `gog docs get <id>` for structural readback and `gog docs export <id> --format pdf|docx --output <path>` for render/export QA |

## Skill sync topology (RULE 9 details)

- **Live source of truth:** `~/.hermes/skills/google-workspace/` (the gateway loads this).
- **Runtime copies:** `~/.claude/skills/google-workspace/`, `~/.codex/skills/google-workspace/` — same scripts; SKILL.md may trim Hermes-only notes.
- **Portable mirror:** `github.com/holdenjrussell/google-suite-on-crack` → `skills/google-workspace/` + `examples/` + `themes/`. CGK-specific references and credentials NEVER go to the repo.
- After edits: copy changed files to the mirrors, commit with a message describing the visual/behavioral change and QA evidence.

## Per-Profile Isolation

- Per-profile `credentials/google-workspace-oauth.json`
- OAuth client ID shared across profiles (project-level)
- Workspace root auto-detected via script path
