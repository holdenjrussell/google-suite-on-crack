# Google Workspace Skill v2 — Architecture

Goal: every generated Sheet/Deck/Doc looks designed-by-a-pro, stays fully editable,
uses live formulas wherever a value is derivable, and every EDIT re-applies formatting.
Brand-generic core + theme tokens; CGK-specific refs stay in the Hermes profile.

## Non-negotiable product rules (from owner)
1. Formula-first: computed columns, totals, KPis, deltas, sparklines are FORMULAS, not baked values.
2. Every edit = data write + formatting pass (extend banding/formats/validation/table ranges, retype values, resize). Never raw text dumps.
3. Beautiful by default: zero-config specs must come out polished; everything overridable.
4. Google-safe fonts only (must exist in Google's font list, so conversion never substitutes):
   headings: Montserrat / Playfair Display / Lexend; body: Inter / Open Sans / Source Sans Pro / Roboto.
   BANNED: Calibri, Trebuchet MS, Aptos, Segoe UI (silent fallback in Google).

## Sheets v2 (flagship) — native-first
New module `scripts/sheets_native.py` (imported by google_workspace.py; single `gog` entry preserved).

Pipeline: spec v2 → compile → `spreadsheets.create` + one `batchUpdate` (values via updateCells with
typed CellData: numberValue/boolValue/formulaValue/stringValue; dates as serial + DATE format).

Commands:
- `gog sheets build-native [--spec-file F] [--title T] [--folder ID] [--link-share] [--theme NAME] [--dry-run]`
- `gog sheets apply <id> --spec-file F [--dry-run]`      # same vocabulary, applied to existing spreadsheet
- `gog sheets append-rows <id> --sheet S --data JSON`    # typed write + formula fill + format extension + resize
- `gog sheets restyle <id> [--sheet S] [--theme NAME]`   # full design pass over an existing tab (infer types, restyle)
- `gog sheets qa <id> [--output-dir D]`                  # export tabs → PNG for vision QA (needs auth)
- `--dry-run` prints the exact requests JSON; `scripts/validate_requests.py` validates against the
  Sheets v4 discovery schema offline.

Spec v2 per tab — block-based:
```json
{
  "theme": "midnight",                      // or inline {palette..., fonts...}
  "title": "Q3 Performance",
  "tabs": [{
    "name": "Dashboard", "tabColor": "auto", "hideGridlines": true,
    "blocks": [
      {"type": "titleBar", "title": "Q3 Performance", "subtitle": "auto-date"},
      {"type": "kpiRow", "items": [
         {"label": "Revenue", "formula": "=SUM(Data!C:C)", "format": "currencyCompact", "delta": {"formula": "=...", "goodIsUp": true}},
         {"label": "ROAS", "formula": "=IFERROR(SUM(Data!C:C)/SUM(Data!B:B),0)", "format": "ratio"}]},
      {"type": "chart", "chart": "column", "title": "Revenue by Week", "data": "Data!A1:C13", "position": {"cell": "A8", "wCells": 6, "hRows": 18}},
      {"type": "table", "name": "Campaigns", "native": true, "columns": [
         {"header": "Campaign", "type": "text", "width": 220},
         {"header": "Spend", "type": "currency"},
         {"header": "Revenue", "type": "currency"},
         {"header": "ROAS", "type": "ratio", "formula": "=IFERROR(R[]C[-1]/R[]C[-2],0)"},   // {row}-substituted A1 under the hood
         {"header": "Status", "type": "dropdown", "options": [{"value":"Scaling","color":"good"},{"value":"Watch","color":"warn"},{"value":"Kill","color":"bad"}]},
         {"header": "Trend", "type": "sparkline", "formula": "=SPARKLINE(History!B{row}:M{row},{\"charttype\",\"line\";\"color\",\"#6366F1\"})"}],
       "rows": [["..."]],
       "totals": {"label": "Total", "aggregates": {"Spend": "SUM", "Revenue": "SUM", "ROAS": "FORMULA:=IFERROR(.../...)"}},
       "conditionalFormats": [{"columns": ["ROAS"], "preset": "goodBad", "midpoint": 1.0}]}
    ]
  }]
}
```

Feature coverage (all native): tables (addTable w/ typed columns incl. DROPDOWN/RATINGS chips),
banding fallback when `native:false`, conditional format presets (goodBad, heatmap, dataBar→gradient,
textFlags) + raw rules, native charts (BasicChart column/bar/line/area/combo/stepped, Pie, Scorecard,
Treemap, Waterfall, Histogram, Bubble) with themed series colors, pivot tables (updateCells pivotTable),
slicers, filter views, basic filter, named ranges, protected ranges, merges, notes, checkboxes,
dropdown chips (validation ONE_OF_LIST + showCustomUi), sparkline columns, frozen panes,
row/col sizing (explicit + autoResize), hideGridlines, spreadsheetTheme (primary font + 9 theme colors),
number-format library (currency, currencyCompact, percent, ratio "0.00x", integer, delta "▲/▼ with color",
date, dateTime, accounting, millions "$#,##0,,\"M\"").

Formula engine: `{row}` token substitution per data row; `sumOverColumn`, cross-tab references;
totals via SUBTOTAL(109,...) so filters behave; optional ARRAYFORMULA header-row injection.

Edit doctrine (append-rows/apply): after any write → extend table range or banding + copy row format
from last body row (copyPaste PASTE_FORMAT) + re-fill formula columns + re-apply validation +
autoResize changed columns. Restyle = infer column types from values → apply full type formats +
header style + banding + widths.

## Slides v2 — pptxgenjs design-system overhaul (conversion-safe)
- themes: named palettes (midnight, boardroom, clean, forest, ember) each: bg, surface, text, muted,
  accent, accent2, good, bad, warn, chartSeries[6]; fonts from Google-safe list; spacing grid (0.6" margins,
  8pt rhythm); footer (deck title • date • page N).
- layout upgrades: title (oversized display type + accent geometry), agenda, section (giant number),
  kpi (cards w/ delta arrows + soft shadow), content, two-column, comparison, timeline, quote,
  card-grid, table (typed alignment, zebra 4% tint, padded rows), dark-table, chart (pptxgenjs native
  charts, themed, minimal gridlines), image (framed w/ caption bar), team, closing.
- notes: speaker notes per slide preserved through conversion.
- charts convert to static visuals in Google Slides (documented); editable charts = phase-2 native
  createSheetsChart path.
- QA: soffice→PDF→PNG, vision audit loop.

## Docs v2 — docx-js theme upgrade
Google-safe fonts, title page block, refined heading scale w/ accent rules, callout boxes (single-cell
table + left accent), KPI grid, zebra tables w/ cell padding + right-aligned numerics, footer w/ page
numbers, header brand line, TOC element.

## QA harness (scratchpad + shipped helpers)
1. `fixtures/` — 3 hard specs per artifact type (dense dashboard, mixed blocks, edge cases: long labels, 0/negative/huge numbers, empty rows, 20 columns).
2. Render: office files via `soffice --convert-to pdf` + `pdftoppm -r 110 -png`.
3. Native sheets path: `--dry-run` JSON + discovery-schema validation (offline); `sheets qa` live PNGs post-auth.
4. Codex gpt-5.6 fleet: visual auditor (PNG, `-i`), code reviewer, API-schema auditor. Iterate to zero material findings; each round logged in `qa/rounds/`.

## Sync topology
- Live: `~/.hermes/skills/google-workspace/` (gateway loads this).
- Copies: `~/.claude/skills/google-workspace/`, `~/.codex/skills/google-workspace/` (SKILL.md tuned per runtime, scripts shared via the same repo layout).
- Mirror: github.com/holdenjrussell/google-suite-on-crack (brand-generic; examples + docs).
- RULE (goes in SKILL.md): any edit to the skill → immediately mirror to repo + copies; commit message documents visual changes with QA evidence.
