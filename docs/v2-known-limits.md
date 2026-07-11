# v2 Known Limits & Deferred Work (2026-07-10 overhaul)

Deferred findings from the codex adversarial review (see repo docs/qa/ for full
reports). Ranked by likelihood of biting.

1. **Native-table append primitive** — `append-rows` uses insertDimension +
   updateTable range extension. Tables with FOOTERS are untested; the cleaner
   primitive is `appendCells` with `tableId` (footer-aware). Migrate when a
   footer use case appears.
2. **Non-table append on unowned sheets** — insertion point uses tabspec
   metadata when present, else last occupied row of the anchor column. Sheets
   never built by `build-native`/`restyle` with sparse layouts can misplace
   appends; run `restyle` first to take ownership.
3. **`restyle` date inference** — serial-number date columns without a
   date-like header can be retyped as plain numbers. Check the report and pass
   explicit types via `apply` when it matters.
4. **`restyle` scope** — deletes ALL banding on the tab before re-banding
   (not just overlapping ranges), and `--as-table` does not migrate existing
   banded ranges in the same batch.
5. **Transactionality** — multi-chunk batchUpdates (>400 requests) are not
   atomic; a mid-build failure leaves a partial spreadsheet. No auto-cleanup.
6. **Slides chart frame** — LibreOffice and Google Slides render a hairline
   chart frame that pptxgenjs cannot fully suppress. Live Google QA confirmed
   it is cosmetic and does not clip data or labels.
7. **Offline validator** — schema + light contract checks only; it cannot
   catch every semantic rule (e.g. table/banding overlap). The codex payload
   audit loop plus live `sheets qa` covers that semantic gap.
8. **PNG resolution** — `slides export --format png` uses Google Slides'
   official `getThumbnail` endpoint at LARGE size (1600px wide). Use PDF export
   when a higher-resolution render is required.

Live E2E completed on 2026-07-10 after OAuth recovery: native Sheets, Slides,
and Docs were created in Drive, exported through Google, inspected page by
page, and edit paths/formulas were verified. The run fixed offset-table header
corruption, native-table number-format loss, chart/footer overlap, clipped text,
Slides PNG export, and Google-imported chart category labels.
