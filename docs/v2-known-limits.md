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
6. **Slides chart frame** — LibreOffice renders a hairline chart frame that
   pptxgenjs cannot fully suppress; verify in Google Slides after conversion
   (post-auth `slides export --format png`).
7. **Offline validator** — schema + light contract checks only; it cannot
   catch every semantic rule (e.g. table/banding overlap). The codex payload
   audit loop covers that gap until live-QA (`sheets qa`) is available.
8. **Live E2E pending re-auth** — everything above validated offline
   (discovery-schema + adversarial audits). First post-auth action: build the
   fixture live, run `gog sheets qa` + `slides export`, and do one vision pass.
