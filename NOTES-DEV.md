# S&S Portfolio Manager — notes de développement

Google Apps Script web app over the Airbus "S&S Topics" Google Sheet. The user writes in French or English: answer in the language of their last message.

## Rules (also in RULES.md). Read this file at the start of each session.
- Never open a pull request. After every commit, push at once to the working branch.
- Only `apps-script/Code.gs`, `Index.html` and `Styles.html` ship: the user pastes them by hand into the Airbus Apps Script. Never add a file under `apps-script/`. Tests, preview, docs may change.
- The repo is public and the Airbus data is "Airbus Amber": never commit real Airbus data. Fixtures keep the real structure with fictional values.
- When a task is finished, update `TODO.md` (French, statuses "Terminé" / "Non fait") and the README section concerned.

## Don't read unless asked
- `code project portfolio.txt` (290 KB, old code dump) and `cahier-des-charges-topics.txt` (old spec). Both are history.
- Whole big files: Code.gs ~4.4k lines, Index.html ~5.5k, test/run.mjs ~1.5k. Use `grep -n` then `sed -n 'a,bp'`.

## Map
- **Code.gs** modules (`grep -n "^const .* = (() =>"`): CacheHelper (chunked JSON cache), SysModule (`_SYS_*` sheets), AuthModule (roles ADMIN/EDITOR/VIEWER, 3Digit scope, demo), CategoryAccess (per-category VIEW/EDIT), SchemaModule (header rows → schema; `detectFinancialMeta_` gives `finYear`/`finMetric`), SnapshotModule (frozen milestones), FastSheetReader (Sheets API v4 reads; rows UNFORMATTED_VALUE), ProjectModule (create/update rows, ES-XXXX ids), BudgetModule and FootprintModule (both built by `makeLineTabModule_`: line-tab read/write; `{row, remove:true}` deletes an added line), FaqModule (FAQ tab: `apiGetFaq`, `apiFaqAction` ASK/ANSWER/DELETE). Public `api*` functions sit after the modules; config is `APP_CONFIG` at the top.
- **Index.html** sections (`grep -n "^    // [0-9]"`): 1 topbar/demo, 2 milestone tabs, 3 filters + main table (amounts, Edit table grid), 4 topic overlay, 4b line tabs (`LINE_TABS`: BUDGET fold-out and inline edits; BUDGET and Footprint sections of the topic view), 5 admin, 5b FAQ, 6 utilities. Global state: `STATE`. Server calls: `callServer('apiX', arg)`; each call shows a line in the bottom-right activity panel (`ACTIVITY_LABELS`, `activityStart`). Never add another loading/saving indicator elsewhere on the page.
- **Cache version**: `CACHE_VERSION` at the top of Code.gs is part of every cache name. Bump it (and add the old `PROP_SCHEMA_<old>_` name to `PREVIOUS_PROP_SCHEMA_KEYS`) whenever a change alters how columns or rows are read, or the user's paste keeps serving the old layout.
- **Styles.html** sections: `grep -n "^  /\* [0-9]"`.
- **test/gas-runtime.mjs**: stand-ins for Apps Script services + workbook builders (`buildAirbusWorkbook`, fixtures in `test/fixtures/*.csv`). **test/run.mjs**: `check(name, fn)` list; run with `npm test`. Compare vm objects with `plain()` before `deepEqual`.

## Sheet model
- Main tab: rows 1–4 are headers (row 2 category, row 3 sub-category/year, row 4 titles), data from row 5. Columns are found by title role (`ID`, `NAME`, `OWNER_3D`, `TOPIC_TYPE`, `FORUM`, …), never by position. The per-year money columns (`2026 OPEX` … `2032 Commitments`) sit under the category `ACTUALS / COMMITMENTS` (was `BUDGET`).
- BUDGET tab: same 4 header rows; `Topic ID S&S` links a line to a topic; the `Type` column (NRC OPEX, NRC CAPEX…) is the line type: one locked line per Type on creation, server refuses leaving a Type without a line.
- Footprint tab (exact name `Footprint`): same 4 header rows (row 2 "FOOTPRINT"), titles `Topic ID S&S, Region, Country, Entity, Site, Deployment date`; Region/Country/Entity/Site are dropdowns. No Type column; a topic's first line stays. It replaces the main tab's Region/Country/Entity/Site columns, which the user deletes by hand later.
- Live table: year columns = sum of the topic's BUDGET lines per year, filtered by the k€ View (`BUDGET_ALL` or `BUDGET_TYPE:<type>`); Actuals/Commitments = main-tab columns of the current year. Frozen tabs keep main-tab year columns.
- The page is drawn at `zoom: 0.9` (`--page-zoom`). Box sizes from `getBoundingClientRect` are zoomed, `scrollTop` is not: use `layoutRect(el)` when mixing them, and divide any vh/vw by `var(--page-zoom)`.

## Checking work
- `npm test` (~58 checks, a few seconds).
- `node preview/check.mjs [--path=/classic] [--edit] [--fold=ES-0001] [--open=ES-0001] [--metric=…] [--eval="expr"] [--shot=f.png] [--delay=ms]`: starts its own preview server, prints a one-line summary and page errors. Prefer it to ad-hoc Playwright scripts; take screenshots only when the look matters (scale 1 unless the user will see it).
- `npm start` serves the preview on port 8767; it reads apps-script/ at start, so restart it after edits.
