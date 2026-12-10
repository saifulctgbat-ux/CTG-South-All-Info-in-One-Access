# HANDOFF — read this first if you are continuing this project (new account / new session)

## 1. Goal
Upload a new Excel (`data/*.xlsx`) to GitHub → GitHub Action rebuilds the data embedded in `index.html` → dashboard updates.
No manual HTML or script editing.

## 2. Status (as of 2026-12-09): DONE and verified for the Dec'26 Excel (round 2 added: Nov/Dec Super Over + AWAP label)
Updated sheets handled this round: TSA Wise Target Vs Achievement, Price List 2026 (Nov'26), Distribution Overview,
ByPartner Target Vs Achievement, KPI(Partner,TSA,TMC).

| Step | What was done | Files changed |
|---|---|---|
| 1 Review | Read all uploaded files; ran the old script against the new Excel (`--check`) and inspected every changed sheet header | – |
| 2 TSA fix | Month detection was `"Total Target"` only → Nov'26 header is `"AWAP Target For Nov'26"` and would have been dropped. Now matches `<anything> Target For <Month>'YY`. Months with no STT (actual) value in any row are skipped (Dec'26 has targets only) | `scripts/build_dashboard.py` |
| 3 ByPartner fix | (a) Dec'26 has TWO Memo blocks (B&H, then LS) with identical header text → second overwrote first; now appended → brands `[B&H, LS]`. (b) `_super` was "last Super Over group wins" → would have put Dec'26 "P Volume" data into the Sep'26 Super Over block (wrong data); now stored per month and only `SUPER_OVER_MONTH` is read. (c) Till-date `07th Dec'26` normalised to `7th Dec'26` | `scripts/build_dashboard.py` |
| 4 Rebuild + verify | `index.html` rebuilt from the new Excel; see §6 | `index.html`, `data/CTG_South.xlsx` |
| 4b Round 2 | **Super Over Nov'26 / Dec'26 now shown.** New block `BP_SO_EXTRA` (generic per-month Super Over table: columns+types+rows by outlet code; Excel errors like #N/A → blank). By Partner table: extra columns "Super Over — …" when that month is selected. Month Wise Summary: "Super Over Result" Winner / Failure partner counts. **AWAP label**: new block `TVA_TARGET_LABELS` (month → "AWAP Target" when the header isn't "Total Target"); HTML helper `tgtLbl()` used in TSA directory, Territories, TSA tracker, Overview KPI | `scripts/build_dashboard.py`, `index.html` |
| 5 Docs / tests | This file, README, `scripts/smoke_test.py` | `HANDOFF.md`, `README.md`, `scripts/smoke_test.py` |

**What changed in the dashboard data (old HTML → new HTML):**
- TSA Target-vs-Achievement and TSA Location (`TSA_TVA_DATA`, `DATA`): only Nov'26 values changed (22 TSAs + total); months Feb–Oct untouched. Months shown: Feb'26 … Nov'26.
- By Partner: Nov'26 Memo achievement/%/status updated (3,494 outlets); **Dec'26 added** (Volume Total, Memo B&H + LS, "Till 7th Dec'26"). Default month = Dec'26.
- KPI: Dec'26 rows added for Partner / TSA / TMC / CM / MS (CM Sup) KPI. Older rows unchanged.
- Price List: 36 brands (was 38): ESSE Mango and ESEE Prime removed; renamed Camel Family→Camel, LD→LD Fresh, Maxim Family→Maxim, Supreme Signature→Supreme, Akij Metro & Metro→AKIJ Metro & Metro FF. Prices follow the sheet.
- Distribution Overview: BAT outlet count 30,149 → 30,150.

## 3. Architecture & file structure
```
repo/
├─ index.html                      ← the dashboard (template AND output; ~24 MB)
├─ data/CTG_South.xlsx             ← the ONLY input you replace (keep exactly one .xlsx; any file name)
├─ scripts/build_dashboard.py      ← Excel → rewrites the `const NAME = …;` data blocks inside index.html
├─ scripts/smoke_test.py           ← optional browser test (Playwright; CDN libs stubbed)
├─ .github/workflows/update-dashboard.yml  ← runs the script on push of data/*.xlsx, commits index.html
├─ .gitignore, README.md, HANDOFF.md
```
**How the script works.** For each `const NAME = …;` it rebuilds the value and replaces only that statement (JSON blocks via
`json.JSONDecoder.raw_decode`; `DIST_DATA`, `BA_SHEET_DATA`, `PW_DATA` are regenerated JS literals). CSS/JS/layout untouched.
Sheets are found by name *prefix* (`rows_of`), months/columns are discovered from header text. Idempotent (2nd run = "unchanged").
Safety: refuses to write if a block comes out nearly empty (`sanity`).

## 4. Sheet → block map
| Excel sheet (prefix match) | HTML const | notes |
|---|---|---|
| TSA Wise By  Channel Outlet + TSA Wise Target Vs Achievement | `DATA` | joined on TSA Location; 1 dp; status = ach>=100; last item = CTG South total row (`location:0`) |
| TSA Wise Target Vs Achievement | `TVA_TARGET_LABELS` | month → "AWAP Target" when the header prefix is not "Total" |
| TSA Wise Target Vs Achievement | `TSA_TVA_DATA` | 2 dp, ach in %, status text copied from sheet. Header rule: `<Total/AWAP/…> Target For <Month>'YY` + next 3 columns (STT, Ach %, Status). Month with no STT anywhere is skipped |
| Distribution Overview | `DIST_DATA` | BAT/AKTC/JTI/PMI |
| TSA Wise Partner Winner Status | `PW_DATA` | only "Winner Number" columns |
| CTG South Base 2026 | `BA_SHEET_DATA` | sections Area / DH / Territory / Distribution Point, 2 dp |
| Price List 2026 (any suffix, e.g. "(Nov'26)") | `PL_ROWS` | |
| YLP Point Jan-June'26 | `YLP_RAW` | T/L/R = first-seen lookup lists, D = rows by index (fixed Jan–Jun sheet) |
| KPI(Partner,TSA,TMC) | `KPI_RECORDS_SOURCE` | sheet type "CM Sup KPI" is called "MS KPI" in HTML (`TYPE_RENAME`); empty cells → "—" |
| ByPartner Target Vs Achievement | `BP_SO_EXTRA`, `BP_RECORDS_SOURCE`, `BP_MEMO_BY_MONTH`, `BP_MONTH_BRAND_CONFIG`, `BP_MEMO_SPLIT_AUG`, `BP_SUPER_OVER`, `BP_VOL_BRAND_CONFIG`, `BP_VOL_BY_MONTH`, `BP_TILL_DATES` | month keys here are 3-letter: Jan'26…Dec'26 |

ByPartner details:
- Volume with no `Total` sub-header (Oct'26 B&H/LS; Nov'26 "AWAP Volume") → written to `BP_VOL_BRAND_CONFIG` + `BP_VOL_BY_MONTH`.
- Memo blocks that repeat for one month (Dec'26: B&H then LS) are merged in column order → `BP_MONTH_BRAND_CONFIG["Dec'26"] = [B&H, LS]`.
- `BP_TILL_DATES` read from headers containing `Till 7th Dec'26`; only months whose headers carry "Till …" get a date suffix (Nov'26 is closed → none).
- Super Over: `bp_groups()` stores every "Super Over …" group per month (`_super_by_month`). Only `SUPER_OVER_MONTH` (= `const BP_SUPER_OVER_MONTH` in index.html, read automatically, currently Sep'26) feeds `BP_SUPER_OVER`.
- Memo columns in records: first brand (Jan–Jul, Oct+), B&H+LS sum (Aug), blank (Sep) — copied from the original HTML behaviour.

## 5. Remaining notes / decisions
1. **Super Over**: Sep'26 keeps its original layout (`BP_SUPER_OVER`, Ach% filter). Every other month with a "Super Over (...)" header group (Nov'26 Placement/Repeat Memo/LS OG, Dec'26 P Volume) is generated automatically into `BP_SO_EXTRA` — column types: `%`→pct, "winner"→status (coloured, counted in the summary), "status"→text, else number. The Aug'26 "Super Over Payout" block is intentionally skipped (existing Aug behaviour unchanged). The Ach% min/max filter still applies to Sep'26 only.
2. **TSA Dec'26 is hidden on purpose**: Excel has Dec targets but no STT yet. Showing it would put a 0% month into every trend/MoM chart and make it the default month. It appears automatically once any TSA has a Dec STT value > 0.
3. **"AWAP Target"**: shown exactly as the Excel header says (label follows the header text; no meaning assumed). If the header goes back to "Total Target" the label reverts automatically.
4. Static texts that are intentionally month-specific: the Super Over filter placeholders "(Tk.8 Low, Sep'26)", `BP_SUPER_OVER_MONTH`, the Aug'26 "(Super Over)" label, `BP_MEMO_SPLIT_AUG`, `YLP_MONTHS`, and the section title "Price List 2026".
5. **GitHub push/permissions** (repo name never given): user must push the folder and enable Actions write permission (README). The workflow could not be run on GitHub from here; its steps were simulated in a local git repo (checkout → build → commit step) with identical output.

## 6. Verification done (2026-12-09)
- Round 2: Super Over winner/failure counts match Excel (Nov'26 2296/1201; Dec'26 41/3453, 3 #N/A blank); Nov/Dec tables, summary and AWAP labels checked in the browser; no JS errors.
- `build_dashboard.py` runs without error; 2nd run → "already up to date".
- Raw-cell check against the Excel: TSA Aug–Nov × 22 TSAs (88 values) 0 mismatches; ByPartner Dec volume + memo (B&H, LS) on 400 random outlets 0 mismatches; Nov memo achievement 0 mismatches; Price List 36/36 rows; Dist and KPI Dec rows compared.
- Old vs new blocks diffed: only Nov'26 (TSA, Memo) changed among existing months; Dec'26 added; no other regressions.
- No leftover month-specific hardcoded values outside data blocks (only comments).
- Inline JS passes `node --check`; `scripts/smoke_test.py` opens all 13 modules with no JS errors; month dropdowns: By Partner/KPI up to Dec'26, TSA/Territory/Partner Winner up to Nov'26.

## 7. Troubleshooting
| Symptom | Cause / fix |
|---|---|
| `[ERROR] keep exactly ONE .xlsx in data/` | Delete the old workbook; leave one file |
| `sheet starting with '…' not found` | A sheet was renamed beyond its prefix (see §4 left column). Rename it back or edit the prefix in `build_dashboard.py` |
| Numbers empty / 0 in a month | Excel was not saved by Excel → formulas have no cached values. Open in Excel, Save, re-upload |
| A new month is missing in TSA | Header must contain `Target For <Month>'YY` and some TSA needs an STT value > 0 |
| A new month is missing in By Partner | Check the 2-row header parse (`bp_groups`): month name with `'YY` must be in the header; each metric must contain Target/Achievement/%/Winner |
| "refuses to write" / sanity error | A block came out nearly empty — a sheet layout changed; run `--check` locally and inspect |
| Action green but dashboard unchanged | Host/Pages cache; check the commit "Auto-update dashboard data from Excel" exists; Settings → Actions → Workflow permissions = Read and write |
| Action did not start | Only `data/*.xlsx` or `scripts/build_dashboard.py` pushes trigger it; or run it from Actions → "Run workflow" |

## 8. Quick commands
```
pip install openpyxl
python scripts/build_dashboard.py --check      # dry run
python scripts/build_dashboard.py              # build in place
python scripts/build_dashboard.py --xlsx X --html Y --out Z
pip install playwright && playwright install chromium && python scripts/smoke_test.py
```

## 9. If you are a new Claude session
Upload this folder (or the repo) and say: "Read HANDOFF.md and continue". Remaining work = §5 only.
Workflow for each new Excel: `--check` → read which blocks change → verify those sheets' headers against §4 → fix the script
only where a header pattern is new → rebuild → diff old/new blocks → smoke test → update §2 and §6 here.

## Dist. View — "BATB PDA" table (Dec'26)
- Source: Excel sheet `Distribution Overview`, the table under the BAT block (header `Region | Area | House | Territory | Point | DSS | Sq Km | Per Sq Km`).
- Script: `build_pda()` -> `const DIST_PDA` in index.html (auto-updated by the GitHub Action like the other blocks).
- HTML: panel `#distPdaPanel` / `renderDistPda()`; shown for "All Companies" and "BAT" only. "Per Sq Km" is displayed rounded to a whole number.

## ByPartner "Number Of Partner" (Dec'26 fix)
- A partner with a target but `#N/A` status (3 outlets in Dec'26) is now counted in "Number Of Partner"; Winner % denominators are unchanged.
