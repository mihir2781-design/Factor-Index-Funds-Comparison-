# PRD — Factor Investment Simulator, Rolling Pro (.xlsm)

## Problem statement
Deliver one hardened macro-enabled Excel workbook (`Factor_Investment_Simulator_Rolling_Pro.xlsm`) that compares Momentum, Value, Benchmark, and a custom blended factor portfolio via rolling-return analytics, with file-based NSE data import, VBA-driven engine, and a minimal dashboard.

## User choices (locked)
- Data import: **file-based** (NSE/NSE-Indices CSV exports).
- Delivery: **seeded** with realistic synthetic history (2009–2025) so it runs out of the box.
- Snapshots: **no** versioning — one clean daily table (overwrite/append).
- SIP: **exact XIRR fully in VBA** (Newton–Raphson + bisection fallback).
- Design: clean minimal professional finance theme (agent default: navy/slate + amber).

## Users
Quant investors, factor-cycle analysts, SIP-vs-Lumpsum advisors, Excel power users.

## Architecture
- Build tooling (Linux, no Excel): `pyOpenVBA` generates a valid `vbaProject.bin` from `/app/vba/*`; `XlsxWriter` assembles the workbook (sheets, seed data, named ranges, dropdowns, formatting, macro-wired buttons) and embeds the VBA project.
- Sheets: Dashboard (Sheet1) / Database_Daily / Config / Calc_Cache (hidden).
- VBA modules: modValidation, modBlendEngine, modRollingReturns, modDataImport, modDashboard, ThisWorkbook (Workbook_Open).

## Implemented (2026-06)
- Full workbook shell with named ranges, SIP/Lumpsum + 3/5/10 dropdowns, allocation total formula.
- File-based NSE import: header auto-detection (Date + TRI/value), multi-format date parsing, merge/sort/forward-fill, non-destructive when no files.
- Engine: monthly-cadence rolling window generator; Lumpsum CAGR; exact SIP XIRR; fixed-split blend (no rebalance).
- Outputs grid: Avg / Worst / Best / P>12% / P>15% / Projected Corpus for Momentum, Value, Benchmark, Blended; window count + timestamp; audit cache.
- Hard validation + explicit `INSUFFICIENT DATA`.
- Sample NSE CSV exports in `/app/sample_nse_exports/`.

## Verification
- pyOpenVBA structural validate() = clean; OOXML wiring confirmed (vbaProject rel/content-type, ThisWorkbook + Sheet1 codenames, button→macro bindings, defined names).
- Engine logic verified via faithful Python port on identical seed data: windows generate (96/84/36), metrics sane, XIRR converges, too-short range → INSUFFICIENT DATA.
- Final macro execution occurs inside Microsoft Excel (cannot run VBA in this Linux container).

## Fixes / Iterations
## Backlog / P1-P2
- 2026-06 (it.1): Fixed Momentum-underperforms bug by re-seeding synthetic data (later superseded by real data).
- 2026-06 (it.2): REAL NSE DATA + CHARTS + WEB REFRESH.
  - Discovered the live niftyindices.com TRI endpoint (POST /BackPage/getTotalReturnIndexString, cookie-primed) and index-name mapping. build/fetch_nse.py pulls full real TRI history for all 3 indices (5266 aligned daily rows, 2005-04-01 -> 2026-06-25) into build/nse_tri_real.csv; build_workbook.load_dataset() seeds Database_Daily from it (synthetic is now only a fallback). Real CAGR: Momentum 18.85% > Value 16.88% > Benchmark 14.11%.
  - Added two Dashboard charts (Equity Curve line rebased to 100; Rolling-Return Distribution column histogram) bound to a hidden Charts_Data sheet; modCharts.BuildChartData fills it on Run Simulation.
  - Added Web Refresh button + modWebRefresh (MSXML2 direct TRI download fallback, JSON scan parser) + Config web section (cfg_WebEnable/Start/End). File import remains primary.
  - Verified by testing agent: 16/16 backend checks, incl. live NSE endpoint reachable and chart/button coexistence.

## Legacy Backlog
- 2026-06 (it.3): Built self-contained OFFLINE HTML web simulator (/app/factor_simulator.html, served copy /app/frontend/public/simulator.html). 602KB single file, no CDN/backend. Embeds official NSE Price + TRI for 6 indices (Nifty 50, Nifty 500, Momentum 30, Momentum 50, Multicap MQ 50, Quality 50), aligned to 5331 trading days 2005-04-01..2026-09-28. Free-text Horizon (any years incl. fractional), TRI/Price toggle, 6-way custom blend, dependency-free canvas charts (equity curve + distribution). Engine verified via Node to match browser and the Python port. GitHub-Pages hostable (rename to index.html). Build: build/build_html.py + build/template.html.
- Optional direct web-download refresh from NSE (fragile) as fallback to file import.
- Rolling-return distribution chart / equity-curve chart on Dashboard.
- Optional daily (vs monthly) rolling cadence toggle.
- Per-index missing-file handling that still runs single-asset columns.

- 2026-06 (it.4): Added 7th index Nifty 500 Value 50 (key `v50`, color #2E86DE blue) with official Price + TRI fetched fresh from niftyindices.com; re-ran build/build_html.py (695KB, 5331 aligned days, range unchanged 2005-04-01..2026-09-28). Appears in picker/weights/table/charts/legend. Reduced Lumpsum rolling-return line width 1.8->1.1px (SIP unchanged, equity curve unchanged) — drawLine() keys off st.mode==="Lumpsum". Verified via screenshot.

- 2026-06 (it.5): Added "Jump to date" box above the Rolling Return chart (date input + Go + Latest buttons). jumpToDate() snaps crosshair to the nearest window end date, updates rollReadout, and syncs the equity chart to the same date; syncJumpInput() sets min/max/value on each run. Added build/refresh_data.py: fetches latest Price+TRI for all 7 indices from niftyindices.com, saves dated + latest.json snapshots under build/data_snapshots/, regenerates factor_simulator.html + frontend/public/simulator.html. Supports `--from-cache` for offline rebuild. Verified via screenshot (jump) and CLI (fetch + cache rebuild).

- 2026-06 (it.6): Added 8th index Nifty 50 Value 20 (key v20, color #16A34A green). Since v20 history starts 2009-01-01, reworked build alignment to a MEDIAN-START rule: master date axis = intersection of indices whose start <= median start (the 7 long indices, 2005-04-01→2026-09), and later indices (v20) are null-filled via price[k].get(d)/tri[k].get(d). Made the JS engine null-safe end-to-end: pushWindow pushes null for windows where a series has no data; summ() filters nulls; custom blend uses only weighted sleeves (activeK) and nulls a window if any weighted sleeve is null; equity curve rebases each series at its own first non-null month; distribution bins() skips nulls; pct/inr/idxfmt render '—' for null/NaN; renderRollReadout/renderEqReadout guard nulls. So v20's rolling line simply begins ~2014 (first 5-yr window post-2009) while the 7 older indices keep full 2005 history. Also changed the Rolling-Return Distribution from 2%-bins to 6 FIXED bands: <0%, 0–8%, 8–12%, 12–15%, 15–20%, >20%. Regenerated index.html + simulator.html + NSE_Index_Data_Price_TRI.xlsx. Verified by testing_agent iteration_4: 8/8 scenarios PASS, 0 console errors.
- 2026-06 (it.6b): Repo cleanup for GitHub — removed legacy .xlsm workbook, vba/, build_workbook.py, old CSV/xlsx data files, sample_nse_exports/, legacy tests; renamed app output to index.html (repo-root, GitHub-Pages ready) + frontend/public/simulator.html (preview); rewrote README.md. /app/build is gitignored (scripts not pushed). NEW build scripts: build/refresh_data.py (fetch+snapshot+rebuild, supports --from-cache) and build/make_excel.py (regenerate the 2-sheet workbook).

- 2026-06 (it.7): (1) Added a NEW "Full-Period Result" table (data-testid=fullperiod-table) showing, for the exact sample start→end: Period CAGR (Lumpsum, point-to-point) or Period XIRR (SIP, money-weighted), Total Invested, Final Value, and Gain multiple — per index + Custom Blend. (2) Made the Equity Curve mode-aware: SIP now plots real ₹ SIP portfolio value (cumulative units×price) PLUS a grey dashed "Amount Invested" ramp; Lumpsum plots the ₹ value of a single lumpsum. ₹ axis via inrShort (₹k/₹L/₹Cr); readouts show ₹ values (+ index level for lumpsum). Engine additions: sipAnchorsFull, fpIndex(), fpBlend(); all null-safe for v20. Fixes from testing it.5: clear fpbody/fpTitle/fpMeta on error+reset; eqIdx now includes firstIdx & lastIdx so the curve spans exact start→end and its final value matches the full-period table; equity ₹ axis baseZero=true (no negative ticks); per-row "(from <date>)" note shown only when a row's data starts later than the sample's first trading day (e.g. v20 from 2009). Verified: testing_agent iteration_5 = 8/8 core checks PASS with numbers recomputed independently (CAGR/XIRR within 0.06pp, ₹ within 0.6%); 4 follow-up fixes verified via screenshot.

- 2026-06 (it.8): FIX preview — the Emergent preview opens root '/', which showed the default React splash ('Building something incredible') because the app is the static /simulator.html. Changed /app/frontend/src/App.js to redirect '/' → `${origin}/simulator.html` via window.location.replace (with a brief 'Opening…' fallback + manual link). Verified testing_agent iteration_6 = 100%, 0 console/page errors; direct /simulator.html still works; GitHub Pages (index.html) unaffected.

- 2026-06 (it.9): Rolling Return Comparison table: renamed "Proj. Corpus (₹)" column to dynamic "Proj. value of ₹1L lumpsum" / "Proj. value of ₹1L/mo SIP" (id projCol) and added an explanatory note (id rollCompNote) clarifying it's a typical-window AVERAGE-rolling-return projection. summ() now uses a FIXED PROJ_AMT=100000 (independent of the Amount input) for this column; the Full-Period Result table still uses the actual Amount input. Verified via screenshot: with Amount=₹5L, projected N50=₹1,89,439 (=1L×1.1363^5) while Full-Period uses ₹5L invested.

- 2026-06 (it.10): Added header "as of" date badge (id asOf) auto-set from the latest data date ("Data through 29 Sept 2026"), verified via screenshot. Built GitHub Actions auto-refresh: .github/workflows/refresh.yml (persisted at /app/build/github_workflow_refresh.yml) runs weekly (Sat 03:00 UTC) + manual dispatch, installs build/requirements.txt, runs refresh_data.py + make_excel.py, commits index.html + xlsx + latest.json back (contents:write). Updated README with auto + manual refresh instructions. Regenerated the standalone repo package at /app/frontend/public/factor-simulator-repo.zip (index.html, xlsx, README, .gitignore, build/ tools, .github/workflows/refresh.yml) for the user to REPLACE their current GitHub repo (build/ must be present for Actions to run; the Emergent /app repo gitignores build/, so the zip is the correct source for Option 3).

- 2026-06 (it.11): Added "Last refreshed <datetime> UTC" stamp to the footer (id lastRefreshed), driven by a new generated_at field set in fetch_all() (refresh_data.py) + build_html.py at fetch time and preserved through --from-cache. Kept auto-refresh WEEKLY. NOTE: niftyindices.com rate-limited this pod's IP during the session, so generated_at on the current build was stamped at cache-finalize time (2026-11-25); the GitHub Actions auto-job sets an accurate fetch time on real runs. Regenerated repo package factor-simulator-repo.zip (now includes the last-refreshed stamp + workflow). refresh_data.py --from-cache verified; preview verified via screenshot.

- 2026-06 (it.12): Fixed GitHub Actions Node 20 deprecation — bumped actions/checkout@v4->v5 and actions/setup-python@v5->v6 (Node 24). Changed refresh schedule from weekly (0 3 * * 6) to every ~15 days (0 3 1,16 * *, the 1st & 16th at 03:00 UTC). Updated .github/workflows/refresh.yml + README. User must re-Save to GitHub (or edit the workflow file on GitHub) to apply.

- 2026-06 (it.13): Investigated user's "discrepancy" — Multicap Mom Quality 50, 2021→latest, 3Y SIP: Avg rolling ~19.84% (Price) vs Full-Period SIP XIRR ~9.37%. CONFIRMED NOT A BUG via independent Python recompute + testing_agent iteration_7 (100%): Price 19.84%/9.37%, TRI 21.13%/10.59%; Total Invested 34.50L = 138×25k; Final Value matches XIRR independently. Cause: returns front-loaded (index ~17.8k→49.2k peak Sep'24, then flat/down to ~40k Sep'26); avg-rolling over-counts strong early overlapping windows while full-period SIP is money-weighted (later installments = bigger share, invested near highs). FIX = clarified notes: rollCompNote now says it can read much higher than Full-Period XIRR when front-loaded; fpMeta explains money-weighting. Cosmetics: rollCompNote now uses small muted 'meta' styling; basis select labels shortened to 'TRI'/'Price' (were clipping). Verified via screenshot.

- 2026-06 (it.14): Added "Median Rolling" column to the Rolling Return Comparison table (summ() now computes median of the non-null rolling-window returns; header + rowHtml updated to 8 cols). For mmq50 Price 2021->Sep26 3Y SIP: Avg 19.84%, Median 15.35%, Worst -1.09%, Best 43.08% — median < avg confirms right-skew from early-boom windows; both are per-window stats, still distinct from the money-weighted Full-Period XIRR 9.37%. Verified via screenshot (median consistent with already-validated rolling distribution from it.7).

- 2026-06 (it.15): MAJOR SIP rework + step-up. (1) SIP now invests on BOTH 1st & 15th (24/yr) CONSISTENTLY across rolling windows, Avg/Median table, Full-Period table and SIP equity curve (rolling windows were 12/yr monthly before; now 24/yr like full-period). Refactored engine: incMonths(#stepMonths,def12)/incAmt(#stepAmount,def0); amtFor(startMs,ms)=amount+floor(monthsBetween/incMonths)*incAmt; anchorIdx=[{ms,ci}] for every 1st&15th; pushWindow SIP takes cflows=[{ci,amt}]; fpIndex/fpBlend/equity all use amtFor. (2) NEW step-up (top-up) SIP: every N months installment rises by step-up amount. Verified testing_agent iteration_8 = 100%: no step-up mmq50 Price 2021->Sep26 3Y = Avg 19.82/Median 15.38/XIRR 9.37/Inv 34.50L; step-up 5000/12mo = Inv 51.00L/XIRR 8.38/Final 63.02L (hand-recomputed by tester), lumpsum unaffected, v20 null-safe, 0 console errors. Cosmetic fixes: moved data-range hint under Sample dates (was on Amount label), shortened step-up labels (no wrap), equity subtitle shows step-up. KNOWN/DEFENSIBLE: step-up level counts from the global first anchor, so a late-starting index (v20, 2009) with a pre-2009 sample start begins at an already-stepped installment; left as calendar-based by design.

## 2026-11-28 — SIP semantics corrected
- SIP = monthly (12/yr) investment. Rolling windows start on every 1st AND every 15th (two separate monthly SIP series → 24 rolling points/yr).
- Full-period table + equity curve: one monthly SIP on the first anchor day (1st or 15th) on/after Sample Start.
- Step-up (every N months, +₹X) unchanged; applies per window and full period.
- Verified: MMQ50 Price 2021-01-01→2026-09-29 3Y: 66 windows, Avg 19.84%, Median 15.35%, FP XIRR 9.49% on ₹17.25L; step-up ₹5k/12mo → ₹25.50L invested, XIRR 8.50%.
- 2026-11-28: SIP dropdown renamed "SIP (monthly · 1st of every month)". Full-period XIRR + equity curve ALWAYS use the 1st of each month (first 1st on/after Sample Start). Rolling windows still start on 1st & 15th.
- 2026-11-28 BUG: live site reverted to 24/yr because build/template.html edits weren't in the GitHub commits; the refresh Action rebuilds index.html from template.html. Fix: `git add build/template.html` after every template edit. Also synced the bot's latest.json (data through 2026-11-27) back into the app.
