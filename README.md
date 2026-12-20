# Nigerian Port Operations Sentinel

## Version 17 handover

Start with [the operator guide](START.md), [project handoff](PROJECT_CONTEXT.md) and [current reports](Public/Reports/Modern-Reports-17.pdf). The integrated public export requires a fresh review. Sample retains the synthetic layout. The owner confirmed that enabling content restored access to the macros. Record the [captioned demo](DEMO.md) before the final [operator trial](STAGE8.md).

## Historical implementation notes through Version 16

An Excel pilot for reviewing a Nigerian Ports Authority shipping snapshot from Apapa. The project covers import through Stage 7 operator controls. The original pilgrimage proposal is retained as project history.

## Stage 7B â€¢ Modern Digital public dashboard

Open the [public workbook](Public/Reports/Public-Modern-16.xlsm) or read the [daily, weekly and monthly reports](Public/Reports/Modern-Reports-16.pdf). In Excel, the links above each report jump to Daily, Weekly, Monthly or Home.

**Sheet previews**  [Home](Public/Reports/Modern-Home-16.pdf) · [Executive Summary](Public/Reports/Modern-Executive-16.pdf) · [Vessel Schedule](Public/Reports/Modern-Schedule-16.pdf) · [Berth Monitor](Public/Reports/Modern-Berth-16.pdf) · [Cargo Analysis](Public/Reports/Modern-Cargo-16.pdf) · [Performance](Public/Reports/Modern-Performance-16.pdf) · [Exceptions](Public/Reports/Modern-Exceptions-16.pdf)

The Home chart shows counts and percentages of the 33 listed rows. It stays on the full snapshot when another sheet is filtered. Select the photo credits link beneath the Home photographs for sources and licences.

The [design notes](DESIGN.md) cover calculations, image use and reproduction. This is the visual review edition. The approved export process still uses the original fixed reporting files.

## Stage 7 operator controls

Start with the [synthetic operator workbook](Sample/Reports/Sample-Operator-v1.xlsm). The [public operator workbook](Public/Reports/Public-Operator-v1.xlsm) is a separate historical snapshot. Both open with saved results. Follow local macro policy. Keep macros disabled unless the workbook and accompanying scripts are authorized. No global security change is needed.

1. Check the mode and date on Home. Use the buttons or Alt + F8. **Refresh and validate** runs all six measurement queries in a separate Excel instance against the saved register. It checks all fields against the December workbook. It does not download new observations. A successful replay creates a new validation record and requires a new decision.
2. Inspect the summary, source references and exceptions. **Preview draft** shows the full Reports sheet. **Submit for review** returns an identifier. Copy it before pressing Enter in the console. **Decision history** lists past submissions and decisions. An empty history means there is no saved decision.
3. The reviewer uses **Record decision** with that identifier and a reason. **Export approved PDF** accepts only the approved identifier for the current validation. It renders the fixed Stage 6 dashboard, ignoring changes made to the open copy. Check the decision, mode and identifier on all three pages. Files stay local in Operations under the selected mode. Keep review notes with the decision record.
4. On error, read the console and Operations activity log. Check input versions, permissions and any other running operation. Leave Reviews and previous PDFs untouched. Ignore Staging files. After a failed refresh correct the cause and refresh again. Only one operator action can hold the project lock. A public capture older than 24 hours cannot be released.

**Setup and tests.** Use Windows desktop Excel, PowerShell 7 and a local NTFS workspace. The supplied controls are built for the current project folder and PowerShell installation. For a move or runtime upgrade, use a clean copy without the two operator workbooks and run `./BuildOperator.ps1` in an authorized VBA build environment. The builder imports the eight VBA modules and inserts the two local path constants. The query sources are Apapa.pq and Measures.pq. Keep the original Stage 6 files. The pinned version checks deliberately reject replacements.

If Excel cannot start the console, run `./Operator.ps1 Sample Refresh` in PowerShell 7 and use the review commands below. For export use `./Operator.ps1 Sample Export -Run $draft.Run`. Run `./CheckOperator.ps1` with pdftotext available to exercise synthetic approval, export, concurrent access, interrupted export, simulated denial, shortened timeout and a failing query in a temporary folder. The five-minute check bounds polling and rejects late results. It cannot interrupt a synchronous Excel call that has stopped responding. In that case check the isolated Excel session before retrying. Never end an unrelated Excel session.

## Stage 6 operator desk

| December 2026 | Eight-sheet workbook | Three-page preview |
|---|---|---|
| Apapa public snapshot | [Open dashboard](Public/Reports/Public-Apapa-2026-12-Public-Apapa-20261219T074931Z-Draft-20261219T154552225Z.xlsx) | [Read draft](Public/Reports/Public-Apapa-2026-12-Public-Apapa-20261219T074931Z-Draft-20261219T154552225Z.pdf) |
| Synthetic exercises | [Open sample](Sample/Reports/Sample-Apapa-2026-12-Sample-Apapa-Synthetic01-Draft-20261219T154524834Z.xlsx) | [Read sample](Sample/Reports/Sample-Apapa-2026-12-Sample-Apapa-Synthetic01-Draft-20261219T154524834Z.pdf) |

Use Home links or Ctrl + Page Down and Ctrl + Page Up. In Executive Summary select A7 and press Alt + Down Arrow to filter by list. The visible totals and sentence update together. Each table filters independently. Reports always shows the full fixed snapshot. In Vessel Schedule use Ctrl + F or the column filters. Match the list and row to the incoming CSV, counting the first data row as 1. For example, Expected row 9 is AFRICAN LILY, the listed 5,000 tonnes of bulk wheat. Row 4 is held.

Use Exceptions for working notes. The official review workflow below is separate. Neither opening a workbook nor producing a preview grants approval. The dated pages are historical drafts and carry no release decision.

With Windows desktop Excel and PowerShell 7, run `./Dashboard.ps1` from the project root to validate the fixed files and create new dated copies. Use `-Mode Sample` or `-Mode Public` for one mode. This rebuilds from saved data without fetching the portal. A missing file, failed build marker or changed input stops validation. Retain the last verified pair until the new workbook and PDF pass. Only Reports is exported. The text and figures in ReportPages.ps1 are specific to these validated files.

Run `./CheckDashboard.ps1` with Poppler's pdftotext available to test the latest pair for each mode. It applies filters without saving and checks source references, counts, empty results and PDF page labels. Inspect each printed page after layout changes.

## Stage 5 review

Use PowerShell 7 on Windows with a local NTFS folder. Run `./CheckReview.ps1` to test decisions in a disposable copy and inspect the public draft. No real decision is made by the checks. The review commands below use Sample only.

1. Run `./Review.ps1 Sample Inspect` and check the warnings, original workbook and exclusions. For Public, review only the listed rows and separated quantities in the December pilot. Never count a held link, infer a visit or report a queue. Check possible overdue estimates against the source. Publication age is unknown and waiting limits remain disabled.
2. After a successful Stage 7 refresh run `$draft = ./Operator.ps1 Sample Submit` and inspect `$draft`. Every submission receives a new identifier. Use `./Operator.ps1 Sample History` to recover it or inspect decisions.
3. The reviewer runs `./Operator.ps1 Sample Decide -Run $draft.Run -Decision Rejected -Reason 'Explain the issue here'` with the actual reason. Alternatives are `Approved` and `'Approved with note'`. The Windows account and UTC time are recorded automatically. A rejected run stays closed. Submit again after correction.
4. Under Reviews, each mode has a private folder for the current Windows account. Each run has a pending record and at most one Final folder. An approval stores the decision and both workbook copies together. Open copies offline without refreshing. Rejection leaves prior packages untouched. This local pilot relies on a trusted operator and provides no independent identity service or tamper-proof storage.

Only the exact saved inputs and reports checked for this pilot qualify. A rebuilt workbook, changed input or revised rule needs a newly validated version and fresh submission. Public submissions and approvals stop after 24 hours from capture. A failed or interrupted December build leaves `Refresh.failed`. Investigate before moving the marker and incomplete output aside and rebuilding in a clean copy. Manual Excel refreshes outside the builder are not monitored. This workflow does not publish anything.

## Open the December 2026 workbooks

- [Public snapshot](Public/Reports/December.xlsx) uses one [NPA shipping position](https://shippos.nigerianports.gov.ng/) capture from 19 December at 08:49:31 WAT, before the proposed 17:00 cutoff.
- [Synthetic examples](Sample/Reports/December.xlsx) demonstrate two verified test visits on an artificial clock. Keep these examples separate from public results.

Use Summary for the pivot table, Counts for exclusions, Latest for source references, Daily for coverage, CargoTotals for listed quantities and Visits and Periods for durations. The saved results can be inspected offline. The embedded queries reference the build machine's local paths. Rebuild locally before refreshing elsewhere.

## Stage 3 reconciliation

| Source list | Rows | Listed after checks | Vacant | Held | Duplicate | Link review |
|---|---:|---:|---:|---:|---:|---:|
| Expected | 11 | 3 | 0 | 8 | 0 | 0 |
| Awaiting | 4 | 1 | 0 | 3 | 0 | 0 |
| Berthed | 64 | 6 | 46 | 10 | 1 | 1 |
| Departed | 82 | 23 | 0 | 59 | 0 | 0 |
| Total | 161 | 33 | 46 | 80 | 1 | 1 |

These are source rows. The total cannot establish a unique ship count or queue size. The ambiguous pair affects two rows. One already falls under Held, so only the other adds to Link review. The other 30 December dates lack a capture in this pilot. Public visit intervals and throughput remain unavailable.

The three eligible expected imports list 20,000, 31,340 and 5,000 metric tonnes, totaling 56,340. Cargo stays separate by list, direction, commodity and unit. Never add listed quantities across vessel statuses or treat them as handled cargo.

The synthetic visits lasted 26 and 28 hours. Each contributed once to its departure week, beginning Monday 30 November and Monday 7 December respectively. The December median is 27 hours. Missing berth and unberthing times leave the related durations blank.

## Run the checks

Use desktop Excel with Power Query and PowerShell 7 on Windows. Close the files first. From the project root run `./CheckMeasures.ps1` to check both saved workbooks against the manual results above. To rebuild, use a working copy with the two December workbooks moved aside, run `./Calculate.ps1`, then rerun the checks. Existing reports are skipped. The builder reads the included Stage 2 registers and checks their file hashes. It supports this single capture only.

See the [handoff](PROJECT_CONTEXT.md), [archive instructions](STAGE2.md), [measurement rules](MASTER_PLAN.md) and [implementation guide](IMPLEMENTATION.md). Rebuilding the earlier public archive requires the original portal HTML, excluded from Git because it contains session fields. Stage 3 can be rebuilt without that page.

## Stage 4 drafts

The [public queue workbook](Public/Reports/Queue-v1.xlsx) withholds the 20 December prediction. The single morning capture supplies no verified 17:00 WAT queue count. The protected sheet intentionally leaves all 56 counts blank. This fixed pilot records the December workbook hash for traceability and does not import listed rows as vessels.

The [synthetic workbook](Sample/Reports/Queue-v1.xlsx) uses invented counts rising from 10 to 65 over 25 October through 19 December 2026. For each day from 6 through 19 December, compare the prior count, prior seven-day mean and exponential smoothing initialized at the first count with factor 0.3. Row 60 averages absolute errors in vessels. The prior day wins with 1 vessel of error against 4 for the mean and approximately 2.33 for smoothing. Its next estimate is 65 synthetic vessels. Ties favor the prior day, then the mean. The fixed window requires all 56 dates and whole nonnegative counts.

On Scenario, edit a copy of the synthetic schedule in A4:D53. Add a Visit or Closure with a berth and start and end hours on the same clock. Clear means no known overlap. Unknown intervals cannot establish availability. Original times remain in G:H. No public schedule is inferred.

With Excel closed, run `./Forecast.ps1` in PowerShell 7 to build missing drafts alongside the December files, then `./Forecast.ps1 -Check` to test saved outputs and unsaved changes. Keep each version with its December source. Existing drafts are skipped. There is no approved version to restore yet.
