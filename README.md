# Nigerian Port Operations Sentinel

An Excel pilot for reviewing a Nigerian Ports Authority shipping snapshot from Apapa. The project covers import through Stage 5 review. Results are drafts. The original pilgrimage proposal is retained as project history.

## Stage 5 review

Use PowerShell 7 on Windows with a local NTFS folder. Run `./CheckReview.ps1` to test decisions in a disposable copy and inspect the public draft. No real decision is made by the checks. The review commands below use Sample only.

1. Run `./Review.ps1 Sample Inspect` and check the warnings, original workbook and exclusions. For Public, review only the listed rows and separated quantities in the December pilot. Never count a held link, infer a visit or report a queue. Check possible overdue estimates against the source. Publication age is unknown and waiting limits remain disabled.
2. Run `$draft = ./Review.ps1 Sample Submit` and inspect `$draft`. Every submission receives a new identifier. Use `./Review.ps1 Sample History` to recover it or inspect decisions.
3. The reviewer runs `./Review.ps1 Sample Decide -Run $draft.Run -Decision Rejected -Reason 'Explain the issue here'` with the actual reason. Alternatives are `Approved` and `'Approved with note'`. The Windows account and UTC time are recorded automatically. A rejected run stays closed. Submit again after correction.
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
