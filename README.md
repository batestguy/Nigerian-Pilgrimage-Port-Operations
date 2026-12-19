# Nigerian Port Operations Sentinel

An Excel pilot for reviewing a Nigerian Ports Authority shipping snapshot from Apapa. The project covers import, source tracing, visit review and calculations through Stage 3. Results are drafts. The original pilgrimage proposal is retained as project history.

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

## Next stage

Stage 4 requires 56 consecutive complete daily observations before comparing next-day queue forecasts. This one snapshot cannot support a forecast.
