# Apapa pilot review and timed trial

20 December 2026 · Owner approved the design of all three Version 17 reports in chat. Operational review and publication remain pending.

## [Version 17 printed reports](Public/Reports/Modern-Reports-17.pdf)

The [revised workbook](Public/Reports/Public-Modern-17.xlsm) marks Sunday as “Not yet due” and gives the December snapshot date and full-month denominator. The Daily Brief rendered identically at 800 pixels. Both revised pages were visually checked. `./CheckModern.ps1 -Version 17` passed. The public export now uses the pinned Version 17 template.

## [Version 16 review](Public/Reports/Modern-Reports-16.pdf)

The saved previews and PDF text show three complete headings, draft notices and source appendices. No visible clipping. The checks below reconcile printed figures only. Original port records were not independently reverified.

| Page | Finding | Recommendation before release |
|---|---|---|
| Daily | 3 expected + 1 awaiting + 6 berthed + 23 departed = 33 listed rows. Adding 128 exclusions gives 161 source rows. | Keep the row labels. A vessel can appear twice. The 08:49 WAT snapshot cannot establish the 17:00 queue. |
| Weekly | One capture covers 14.3% of the full week. Neither week supports a queue comparison. | Mark Sunday 20 December as after the 19 December snapshot. “No capture” can suggest a missed collection. |
| Monthly | 31,340 + 20,000 + 5,000 = 56,340 metric tonnes of expected imports in the snapshot. | Label 3.2% as coverage of the full calendar month as of 19 December. Retain the warning about monthly throughput. |

## Rehearsal

### Run the automated checks

Use Windows PowerShell 7 (`pwsh`), desktop Excel with Power Query, and Poppler's `pdftotext` on the search path. Use the configured project location and existing authorized workbooks. Close the pilot workbooks before running. Keep local macro policy unchanged.

From the project folder run `pwsh -NoProfile -File .\Test-Pilot.ps1`. This runs nine checks, including the Sample workbook controls, archived inputs, calculations, forecasts, review rules, fixed dashboards, Version 17 and an isolated sample workflow. The script records elapsed time and the Excel build in a new log under `Operations/Sample/Diagnostics`. A failed check produces a nonzero exit code. Look for the timestamped PASS or FAIL summary for each check. The intake test deliberately produces missing-header and missing-file messages.

The automated run calls Excel validation macros and runs the refresh engine on temporary copies. It does not click through the interactive prompts, start a human trial, replace the operator's validation record or authorize release.

### Sample source lookup

The two visits in [Visits.csv](Sample/Visits.csv) are separate calls by the same synthetic ship. TEST-A runs from 1 December at 06:00 to 2 December at 08:00 (26 hours). TEST-B runs from 10 December at 07:00 to 11 December at 11:00 (28 hours). The median is 27 hours. Match both IDs on the sample register's Calls sheet and compare the monthly result with Periods D6 in the [sample measurements](Sample/Reports/December.xlsx).

### Automated result on 20 December 2026

All nine checks passed in 2 minutes 40 seconds on Excel 16.0 build 19127 and PowerShell 7.7.1. The extracted package subsequently passed all nine checks in 2 minutes 35 seconds. All 161 public references reconciled. One possible vessel link remains held for source checks.

On disposable copies of Sample-Apapa-Synthetic01, the operator test verified all three exported pages, lock contention, interrupted export, access denial, timeout and query failure. Restoring the query allowed refresh to succeed. The previous approval could no longer authorize a new export. The saved PDF and archived measurement workbook retained their original hashes. This recovery test uses the synthetic template. CheckRelease.ps1 separately verifies the Version 17 public layout with a test banner on all three pages.

## First-time operator trial

Preflight on 20 December confirmed the sample workbook and archived register are present. The last logged sample refresh was on 19 December and does not count toward this attempt. No trial clock has started.

After the demo video, arrange a sample reviewer. Follow the [installation and operator instructions](START.md). Stay in Sample mode. Start timing when the operator opens Sample/Reports/Sample-Operator-17.xlsm. Include review time and stop after source lookup.

| Task | Expected evidence | Actual result and elapsed time |
|---|---|---|
| Refresh and validate | Six queries complete against the archived sample. Record the validation reference. | Pending |
| Preview and submit | Inspect exceptions and copy the submission identifier. | Pending |
| Record decision and check history | Reviewer records a reason for the sample decision. Stop export if approval is withheld. | Pending |
| Export approved PDF | Match Sample, identifier and decision on all three pages. | Pending |
| Trace a figure | Follow a report reference to the [sample register](Sample/Archive/Sample-Apapa-Synthetic01/Register.xlsx). Show the underlying row and explain its contribution. | Pending |

### Trial record

Save a dated copy per attempt. Pass only if all five tasks succeed within 30 minutes.

- Operator, reviewer, date and Excel version —
- Input versions and run ID —
- Start, finish and elapsed time —
- Validation reference, submission ID and PDF location —
- Figure, source sheet and row —
- Failures, assistance, corrections and retest evidence —
- Reviewer decision, reason and date —

Before handover, check recovery on an isolated copy of the approved sample package. Compare its run ID and counts with the archived replay. Preserve originals. Sample approval does not authorize public release.
