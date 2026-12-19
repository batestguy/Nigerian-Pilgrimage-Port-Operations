# Eight-stage implementation and acceptance guide

This guide specifies the eight stages and records the Stage 1 through 3 pilots. Use the [master plan](MASTER_PLAN.md) for measures, the [research register](RESEARCH.md) for evidence and [project context](PROJECT_CONTEXT.md#19-december-2026--stage-1-pilot) for the checks and reproduction steps. Defaults below are pilot choices subject to documented review.

## Stage 1 — Acquire and validate

Create separate Public and Sample folders with Incoming, Archive and Reports subfolders. Within Incoming, separate files by port and list. Begin with four Apapa captures from the same collection session. Prefer a public export whose rows match the page. Otherwise use a standard Excel table copied from the public report, retaining the source capture. Record manual entry and check it against the page.

Create Power Query functions for each layout and shared functions for text, dates and quantities. Add the port and list from verified source context before combining. Match by heading and context rather than table position. Preserve identifiers as text, trim whitespace, keep original spelling and record alias mappings. Reject missing required headers. Log extra columns for review.

Parse dates using the documented source format. Keep retrieval timestamps in UTC and display capture times in West Africa Time (UTC+1). Leave event time zone unknown until confirmed. Block elapsed-hour calculations across incompatible clocks. Check dates against the capture, flag suspect values and retain missing values as null.

**Pass when** every input row has a source reference and disposition. Accepted, quarantined and duplicate rows must reconcile to the original row count. A missing table must be distinguishable from a confirmed empty list.

**19 December 2026 pilot.** Separate public and synthetic Apapa workbooks use embedded Power Query. The public workbook reconciled all four lists against one archived HTML snapshot. Excel also verified that the synthetic workbook flags a missing heading and a missing file while recognizing two confirmed empty lists. Portal exports and a rendered-page comparison still need verification. Event time zones remain unknown. The workbooks use fixed snapshot metadata. Stage 2 below covers the fixed capture. Recurring capture verification, VBA controls and reporting remain pending.

## Stage 2 — Archive and match calls

Use these Excel tables as the minimum data dictionary. Store large historical extracts outside the workbook and query only the reporting window as volumes grow.

| Table | One row per | Required content |
|---|---|---|
| Runs | Refresh attempt | Run ID, mode, operator, start/end, workbook version, outcome, previous approved run |
| Sources | Captured list | Source ID, run, port, list, URL, file, capture time, published time if known, row counts |
| Observations | Source row | Source ID and row number, raw fields, normalized values, status, disposition |
| Vessels | Resolved ship | Internal ID, IMO where available, reported names |
| Locations | Port, terminal or berth | Internal ID, parent, type, source label, approved alias |
| Calls | Resolved visit | Call ID, port, vessel, rotation if available, match basis, review state |
| Events | Reported event version | Call ID, event type, location, estimate or actual, timestamp, precision, zone, observation reference |
| Cargo | Reported cargo line | Observation, call if resolved, direction, commodity, raw quantity, numeric amount, unit |
| Issues | Detected exception | Issue ID, run, affected record, rule, severity, evidence, status |
| Decisions | Review action | Issue or run ID, reviewer, time, previous and new status, rationale |
| Settings | Versioned rule | Name, scope, value, unit, effective date, approver |

Archive unchanged input files under a unique run folder. Never overwrite a prior capture. Compare file contents and capture metadata on reimport. Replaying the same capture must not create another observation. Identical lists observed on different days are separate snapshots.

Use an explicit shared visit reference when verified. Otherwise propose matches using port, IMO, chronology and compatible locations. Require review before joining visits without a verified common key. Name alone never resolves a visit. Keep revised estimates alongside earlier versions. Do not infer departure from disappearance.

**Pass when** one ship making two visits produces two calls, a repeated import leaves counts unchanged and a selected measure can be reconstructed from its archived inputs.

**19 December 2026 pilot.** The [archive and matching instructions](STAGE2.md) record the passing replay, repeat-visit and source reconstruction tests. One possible public link is held for review. Only synthetic visits have explicit references.

## Stage 3 — Calculate and reconcile

Build separate Power Query outputs for latest status, completed visits, daily observations and cargo. Aggregate cargo before joining to visit summaries to prevent multiplication of time records. Use Excel PivotTables for summaries. Apply the [measurement rules](MASTER_PLAN.md) consistently.

For the pilot, use the last complete capture by 17:00 WAT each day and display its actual retrieval time. Mark missing days as unavailable. Use Monday–Sunday weeks and calendar months. Keep status snapshots separate from period totals. Record any cutoff change in Settings.

**Pass when** manual calculations match workbook counts and intervals, incomplete cases have visible exclusions and weekly totals count each completed visit only once.

**19 December 2026 pilot.** [December reconciliation and checks](README.md) cover the saved Excel outputs. The fixed capture supports one observed day. Only test visits have verified intervals. Multiple captures per day and recurring selection remain future work.

## Stage 4 — Compare forecasts and scenarios

Pilot one target, next-day Apapa queue count at the daily cutoff. Require 56 consecutive complete daily observations before testing. This minimum is a demonstration rule, not evidence of seasonality. Compare the previous day, a seven-day mean and simple exponential smoothing with a fixed factor of 0.3 initialized at the first observation.

Use the last 14 days for rolling one-day evaluation. For each prediction use only earlier observations. Report mean absolute error in vessels and evaluation dates. Prefer the previous day on ties, then the mean. Use smoothing only if it beats both. Recalculate on the available history after selection. With insufficient history show observed trends only. Archive inputs, errors, method and forecast date. Revert by selecting a previous approved version.

For scenarios, copy a schedule into an isolated table and allow changes to departure times, additional arrivals and temporary berth closures. Highlight overlaps only where berth and interval boundaries are known. Label assumptions and keep original observations unchanged.

**Pass when** future records cannot change earlier test predictions, a constant series selects the baseline and scenario edits cannot alter public data.

## Stage 5 — Review and approve

Treat missing lists, failed queries and unresolved contradictions affecting a published count as blocking. Quarantine ambiguous units or times for affected metrics. Flag overdue estimates for verification. Leave wait thresholds disabled until the reviewer records a locally justified value. For the pilot, flag a capture older than 24 hours and hold current reporting until refreshed. Capture age and source publication age are distinct.

Submit a validated run as Pending review. Allow Approved, Approved with note or Rejected. Require reviewer identity, timestamp and reason. Notes may explain limitations but cannot waive failed validation. Revisions create a new run requiring fresh approval. Keep a history of transitions and a separate copy of each approved package in a restricted folder.

**Pass when** a deliberately corrupted sample blocks release, rejection preserves the previous report and correction requires a new decision.

## Stage 6 — Build reports and operator workflow

Implement the eight sheets in the master plan. Use labelled buttons, keyboard-accessible controls and readable print layouts. Provide explicit messages for missing inputs, empty results, failed refresh and unavailable measures.

- Daily brief — current status, overdue estimates, queue and unresolved issues.
- Weekly comparison — daily queue snapshots, completed visits, coverage and comparison with the prior week.
- Monthly report — duration distributions, cargo by unit, exclusions and forecast accuracy where available.

Include the run ID, mode, port, period, capture time, reviewer decision and source appendix. Place “SAMPLE — FOR DEMONSTRATION ONLY” on every sample sheet and exported page. Export only designated report sheets to a new PDF named by mode, port, period and run ID.

**Pass when** filters, table totals and narrative agree, the PDF has no clipped text and a user can trace a figure without the VBA editor.

## Stage 7 — Automate safely

Use Option Explicit, four-space indentation, descriptive procedure names, explicit workbook references and a shared error handler. Export VBA modules and Power Query definitions as text with each release.

| VBA module | Responsibility |
|---|---|
| modConfig | Validate mode, folders, settings and workbook version |
| modRefresh | Run RefreshAndValidate, prevent concurrent runs and check completion |
| modValidation | Reconcile counts, required fields, dates and units |
| modArchive | Preserve snapshots and locate the previous approved package |
| modMetrics | Update summaries, comparisons and scenarios |
| modReview | Validate review decisions and record transitions |
| modReports | Prepare previews and export approved PDFs |
| modLog | Record failures and restore application settings |

Refresh each required staging table synchronously where supported. Verify completion, run ID and row counts before promoting results. Where asynchronous refresh is unavoidable, stop waiting after five minutes and isolate late results from approved tables. Preserve prior data on error. Restore events, calculation mode and screen updates on every exit. Prevent mixed modes, duplicate clicks and publication during refresh.

Use startup reminders and operator-triggered runs. Follow organizational macro policy. Never require globally enabling macros. With macros disabled, show saved results with their date and a static instruction explaining that refresh requires authorized macros.

**Pass when** a failed query, timeout, denied folder access or interrupted export leaves the last approved package intact and an understandable recovery message.

## Stage 8 — Pilot, handover and recovery

Deliver the workbook, exported source, public-source manifest, synthetic examples, test results, operator instructions and sample reports. Keep each version with its settings and approved data references. Test recovery by opening a copy of the last approved package, comparing counts and run ID, then rebuilding from archived inputs.

Pilot Apapa first. Add each remaining port independently after comparing its four lists with the public page. Publish cross-port summaries only with explicit port coverage. Keep incomplete locations visible.

**Pass when** a new operator completes a sample refresh, review, PDF export and source lookup within 30 minutes. Record elapsed time, Excel version, inputs, expected and actual results, failures, corrections and reviewer decision.

## Minimum demonstration tests

| Synthetic input or action | Expected result |
|---|---|
| 2 FCL, 20 MT and 5 without a unit | Two separate totals and one unresolved quantity |
| 15:28 PM or a date without a time | No invented precise timestamp |
| Same IMO at two ports or on repeat visits | Separate visits, ambiguous links held |
| Arrival 06:00, berth 10:00, departure next day 08:00 | 4 hours to berth, 26 hours in port, alongside time unavailable |
| Missing awaiting table versus verified empty table | Failed capture versus zero waiting |
| Arrival after recorded departure | Interval excluded and issue raised |
| Two overlapping entries for one berth | Conflict flagged, overlapping hours never counted twice |
| One missing daily observation in the required window | Forecast withheld |
| Switch from Sample to Public | Sample outputs cleared from active view and public exports |
| Reviewer rejects a draft or source fails mid-refresh | Prior approved figures preserved with their original date |

## Operator quick reference

1. Open Home. Check mode, location, cutoff and previous successful run.
2. Capture the four lists. Save each in the correct input folder with its source details.
3. Select Refresh and Validate. Compare counts with the original lists.
4. Open Exceptions. Investigate flagged entries against the source. Escalate unresolved data issues to the reviewer and workbook failures to the maintainer.
5. Submit the draft. The reviewer checks exclusions, comparisons and the source appendix before recording a decision.
6. Preview and export the approved report. Reopen the PDF and verify dates, page labels and totals.
7. On failure, retain the last approved package with its original date. Record the error, correct the input or configuration and run again.
