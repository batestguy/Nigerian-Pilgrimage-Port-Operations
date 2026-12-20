# Start here — Nigerian Port Operations Sentinel

## Version 17 handover · 20 December 2026

Begin the video with the [macro walkthrough and captions](DEMO.md). The owner confirmed that enabling content restored button access.

Use [START.md](START.md) for current operating instructions. The owner approved the three report designs. The public export now uses the pinned Version 17 workbook with a fresh validation and matching approval. Sample remains synthetic. The installed copies are [Public](Public/Reports/Public-Operator-17.xlsm) and [Sample](Sample/Reports/Sample-Operator-17.xlsm). Use PackagePilot.ps1 to produce a fresh ZIP. Run RebindPilot.ps1 only in a new extraction, then CheckRelease.ps1 and Test-Pilot.ps1. The earlier handover below is historical. The demo video comes before the human trial. No public approval has been issued.

### Evidence and next session

- Keep the [tested ZIP](Apapa-Pilot-17-20261220T045947Z-bca20a57.zip) with its [checksum](Apapa-Pilot-17-20261220T045947Z-bca20a57.sha256) and [test log](Apapa-Pilot-17-20261220T045947Z-bca20a57.log). It contains 93 files plus the inventory. The archive predates the macro troubleshooting notes. Keep this tested build intact. Use the current [operator guide](START.md) alongside it.
- A fresh extraction passed all nine checks in 2 minutes 35 seconds. The handoff preflight rechecked the inventory, both sets of controls and all three marked test pages. An isolated public replay matched Version 17 and rejected validation from the older layout. The synthetic exercise covered approval, export and recovery. No actual public decision was tested or issued.
- The owner encountered a macro warning during the walkthrough. All six actions were present. File → Info → Enable Content restored access for this trusted workbook. The click-through was informal. No timed trial has started.
- Record the captioned opening first, then tour the eight public sheets and use Sample for the decision and export demonstration. Leave the 30-minute first-time trial until after the video. Keep the unresolved public vessel link excluded and the queue unavailable.
- The palette comparisons and earlier report iterations are design history. Use the Version 17 operators for demonstration. Raw portal HTML, machine-local activity and review records are excluded from distribution.

## Historical handover · 19 December 2026

Stages 1 through 7 cover one Apapa capture and separate synthetic examples. No operational report or public vessel visit is approved.

## Reading order

1. [Repository guidelines](AGENTS.md) preserve contributor conventions. Their project description reflects the original proposal.
2. [Original pilgrimage brief](VBAPilgrimage.txt) preserves all ten questions, five agency views and original eight stages. Keep it unchanged.
3. [Master plan](MASTER_PLAN.md) records the revised scope, worksheet design, indicator definitions and treatment of every original question.
4. [Research register](RESEARCH.md) records public sources, observed fields and limits.
5. [Implementation guide](IMPLEMENTATION.md) specifies the proposed data tables, eight stages, acceptance tests and operator workflow.

## Decisions to carry forward

The owner chose Nigerian Ports Authority operations as the core, with pilgrimage only as an evidence-backed maritime case study. Use Excel, Power Query and VBA throughout. Use public records only, with clearly separated synthetic data for gaps. Avoid requiring internal port records, cloud deployment or additional runtime software.

The working title, Apapa pilot, daily cutoff, freshness rule and forecasting test window are proposed design defaults. They are not official NPA policies. The earlier multi-agency training pipeline is historical context.

## Progress and next session

Open the [public register](Public/Archive/Public-Apapa-20261219T074931Z/Register.xlsx) or the [synthetic register](Sample/Archive/Sample-Apapa-Synthetic01/Register.xlsx) read-only. Keep the archives unchanged. See [Stage 2 instructions](STAGE2.md) for the audit trail and repeatable checks.

- Stage 1 imported the four lists. The dated evidence below describes that snapshot.
- Stage 2 preserved the inputs and rebuilt the observations from archived copies. Replaying both captures left the registers unchanged. All 161 public references reconciled. The two synthetic visits have distinct IDs. The one public candidate remains unresolved.
- Stage 3 passed the [December workbook checks](README.md). The 161 public rows reconcile to 33 listed rows after exclusions. Two synthetic visits have a median turnaround of 27 hours. Public visit measures are withheld. Run ./CheckMeasures.ps1 on the saved workbooks.
- Before adding another public capture, verify source exports, event definitions, time conventions and per-session metadata. The current builder is restricted to the December pilot.

- Stage 4 passed the fixed 56-day window, rolling comparison and isolated scenario checks. Public predictions remain withheld. See README.md for limitations.

- Stage 5 adds a local review workflow for fixed workbook versions. See README.md for scope, decisions and recovery. Synthetic tests use temporary copies only.

## Visual review before Stage 8

The owner selected Modern Digital and retained the Home layout and Apapa photographs. Start with [Public Modern 16](Public/Reports/Public-Modern-16.xlsm) and [design notes](DESIGN.md). Each of the seven remaining tabs has its own photo pair. The chart percentages use all 33 listed rows. Keep this edition separate from the pinned approved export template until release validation.

All eight tabs now have a design preview. The owner liked Performance in version 12. Version 16 brings together Cargo Analysis, Performance, Exceptions and [Reports](Public/Reports/Modern-Reports-16.pdf). Review the three report pages with the owner next. The snapshot remains a draft. No operational decision has been recorded by this design work.

Run ./CheckModern.ps1 -Version '16' in the original Excel build environment. The first report design moved the source count and split titles across printed pages. Version 16 preserves Reports D13 (161) and F13 (33), resets the breaks before rows 25 and 49 and checks the heading and sources on each PDF page. Daily percentages use all listed rows. Monthly cargo is limited to expected imports from the single morning capture. Filters elsewhere must leave these figures unchanged.

Version 16 passed CheckModern. Check, CheckReview, CheckDashboard and CheckOperator also passed, including synthetic approval, export and recovery. The timed Stage 8 operator trial remains pending. Rebuild with a fresh version when editing. Keep the original export template and pilot files unchanged.

## Stage 8 handoff

Start with the [Stage 7 operator instructions](README.md#stage-7-operator-controls). Both Excel operator copies passed mode and summary macro checks. All six queries replayed for both modes. The disposable sample test verified approval, export and preservation under failure. The complete interactive button sequence and the timed new-operator trial remain for Stage 8. Keep the fixed December pilot separate from any new capture.

## Stage 7 baseline

Open the [Stage 6 operator desk](README.md#stage-6-operator-desk). Both eight-sheet workbooks passed the filter, totals, empty selection and source reference checks. Both three-page draft PDFs were inspected. Review decisions, refresh and export remain separate from the macro-free workbook. The report text is fixed to the December pilot.

The Stage 7 controls use separate macro-enabled copies. Keep the Stage 6 dashboards unchanged for validation and export.

## Stage 6 baseline

The 19 December handoff checks passed for both queue workbooks and the temporary review tests. Run `./Forecast.ps1 -Check` and `./CheckReview.ps1` from the project root with Excel closed. Keep December.xlsx and Queue-v1.xlsx in each mode unchanged. Stage 5 verifies their exact contents. Build the reporting interface in separate files.

Start with Home and Executive Summary, then connect Vessel Schedule, Berth Monitor, Cargo Analysis, Performance, Exceptions and Reports. Follow the [worksheet plan](MASTER_PLAN.md) and [Stage 6 acceptance checks](IMPLEMENTATION.md#stage-6--build-reports-and-operator-workflow).

- Reconcile the public view to 161 source rows and 33 listed rows. Keep the 46 vacancies separate. Only 19 December has a capture. Missing days, queue estimates and public visit durations remain unavailable.
- Keep the synthetic examples separate and label every sample sheet and printed page. Use the two test visits and their 27-hour median to verify the monthly report.
- Test keyboard navigation, filters, source tracing and daily, weekly and monthly print layouts. Check the run identifier, decision and exclusions before export. An old capture cannot support a current briefing. No public release is authorized.

**Suggested restart prompt**

> Read README.md, PROJECT_CONTEXT.md and the Stage 8 implementation rules. Run ./CheckReview.ps1, ./CheckDashboard.ps1 and ./CheckOperator.ps1 before continuing. Preserve the archives, original brief and repository guidelines. Keep public observations separate from synthetic tests.

## 19 December 2026 • Stage 1 pilot

This entry supersedes the documentation-only status above. Open [Public](Public/Apapa.xlsx) or [Synthetic sample](Sample/Apapa.xlsx) in desktop Excel. Use Data → Refresh All, then filter Disposition and Review. Treat FAILED or a refresh error as a stop, even if old rows remain visible. No report is approved.

Captured [NPA Shipping Position](https://shippos.nigerianports.gov.ng/) at 07:49:31 UTC (08:49:31 WAT). Public/Archive/apapa-20261219T074931Z.html is the source. Apapa, ApapaA, Apapa2 and Apapa3 identify the tables in order below. SourceRow counts from 1 after the header. The extraction trims surrounding spaces and normalizes header case and spacing. See the archive for original HTML. No export or rendered browser comparison was made.

| Apapa list | HTML rows | Accepted | Quarantined | Duplicate |
|---|---:|---:|---:|---:|
| Expected | 11 | 3 | 8 | 0 |
| Awaiting | 4 | 1 | 3 | 0 |
| Berthed | 64 | 53 | 10 | 1 |
| Departed | 82 | 23 | 59 | 0 |

These are row checks only. Berthed includes 46 VACANT rows. Exact repeats within a list take precedence over time flags. Event zones remain unknown. FirstTime and SecondTime follow ETA alone, ETA and arrival, berth and ETD, or ETD and departure respectively. Short dates assume day/month/20yy. Review ambiguous clocks before use. No time intervals inferred.

### Reproduce

Use Windows, PowerShell 7 and desktop Excel with Power Query. From a clean copy with the archived HTML and scripts but no generated inputs or workbooks, run ./Prepare.ps1 then ./Build.ps1 then ./Check.ps1. On this existing copy run only ./Check.ps1. Close workbooks first. The first two scripts refuse existing outputs. PowerShell prepares the fixed test files and automates Excel. Refresh itself uses embedded Power Query with absolute paths. Rebuild in a clean copy if moved.

Excel checks passed for both saved totals and an unsaved sample refresh with a missing heading and missing file alongside two confirmed empty lists. Normal synthetic inputs contain one accepted row, one duplicate, one time exception and three header-only lists.

At the end of Stage 1, the remaining tasks were to verify portal exports and timestamp conventions. This pilot binds counts and metadata to one snapshot. Do not replace files in place. Add per-session source verification before recurring use. Stage 2 adds an archive and candidate review. VBA controls and dashboard remain pending.
