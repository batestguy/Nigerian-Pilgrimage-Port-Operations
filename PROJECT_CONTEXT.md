# Start here — Nigerian Port Operations Sentinel

**Handover date • 19 December 2026**

Stages 1 through 3 have working Excel pilots for one Apapa capture. The next build is Stage 4. No operational report or public vessel visit is approved.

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

- Stage 4 is next. With only one capture, keep public predictions unavailable. Test the 56-day rule and rolling comparison on clearly marked synthetic history before considering any public forecast.

**Suggested restart prompt**

> Read README.md, PROJECT_CONTEXT.md and the Stage 4 implementation rules. Run CheckMeasures.ps1 and start with the 56-day coverage check. Preserve the archives, original brief and repository guidelines. Keep public observations separate from synthetic tests.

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
