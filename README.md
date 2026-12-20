# Nigerian Port Operations Sentinel

**An Excel workbook for turning Apapa shipping lists into a morning briefing.** Find a vessel, check a berth, compare incoming cargo and trace a disputed record before a report goes to management.

[![Watch the 5-minute Apapa walkthrough, from opening Excel to reviewing a sample PDF](docs/screenshots/demo.png)](https://raw.githubusercontent.com/batestguy/Nigerian-Pilgrimage-Port-Operations/main/DemoVideo/Apapa-Walkthrough.mp4)

**[▶ Watch the demo](https://raw.githubusercontent.com/batestguy/Nigerian-Pilgrimage-Port-Operations/main/DemoVideo/Apapa-Walkthrough.mp4)** · [Download MP4](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/DemoVideo/Apapa-Walkthrough.mp4) · [English captions](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/DemoVideo/Apapa-Walkthrough.srt) · [Chapters and credits](DemoVideo/Guide.md)

Created by [batestguy](https://github.com/batestguy) · Version 17 · Excel VBA, Power Query and PowerShell

## Downloads

**[Download the complete working package (ZIP)](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Apapa-Pilot-17-20261220T045947Z-bca20a57.zip)** to use the operator buttons. The package contains the original templates, data and scripts. Setup creates the two local operator workbooks. For a quick look, open the PDF or an individual workbook. Standalone Excel downloads show saved results but the controls depend on the installed folder.

| I want to… | Download |
|---|---|
| Explore the Apapa snapshot | [Public Excel dashboard (.xlsm)](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Public/Reports/Public-Operator-17.xlsm) |
| Practise review and export with invented data | [Sample Excel dashboard (.xlsm)](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Sample/Reports/Sample-Operator-17.xlsm) |
| Read the daily, weekly and monthly briefs without Excel | [Three-page report (.pdf)](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Public/Reports/Modern-Reports-17.pdf) |
| Inspect the approved visual design | [Version 17 public template (.xlsm)](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Public/Reports/Public-Modern-17.xlsm) |
| Check the package and test results | [SHA-256 checksum](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Apapa-Pilot-17-20261220T045947Z-bca20a57.sha256) · [Test log](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Apapa-Pilot-17-20261220T045947Z-bca20a57.log) |
| Work with the code | [Full repository ZIP](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/archive/refs/heads/main.zip) · [VBA modules](VBA/) · [Power Query intake](Apapa.pq) · [Calculations](Measures.pq) |

[Excel VBA in action](#excel-vba-in-action) · [Setup guide](START.md) · [Workbook tour](#workbook-tour) · [Data files](#data-files) · [Validation](#validation-and-recovery)

## Excel VBA in action

**VBA in the [walkthrough](DemoVideo/Guide.md#chapters)** · 00:43 Preview draft · 04:00 Refresh and validate · 04:27 Export approved PDF

[Browse all eight VBA modules](VBA/) · [Download the macro-enabled workbook](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Public/Reports/Public-Operator-17.xlsm) · [Get the working package](#downloads)

### What happens when an operator clicks Refresh?

[RunOperation](VBA/modRefresh.bas#L8-L43) blocks a second click while an action is running and saves Excel’s settings so it can restore them even after an error. Before handing the request to PowerShell, it calls [ValidateSummary](VBA/modValidation.bas#L4-L11) to check the vessel count, the first record’s source label and the total on the Reports sheet.

[![VBA checks whether Excel is busy, validates the workbook and accepts only five operator actions.](docs/screenshots/vba-refresh.png)](VBA/modRefresh.bas#L12-L26)

### How does a draft become an approved PDF?

[PreviewDraft](VBA/modReports.bas#L4-L14) opens print preview in Excel and reports any error. The [review macros](VBA/modReview.bas) ask for confirmation before submission and let a reviewer record a decision. **Export approved PDF** sends the request through the same checks as Refresh. The PowerShell workflow requires a matching approval for the current validation before it creates the PDF.

[![VBA opens the Reports print preview, handles preview errors and routes export through RunOperation.](docs/screenshots/vba-reports.png)](VBA/modReports.bas#L4-L14)

To try the buttons, install the [complete package](#downloads) and follow the [sample review walkthrough](#from-draft-to-approved-pdf). You can read the code on GitHub without installing Excel.

## What the snapshot tells us

The public workbook uses a single capture of the [Nigerian Ports Authority shipping position](https://shippos.nigerianports.gov.ng/) for **Apapa Harbour, Lagos, on 19 December 2026 at 08:49 WAT**. It is an archived draft. The owner approved the design. No public operational report has been approved.

| Source list | Original rows | Retained rows |
|---|---:|---:|
| Expected | 11 | 3 |
| Awaiting | 4 | 1 |
| Berthed | 64 | 6 |
| Departed | 82 | 23 |
| **Total** | **161** | **33** |

A vessel can appear on more than one list. The 33 retained rows cannot establish the number of distinct visits. The morning capture also cannot establish the 17:00 queue, live berth availability or monthly throughput.

## Run the workbook

1. Extract the [working package](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Apapa-Pilot-17-20261220T045947Z-bca20a57.zip) into a short, writable local Windows folder. Keep its structure intact. Use desktop Excel with Power Query and PowerShell 7. Installation needs authorized access to the Excel VBA project. The checks also need Poppler's `pdftotext`.
2. Close the pilot workbooks. In PowerShell 7, open the extracted folder and run the following commands. Run the first command only once per fresh extraction.

```powershell
./RebindPilot.ps1
./CheckRelease.ps1
./Test-Pilot.ps1
```

3. Start with `Sample/Reports/Sample-Operator-17.xlsm`. Confirm **Sample** on Home. For the archived port view, open `Public/Reports/Public-Operator-17.xlsm`.
4. If Excel says a macro is unavailable, check **File → Info**. Select **Enable Content** only if the workbook is trusted and authorized. Return to Home and try **Preview draft**. If policy blocks it, contact your administrator. Leave global security settings unchanged.

To move the pilot, install a fresh extraction in the new location. The buttons use local paths. Earlier instructions for the original build remain in the [technical notes](TECHNICAL_NOTES.md).

## Workbook tour

### 1. Home · Duty officer

Start with the capture time and draft status. Look at the split between expected, awaiting, berthed and departed rows, then select the sheet that answers your question. Filters on other sheets leave this overview unchanged.

![Home showing the archived capture, 161 source rows, 33 listed rows and links to the other worksheets](docs/screenshots/home.png)

### 2. Executive Summary · Port manager

**Why did 128 rows drop out?** The table separates 46 vacant labels, 80 held records, one duplicate and one unresolved vessel link. The 20.5% shown here measures the share retained. It cannot be used to judge port efficiency.

![Executive Summary reconciling the four original lists against retained rows and exclusions](docs/screenshots/summary.png)

### 3. Vessel Schedule · Marine operations officer

Search **Vessel** for **AFRICAN STORK**. The expected list gives ENL Consortium and 21 December at 08:21. Confirm the source time zone with the terminal. For an earlier estimate such as EA JERSEY, check for a revised arrival before reporting a delay.

![Vessel Schedule showing arrival estimates, location, treatment and source references](docs/screenshots/schedule.png)

### 4. Berth Monitor · Berth planner

Filter **Location** to **ABTL-Berth 2**. GENCO WEATHERLY appears twice, and the second entry is a duplicate. Check occupancy with the terminal before allocating a berth. Multiple vacant labels may refer to the same location.

![Berth Monitor filtered to ABTL-Berth 2 showing two GENCO WEATHERLY records and a duplicate flag](docs/screenshots/duplicate.png)

### 5. Cargo Analysis · Logistics manager

Filter **Treatment** to **Listed**. Expected imports total **56,340 metric tonnes**. Gypsum alone accounts for 31,340 tonnes (55.6%), which makes bulk storage and truck capacity worth checking. Plan separately for 20,000 tonnes of automotive gas oil and 5,000 tonnes of wheat. Keep the 13,199.297 tonnes awaiting import separate and never add container counts to tonnes.

![Cargo Analysis with the expected gypsum, gas oil and wheat quantities and a separate awaiting list](docs/screenshots/imports.png)

### 6. Performance · Operations manager

Only one of 31 December dates has a snapshot. None of the 56 required evening queue observations is verified. The workbook withholds the forecast and shows which observations would support turnaround, berth time and conflict analysis.

![Public Performance sheet showing one observed date and unavailable measures](docs/screenshots/performance.png)

**Try the same sheet in Sample.** Two invented visits lasted 26 and 28 hours. Their median is 27 hours. Trace them to [the two source rows](Sample/Visits.csv) and compare the result with cell D6 on Periods in the sample measurements workbook.

![Synthetic Performance example with the two visit durations and 27-hour median](docs/screenshots/sample.png)

### 7. Exceptions · Data reviewer

Filter **Treatment**, inspect the evidence and use **Open source row** to return to the schedule. The 82 exceptions include the held rows, duplicate and unresolved link. Vacant labels are counted separately. Draft notes do not change approval status.

![Exceptions showing reasons for holding records and links to the corresponding schedule rows](docs/screenshots/exceptions.png)

### 8. Reports · Reporting officer

Use **Daily** for the morning meeting, **Weekly** to compare coverage and **Monthly** to discuss the cargo mix. Each page carries source references. Sunday falls after the snapshot, so it is marked “Not yet due.” Only 3.2% of the full month has a capture.

![Daily brief with navigation to the weekly and monthly pages, draft status and shipping list breakdown](docs/screenshots/reports.png)

[Download all three report pages](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Public/Reports/Modern-Reports-17.pdf) · [Sample report example](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Sample/Reports/Sample-Apapa-2026-12-Sample-Apapa-Synthetic01-Draft-20261219T154524834Z.pdf)

## From draft to approved PDF

Use **Sample** to practise. Sample uses a separate synthetic layout.

1. **Refresh and validate** replays six queries against the saved register. It does not fetch new shipping lists. Each successful refresh needs a new review.
2. **Preview draft**, inspect Exceptions, then **Submit for review**. Save the submission identifier before closing the console.
3. The reviewer uses **Record decision** with the identifier and a reason. Check **Decision history** before proceeding.
4. **Export approved PDF** requires a matching approval for the current validation. Check the mode, decision and identifier on all three pages. Find the PDF under `Operations` in the selected mode.

Public exports use the pinned Version 17 template. Public captures older than 24 hours are blocked. This pilot is fixed to the December capture. A new observation requires a separately validated intake.

## Data files

| Workbook or source | Public snapshot | Synthetic example |
|---|---|---|
| Shipping list intake | [Apapa.xlsx](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Public/Apapa.xlsx) | [Apapa.xlsx](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Sample/Apapa.xlsx) |
| Archived source register | [Register.xlsx](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Public/Archive/Public-Apapa-20261219T074931Z/Register.xlsx) | [Register.xlsx](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Sample/Archive/Sample-Apapa-Synthetic01/Register.xlsx) |
| Counts, visits, periods and cargo | [December.xlsx](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Public/Reports/December.xlsx) | [December.xlsx](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Sample/Reports/December.xlsx) |
| Queue and scenario calculations | [Queue-v1.xlsx](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Public/Reports/Queue-v1.xlsx) | [Queue-v1.xlsx](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Sample/Reports/Queue-v1.xlsx) |
| Input records | [Four shipping lists](Public/Incoming/Apapa/) | [Four test lists](Sample/Incoming/Apapa/) · [Visits.csv](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Sample/Visits.csv) |

[Capture manifest](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Capture.csv) · [Source register and limitations](RESEARCH.md) · [Archive and lineage](STAGE2.md)

<details>
<summary>Download individual sheet previews as PDFs</summary>

[Home](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Public/Reports/Modern-Home-17.pdf) · [Executive Summary](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Public/Reports/Modern-Executive-17.pdf) · [Vessel Schedule](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Public/Reports/Modern-Schedule-17.pdf) · [Berth Monitor](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Public/Reports/Modern-Berth-17.pdf) · [Cargo Analysis](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Public/Reports/Modern-Cargo-17.pdf) · [Performance](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Public/Reports/Modern-Performance-17.pdf) · [Exceptions](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Public/Reports/Modern-Exceptions-17.pdf) · [Reports](https://github.com/batestguy/Nigerian-Pilgrimage-Port-Operations/raw/refs/heads/main/Public/Reports/Modern-Reports-17.pdf)

</details>

## Validation and recovery

The Version 17 package passed all nine automated checks in **2 minutes 35 seconds** on a fresh extraction. The [release check](CheckRelease.ps1) verifies the inventory, operator controls and three marked test pages. The [test runner](Test-Pilot.ps1) checks intake, archives, measurements, forecasts, review rules, dashboards and sample recovery. Missing headers and files are deliberate failure tests.

If a refresh fails, keep the previous PDF and review records. Check the activity log, fix the input or access problem and refresh again. The earlier approval cannot authorize the new validation. The **30-minute first-time operator trial remains pending**.

[Trial checklist](STAGE8.md) · [Design notes](DESIGN.md) · [Implementation guide](IMPLEMENTATION.md) · [Project handoff](PROJECT_CONTEXT.md) · [Photo and music credits](DemoVideo/Guide.md)
