# Stage 7B • Public dashboard design review

Use Modern Digital throughout the public workbook. Deep purple #23144C anchors the headers. Cyan #00D4FF highlights totals. Expected uses #2563EB, Awaiting #FF9500, Berthed #F72585 and Departed #6C3BFF. The December snapshot supports comparisons between lists. It cannot establish a trend, a queue size or a unique ship count. Use direct labels and keep exclusions visible. Every chart needs a supporting table, a plain-language summary and a source reference.

## Worksheet plan

The [public design workbook](Public/Reports/Public-Modern-16.xlsm) keeps the selected Home layout and uses a distinct pair of embedded photographs for each of the eight tabs. Reports repeats its pair across the three printed pages. The images illustrate maritime work. Only the two photographs on Home represent Apapa. No operational figure comes from a photograph.

The Home chart takes the four listed counts from Executive Summary C8:C11. The linked labels in hidden Home cells N1:N4 divide each count by Home E7 and round to one decimal place. Local filters do not change the denominator. The 161 original rows include 46 vacant labels, 80 held rows, one duplicate and one unresolved link outside this denominator.

| Source list | Listed rows | Share of 33 |
|---|---:|---:|
| Expected | 3 | 9.1% |
| Awaiting | 1 | 3.0% |
| Berthed | 6 | 18.2% |
| Departed | 23 | 69.7% |

The [Executive Summary](Public/Reports/Modern-Executive-16.pdf) follows its own list filter. Its four figures show source rows, listed rows, excluded rows and the share listed. The left bars divide by all visible source rows (161 initially). The right bars divide by excluded rows (128 initially). Held rows therefore account for 49.7% of the source and 62.5% of exclusions. The table divides each list's listed count by its own source count. A dash marks an undefined percentage.

[Vessel Schedule](Public/Reports/Modern-Schedule-16.pdf) shows the four lists as shares of visible rows. The separate listed count overlaps these categories. Bold vessel names and coloured treatment cells help readers locate individual records.

[Berth Monitor](Public/Reports/Modern-Berth-16.pdf) highlights locations. Its 68 rows include 7 listed, 46 vacant labels, 13 quarantined, one duplicate and one unresolved link. These percentages describe records. Locations can repeat, so the figures cannot establish live occupancy or queue size. Both previews show the first twelve records. The workbook retains all source rows, raw clocks and references.

[Cargo Analysis](Public/Reports/Modern-Cargo-16.pdf) separates 56,340 metric tonnes of expected imports from 13,199.297 tonnes awaiting. Each share uses the visible listed tonnes in its own import list. Container counts never contribute to tonnes. Blank amounts stay blank.

[Performance](Public/Reports/Modern-Performance-16.pdf) measures coverage. One of 31 December dates has a morning snapshot. None of the 56 required daily queue observations is verified. Missing observations cannot establish zero waiting, berth availability or a forecast.

[Exceptions](Public/Reports/Modern-Exceptions-16.pdf) groups visible rows by treatment. The 82 records include 80 quarantined rows, one duplicate and one unresolved link. Evidence can overlap. Each source link matches the reference in Vessel Schedule. Clear schedule filters if the target is hidden. Draft notes do not record a formal decision.

[Reports](Public/Reports/Modern-Reports-16.pdf) contains three landscape pages. Daily compares four source lists against 33 listed rows. Weekly highlights the 19 December snapshot separately from the unavailable 17:00 counts. Monthly compares gypsum, AGO and bulk wheat against 56,340 listed tonnes. The monthly title identifies the reporting period. The cargo figures describe 19 December only. Reports stay fixed when readers filter other sheets. Each page includes draft status, source references, image credits and navigation.

Use Windows desktop Excel and PowerShell 7 in the authorized build environment. Start from the included Public-Home-03.xlsm. Run `./ModernDigital.ps1 -Version '17'` for a new copy and `./CheckModern.ps1 -Version '17'` to verify it with pdftotext installed. On another installation rebuild the operator and Home base first as their macro paths are local. Approved exports still use the pinned original. The table below records the visual direction for each sheet, including future charts where data allows.

| Sheet | Purpose | Visual evidence | Photo subjects |
|---|---|---|---|
| Home | Choose a task and check the date | Source rows, listed rows, vacancies and listed rows by list | Cargo ship and quayside |
| Executive Summary | Reconcile all four lists | Breakdown of exclusions and December coverage | Harbour and terminal |
| Vessel Schedule | Find ships and check the source | Filtered rows by list | Arriving and departing ships |
| Berth Monitor | Inspect reported activity by location | Berth labels with vacancies separate | Quay and mooring |
| Cargo Analysis | Compare quantities within one unit and direction | Listed quantities by commodity | Containers and bulk cargo |
| Performance | Assess visit duration and forecasts | Show unavailable states until evidence exists. Use synthetic results only in Sample. | Tug and port operations |
| Exceptions | Investigate records needing attention | Counts by review reason | Inspection and safety |
| Reports | Read daily, weekly and monthly findings | Small print-tested summaries with source notes | Port panorama and operations |

## Photo register

The [first three photo pairs after Home](Photos/Executive.csv) and [remaining four pairs](Photos/Cargo.csv) record authors, titles, descriptions, source pages and licence terms. On Home, rows 30–43 link to these sources in left-to-right order. Images may be downscaled and cropped for display. Each adapted photograph retains its stated licence. Keep these credits with redistributed copies and include this register with standalone previews.

Both photos show Apapa, Lagos. They illustrate the location and predate the December 2026 data. Originals are in Photos. Excel sizes and crops the display. The cropped ship view remains under CC BY-SA 4.0.

- [Apapa port.lagos.jpg](https://commons.wikimedia.org/wiki/File:Apapa_port.lagos.jpg) by Quadrex24, [CC BY-SA 4.0](https://creativecommons.org/licenses/by-sa/4.0/).
- [Port Apapa Lagos Nigeria.jpg](https://commons.wikimedia.org/wiki/File:Port_Apapa_Lagos_Nigeria.jpg) by scenar308 (Bernd S), [CC BY 2.0](https://creativecommons.org/licenses/by/2.0/).

Before adopting a layout, review it at laptop width, test navigation, verify all figures against the unfiltered Executive Summary and check photo credits. Preserve the pinned Stage 6 files and the original Stage 7 controls. Rebuild and retest after layout approval, before the Stage 8 operator trial.
