# Nigerian Port Operations Sentinel

**Design specification • 17 December 2026 • Proposed workbook**

A port operations officer should be able to open Excel, see which vessels are expected, waiting, alongside or departed, identify records that need attention and issue a dated briefing. A manager should be able to trace any figure back to the public report used.

Start with Lagos–Apapa. Expand to Tin Can, Calabar, Warri, Onne, Rivers and Lekki after the pilot passes the [implementation checks](IMPLEMENTATION.md). Use only public records and separate, conspicuously labelled examples. This is a planning aid. Berth assignments, vessel movements and safety decisions remain with authorized personnel.

## Decisions the workbook supports

| Question | Evidence and output | Action |
|---|---|---|
| Which calls are expected over the next day? | Valid estimated arrival times, terminal and vessel list | Check timing with the terminal |
| Who is still listed after their expected arrival? | Overdue estimates in the latest expected list | Verify status before describing a delay |
| Where are vessels waiting? | Awaiting list by port and reported location | Investigate queue changes |
| Which berths have reported activity? | At-berth list with vessel and estimated departure | Check apparent conflicts |
| What departures were reported? | Departure records grouped by actual departure date | Reconcile completed movements |
| What cargo is listed? | Separate import and export tables by commodity and unit | Review handling demand |
| How long did calls take? | Matched actual events with coverage counts | Investigate long intervals |
| Are conditions changing? | Comparable daily snapshots and historical ranges | Identify changes for review |
| What if departures slip? | Clearly marked scenario with editable assumptions | Compare potential overlaps |
| Can the briefing be issued? | Source status, exclusions, unresolved exceptions and approvals | Release or hold |

## Workbook design

Target Windows desktop Excel for Microsoft 365 with Power Query and VBA in one macro-enabled workbook. Use local folders for inputs, history and reports. No external runtime or subscription service is required beyond Excel. Use one editing operator at a time.

| Worksheet | Contents and controls |
|---|---|
| Home | Mode, source dates, last successful refresh, folder settings, refresh and validation |
| Executive Summary | Selected port, counts by status, trend, coverage and issues requiring action |
| Vessel Schedule | Searchable vessel rows, terminal, event times and source references |
| Berth Monitor | Queue by location, reported berth activity and conflicts |
| Cargo Analysis | Import and export quantities grouped by unit and commodity |
| Performance | Duration distributions, sample sizes, comparisons and scenarios |
| Exceptions | Issue register, source evidence and review form |
| Reports | Daily brief, weekly comparison, monthly summary and PDF preview |

Use supporting tables for configuration, staging, validated data and logs. Keep them accessible for inspection. Link port and date filters across compatible views. Display the selected period, time basis, source age and mode on every output. Pair a chart where meaningful with actionable rows and a short explanation. Use text and symbols alongside colour. Show missing data separately from a confirmed zero.

## Measurement rules

Count distinct resolved visits within a port and snapshot. A ship may visit repeatedly. Never add daily queue snapshots to obtain a count of unique visits. Display unresolved rows separately. Where visit identity is unavailable, label counts as source rows. Use the latest complete capture for current status and one consistent daily cutoff for comparisons.

| Indicator | Definition and limits |
|---|---|
| Expected in 24 hours | Expected calls with an estimate from the cutoff inclusive to 24 hours later exclusive |
| Queue and alongside counts | Calls in each respective list at the cutoff. Flag contradictory statuses before counting |
| Elapsed wait | Cutoff less actual port arrival for a still-waiting call, separate from completed waits |
| Arrival-to-berth interval | Actual berthing less actual port arrival. Includes any transit between those points |
| Time alongside | Actual unberthing less actual berthing. Port departure alone is insufficient |
| Turnaround | Actual port departure less actual port arrival for the same visit |
| Arrival deviation | Actual arrival less the first captured estimate for the same event location. Positive means later |
| Berth occupancy | Union of occupied intervals per berth inside the period divided by available berth-hours across the same berths, times 100. Requires verified availability and actual intervals |
| Cargo | Sum listed quantities by direction and compatible unit. Report handled throughput only from confirmed handling records |

Report durations in hours. Assign completed intervals to the period of their ending event. Show median, valid count and eligible count. Exclude reversed timestamps and missing boundaries. If a source supplies dates only, report dates without inventing midnight times. Use “Insufficient data” for unsupported measures. See [field limitations](RESEARCH.md).

**Illustrative calculation only.** A vessel arrives Monday at 06:00, berths at 10:00 and leaves port Tuesday at 08:00 on the same clock. Arrival to berth is 4 hours and turnaround is 26 hours. Time alongside remains unknown without unberthing evidence.

## Responsibilities and release

The operator captures sources, resolves transcription errors and submits a draft. A designated reviewer checks exceptions, signs off on the specific run and records reasons. Management receives a dated PDF with source references, exclusions and assumptions. The workbook records declared identities and decisions. It cannot independently authenticate reviewers or guarantee an immutable audit trail.

## Relationship to the original project

Keep [VBAPilgrimage.txt](VBAPilgrimage.txt) as the original Pilgrimage Flow Sentinel proposal. Retain its eight-stage structure, source traceability, human review, charts, tables, plain-language explanations and reproducible handover. The current brief prioritizes NPA operations. The other four agency views and cross-agency model are outside the first release.

| Original questions | Treatment |
|---|---|
| 1–3 and 7, quotas, departures and airport staffing | Retain in the original brief for future aviation research |
| 4–6, Jeddah passenger mix and seasonal peaks | Require Saudi port-specific evidence before a separate study |
| 8, Zamzam and luggage | Include only if public records establish a named maritime shipment, route, date and pilgrimage connection |
| 9, bottlenecks | Examine observed Nigerian port queues and intervals only. No ranking across the entire pilgrimage chain |
| 10, Christian pilgrimage | Preserve as a separate research question. Apply the same evidence standard to any maritime case |

For any eligible case, record its citation, port, visit, cargo or passenger unit, purpose evidence and limitations in a separate appendix. Without supporting evidence, state “No verified maritime case identified.” Never infer religion or purpose from names, nationality, shipping dates or generic cargo descriptions.