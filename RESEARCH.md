# Research register and evidence limits

Reviewed 17 December 2026 for the [port operations specification](MASTER_PLAN.md) and updated with the 19 December Stage 1 pilot. The evidence includes a public HTML inspection and one archived Apapa snapshot. Historical coverage and direct Excel retrieval from the portal remain unverified.

## Stages 1–2 • Shipping records

The [Nigerian Ports Authority shipping directory](https://nigerianports.gov.ng/daily-shipping-position/) points to the [Daily Shipping Position portal](https://shippos.nigerianports.gov.ng/). Direct inspection of the public HTML returned seven tables for each of four header layouts. The locations shown were Lagos–Apapa, Lagos–Tincan, Calabar, Warri, Onne, Rivers and Lekki Deep Sea.

All four layouts include a vessel name, IMO number (ship identifier), length and agent. Additional fields vary.

| List | Other observed headings | Limits |
|---|---|---|
| Expected | Terminal, expected time (ETA), cargo, import tonnage | An estimate does not establish arrival |
| Awaiting berth | Location, ETA, date of arrival, cargo, import tonnage | Location may differ from a berth. Confirm arrival definition |
| At berth | Berth, berth date, estimated departure (ETD), rotation, Comm, ship to follow | Rotation is absent from other layouts. Leave Comm uninterpreted until verified |
| Departed | ETD, departure date, berth, cargo, export tonnage | No explicit unberthing field or handled-quantity confirmation |

**Observed data issues.** Values included 463FCL, 23000MT and an unlabelled 994.784. Store the original string. Keep FCL (full container loads) distinct from metric tonnes and from twenty-foot equivalent units. Do not assign an unmarked value a unit. A displayed time included 15:28 PM. Flag the conflicting clock formats for review.

**Stage 1 capture.** The [archived Apapa HTML](Public/Archive/apapa-20261219T074931Z.html) was retrieved on 19 December 2026 at 07:49:31 UTC (08:49:31 WAT). Excel row dispositions reconciled to the HTML counts for Expected (11), Awaiting berth (4), At berth (64) and Departed (82). The At berth list included 46 VACANT rows. See [project context](PROJECT_CONTEXT.md#19-december-2026--stage-1-pilot) for the dispositions and synthetic failure checks.

**Evidence still needed.** Verify the portal export format and completeness, and compare exported headers and row counts against the rendered lists. Confirm whether event timestamps use Nigerian local time, what precision the dates support, and whether any update timestamp applies to one list or the whole page. Update frequency, archive depth and automated retrieval reliability remain unverified. Public visibility alone does not establish redistribution rights.

## Stages 3–4 • Performance and planning

- [UNCTAD Port Management, Volume 11, table 10](https://unctad.org/system/files/official-document/dtltlb2023d2_en.pdf#page=34) distinguishes time in port, time at anchor and time alongside. Use matching event boundaries. Do not equate queue observations with measured anchor time.
- [IAPH and IHMA Port Call Optimization Guide, hosted by IMO](https://greenvoyage2050.imo.org/wp-content/uploads/2026/03/Guide-IAPH-IHMA-PCO-Guide-Final.pdf#page=37) describes timing at the berth and the role of requested arrival times. Keep event location and time type together. An estimated arrival is insufficient to infer a berth allocation.
- [Nigeria National Bureau of Statistics, Annual Abstract 2023, table 300](https://microdata.nigerianstat.gov.ng/index.php/catalog/180/download/1354/Annual_Abstract_2023.pdf#page=384) provides historical freight volumes by seaport for 2018–2020 in metric tonnes. Use only for like-for-like historical comparisons. It cannot validate current daily schedule quantities.

No reviewed source establishes a universal congestion threshold, a complete available-berth calendar or sufficient historical observations for validated forecasts. The proposed forecast tests are design choices. They carry no claim of NPA endorsement.

## Stages 5–8 • Excel implementation evidence

| Reference | Design implication |
|---|---|
| [Power Query file combination](https://learn.microsoft.com/en-us/power-query/combine-files-overview) | Use separate folders for compatible file layouts and validate incoming headers |
| [Excel Workbook.RefreshAll](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.refreshall) | Background work can outlast the call. Verify each required output before promoting a run |
| [Microsoft guidance on Show Changes](https://support.microsoft.com/en-us/excel/get-help-with-show-changes-in-excel) | VBA changes may omit previous values. Write explicit review records |
| [Excel PDF export](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.exportasfixedformat) | Define print areas, preview and verify the resulting document |
| [Microsoft considerations for unattended Office automation](https://learn.microsoft.com/en-us/office/client-developer/integration/considerations-unattended-automation-office-microsoft-365-for-unattended-RPA) | Design for an operator who can respond to prompts and refresh failures |

## Pilgrimage evidence boundary

[NAHCON’s 2020 registration guidelines, section 9](https://nahcon.gov.ng/wp-content/uploads/2019/11/2020-Pilgrim-Registration-Guidelines-for-States-PMWBA.pdf#page=8) discuss baggage and Zamzam within airlift arrangements. This historical document does not establish a Nigerian seaport route or current policy. The figures, service access assumptions and refresh schedules in the [original brief](VBAPilgrimage.txt) remain historical proposal material pending independent verification.

For every new source, record publisher, URL, report title, period, retrieval time, field definition, unit, coverage, access conditions and known omissions. Record changes to definitions before comparing releases.