# Apapa pilot · Version 17

The [three-page report](Public/Reports/Modern-Reports-17.pdf) is a draft from the 19 December 2026 morning snapshot. The owner approved the design only. The 33 listed rows may repeat vessels. No verified evening queue or monthly throughput is available.

## Install in a new location

1. Extract the entire ZIP into a short, writable local Windows folder. Keep the files together. Use desktop Excel with Power Query, PowerShell 7 and an authorized VBA build environment. Poppler's pdftotext is required for diagnostics. Keep local macro policy unchanged.
2. Close the pilot workbooks. From PowerShell 7 in the extracted folder run ./RebindPilot.ps1 once. This creates two local operator copies without editing the originals. If Excel blocks VBA project access, use an authorized build machine. For a move, start from a fresh extraction.
3. Run ./CheckRelease.ps1 to verify the inventory, both sets of controls and a clearly marked test PDF. Run ./Test-Pilot.ps1 for the nine automated checks. The checks use disposable review data. A missing-header and missing-file exercise is intentional.

## Operate

If Excel says a macro is unavailable, check **File → Info**. For a workbook you trust and are authorized to use, select **Enable Content** if offered. Return to Home and try **Preview draft**. If policy blocks the action, contact your administrator. Leave global security settings unchanged.

Use **Sample/Reports/Sample-Operator-17.xlsm** for demonstrations. It retains the synthetic report layout. **Public/Reports/Public-Operator-17.xlsm** uses the Version 17 public design. The original template workbooks and older draft files are references. Open only the installed operator for the mode you need.

1. Confirm the mode on Home. Refresh and validate replays the archived data. It does not fetch a new shipping list. Every refresh requires a new review.
2. Preview the draft, inspect Exceptions and follow source references. Submit for review and save the identifier shown before pressing Enter.
3. The reviewer records a decision and reason. Check Decision history. Export approved PDF accepts only the matching current approval. Check the decision, capture and review identifier on each page. Files stay under Operations in the selected mode.
4. If a step fails, read the activity log, correct the cause and refresh again. Preserve prior PDFs and Reviews. Never restore an approval by copying it to a different run. A public snapshot older than 24 hours is blocked. This pilot is fixed to December and cannot certify a new capture.

## Contents and limits

The inventory lists original distributed files. Generated operator copies, logs and reviews are local. The package includes the four source lists per mode, archived registers, measurement and queue workbooks, query and VBA source, photos, credits and report previews. Original raw HTML is omitted because portal pages may carry session data. Package archive checks cover the distributed datasets. Full raw-page replay remains in the original workspace.

See [research notes](RESEARCH.md) for sources and [Stage 8](STAGE8.md) for the rehearsal. Older setup instructions in the historical README describe the earlier pilot. This guide takes precedence. The demo video precedes the final first-time operator trial.
