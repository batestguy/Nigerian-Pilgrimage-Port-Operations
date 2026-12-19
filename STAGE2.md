# Apapa archive and visit review

**19 December 2026 • Stage 2 pilot**

Use the [public register](Public/Archive/Public-Apapa-20261219T074931Z/Register.xlsx) for source review and the [sample register](Sample/Archive/Sample-Apapa-Synthetic01/Register.xlsx) for training. Open both read-only. Saving edits changes the integrity check. Neither is an approved report.

## Follow one observation

1. In Sources, find Berthed for Apapa. The archived file is relative to the folder containing Register.xlsx. The public capture was retrieved at 07:49:31 UTC on 19 December 2026. The publication time is unknown.
2. In Observations, filter ListName to Berthed and Kind to Vacancy. The 46 rows match 46 VACANT labels in the 64 archived berth records. This counts labels. It cannot establish usable capacity.
3. For a specific observation, append a hyphen and SourceRow to the source ID. SourceRow starts at 1 after the heading. Use that reference in Events, Cargo, Issues and Candidates. An empty sample list has a status marker with no source row.
4. Compare Berthed row 49 and Departed row 41. They share a reported ship identifier. Source checks prevent linking them. Calls has no resolved public visits. The Decisions table is reserved for later review.

## Matching and limits

The pilot compares different lists within Apapa using seven-digit reported identifiers. It flags time order, source exceptions and berth compatibility. It never joins on names or assumes a departure. The proposed sequence is only a review aid. A reported identifier is not proof of identity. Times have no verified zone. Keep event versions separate and consult Observations for raw fields. Register tables other than Observations store text, so apply explicit types before calculations.

The synthetic Visits.csv supplies two distinct verified test references for one vessel. These extra rows are separate from the Stage 1 sample. Their events refer directly to the two fixture rows. There is no shared public key, automated cross-day matching or live approval workflow. Runs records the successful draft build. Replay checks do not append refresh attempts.

## Build and verify

Use Windows, PowerShell 7 and desktop Excel with Power Query. Close the workbooks. Run from the project root.

- Run `./Archive.ps1` to build missing registers from the fixed inputs or verify existing copies. It checks Capture.csv, copies the inputs to a unique staging folder, runs the Stage 1 query against those copies and saves static Excel tables. A completed folder is never overwritten. Ignore pending folders after a failed build.
- Run `./CheckArchive.ps1` to repeat the integrity checks, reopen both registers and verify the two sample calls, all 161 public list positions and ship identifiers, zero resolved public calls and the 46 vacancy labels. These checks passed on 19 December. The Stage 1 checks are in `./Check.ps1`.
- The original portal HTML stays local. To reproduce the public run on another machine, restore the exact original Public/Archive/apapa-20261219T074931Z.html from the owner's archive. A fresh download is a different capture. Use the original bytes for all manifest checks.

For another date, first extend the capture configuration, source counts, query timestamps and run identifier together. Preserve old folders. The current scripts only support the pinned pilot. Stage 3 should read copies and keep review holds visible.
