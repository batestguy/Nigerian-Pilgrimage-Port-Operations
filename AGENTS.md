# Repository Guidelines

## Project Structure

`VBAPilgrimage.txt` is the design brief for Pilgrimage Flow Sentinel. It defines ten planning questions, five reporting views, and eight pipeline stages from ingestion through publication. Read “The scope fence” before proposing changes. The workspace currently contains no implementation, tests, or asset directories.

## Local Development and Validation

There is no build, application entry point, automated test framework, or coverage target yet. Run these PowerShell commands from the project root to review the brief.

- `Get-Content .\VBAPilgrimage.txt -Encoding UTF8` displays the full specification.
- `Select-String -Path .\VBAPilgrimage.txt -Pattern '^## Stage '` lists the stage headings. Check that stages 1 through 8 appear once each, in order.

When adding the first runnable component, document its setup, execution, and test commands alongside it.

## Style and Naming

Keep the brief in UTF-8 and follow its Markdown formatting. Use `##` for major sections, bold labels such as `**Goal:**` for stage details, and numbered lists for ordered questions. Preserve stage names such as `ingest` and `review` across references. No code formatter or linter is configured.

## Data and Review Checks

For each changed figure, verify the source, reporting period, unit, geography, and travel purpose. Label estimates clearly and explain their uncertainty. For example, a Jeddah Hajj estimate combines national sea arrivals with a calibrated port share. The port’s annual passenger total covers multiple travel purposes.

Trace each changed planning question through its data source, reporting view, chart, table, and written explanation. Check that changes exceeding a view’s threshold still require a recorded owner decision before publication.

## Commits and Pull Requests

Git history is unavailable in this workspace. Use short, imperative commit subjects such as `Clarify Jeddah share calibration`. In pull requests, identify the affected stage or view, explain the change, link relevant issues and sources, and list checks performed. Include a preview when changing a chart or table.