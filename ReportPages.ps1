# Stage 6 report pages for the fixed, validated December pilot.
function Set-ReportPages {
    param(
        [Parameter(Mandatory)] $sheet,
        [Parameter(Mandatory)] [ValidateSet('Public','Sample')] [string] $mode,
        [Parameter(Mandatory)] [string] $run
    )

    # Excel stores RGB colors as little-endian integers.
    $navy = 0x4B3518
    $teal = 0x6B7900
    $ink = 0x382C24
    $muted = 0x665648
    $white = 0xFFFFFF
    $stripe = 0xF4F7F6
    $paleTeal = 0xEAF3E3
    $paleAmber = 0xD8EFFF

    $area = $sheet.Range('A1:H72')
    $area.ColumnWidth = 15
    $area.RowHeight = 24
    $area.Interior.Color = $white
    $area.Font.Name = 'Calibri'
    $area.Font.Size = 11
    $area.Font.Color = $ink
    $area.VerticalAlignment = -4108

    function Write-ReportCell($first, $last, $row, $value, $fill, $color = $ink, $bold = $false, $size = 11, $align = -4131) {
        $anchor = $sheet.Range("${first}${row}")
        $range = $sheet.Range("${first}${row}:${last}${row}")
        if ($first -ne $last) { $null = $range.Merge() }
        $range.HorizontalAlignment = [int]$align
        if ($align -ne -4108) { $range.IndentLevel = 1 }
        $range.Font.Color = $color
        $range.Font.Bold = $bold
        $range.Font.Size = $size
        if ($null -ne $fill) { $range.Interior.Color = $fill }
        if ($value -is [int]) {
            $anchor.Value2 = [double] $value
        } else {
            $anchor.NumberFormat = "@"
            $anchor.Value2 = [string] $value
        }
    }

    function Write-ReportLine($row, $value) {
        Write-ReportCell A H $row $value $null
    }

    function Write-ReportSection($row, $value) {
        Write-ReportCell A H $row $value $teal $white $true
    }

    $isSample = $mode -eq 'Sample'
    $capture = if ($isSample) {
        'Synthetic fixtures | Test clock | Capture time unavailable'
    } else {
        'Captured 19 Dec 2026 at 08:49:31 WAT | Cutoff 17:00 WAT | Publication time unknown'
    }
    $decision = if ($isSample) {
        'SAMPLE — FOR DEMONSTRATION ONLY | Draft | Reviewer decision: None recorded'
    } else {
        'DRAFT | Reviewer decision: None recorded'
    }
    $titles = @('Daily brief', 'Weekly comparison', 'Monthly report')
    $periods = @('19 December 2026', '14–20 December 2026', '1–31 December 2026')
    $sourceViews = @('Counts and Latest', 'Daily and Periods', 'Periods, Visits, CargoTotals and Counts')

    for ($page = 0; $page -lt $titles.Count; $page++) {
        $offset = $page * 24
        Write-ReportCell A H ($offset + 1) $titles[$page] $navy $white $true 18
        Write-ReportCell A H ($offset + 2) "Apapa | $($periods[$page]) | $mode" $paleTeal $navy $true
        Write-ReportCell A H ($offset + 3) $decision $paleAmber $navy $true
        Write-ReportLine ($offset + 4) $capture
        Write-ReportCell A F ($offset + 5) "Run ID $run" $stripe $muted $false 10
        Write-ReportCell G H ($offset + 5) 'Home' $stripe $teal $true
        $homeAnchor = $sheet.Range("G$($offset + 5)")
        $null = $sheet.Hyperlinks.Add($homeAnchor, '', "'Home'!A1", 'Return to Home', 'Home')
        $homeAnchor.Font.Color = $teal
        $homeAnchor.Font.Bold = $true

        Write-ReportSection ($offset + 20) 'Source appendix'
        Write-ReportCell A H ($offset + 21) "$mode/Reports/December.xlsx | $($sourceViews[$page])" $stripe $ink $false 10
        if ($isSample) {
            Write-ReportCell A H ($offset + 22) 'Sample/Archive/Sample-Apapa-Synthetic01/Register.xlsx | Synthetic source rows' $null $ink $false 10
            Write-ReportCell A H ($offset + 23) 'Sample/Visits.csv | TEST-A and TEST-B | Artificial clock' $stripe $ink $false 10
            Write-ReportCell A H ($offset + 24) 'Sample/Reports/Queue-v1.xlsx | Queue sheet | Invented daily counts' $null $ink $false 10
        } else {
            Write-ReportCell A H ($offset + 22) 'Public/Archive/Public-Apapa-20261219T074931Z/Register.xlsx | Archived source rows' $null $ink $false 10
            Write-ReportCell A H ($offset + 23) 'NPA Shipping Position | https://shippos.nigerianports.gov.ng/' $stripe $ink $false 10
            Write-ReportCell A H ($offset + 24) 'Public/Reports/Queue-v1.xlsx | Queue sheet | Prediction withheld' $null $ink $false 10
        }
    }

    # Daily source reconciliation, with issues kept separate from counts.
    Write-ReportSection 7 'Shipping position by source list'
    Write-ReportCell A C 8 'List' $paleTeal $navy $true
    Write-ReportCell D E 8 'Source rows' $paleTeal $navy $true 11 -4152
    Write-ReportCell F H 8 'Listed after checks' $paleTeal $navy $true 11 -4152
    $lists = @('Expected', 'Awaiting', 'Berthed', 'Departed', 'Total')
    $sourceRows = if ($isSample) { @(3, 0, 0, 0, 3) } else { @(11, 4, 64, 82, 161) }
    $listedRows = if ($isSample) { @(1, 0, 0, 0, 1) } else { @(3, 1, 6, 23, 33) }
    for ($i = 0; $i -lt $lists.Count; $i++) {
        $row = $i + 9
        $total = $i -eq 4
        $fill = if ($total) { $paleTeal } elseif ($i % 2 -eq 0) { $stripe } else { $white }
        Write-ReportCell A C $row $lists[$i] $fill $ink $total
        Write-ReportCell D E $row $sourceRows[$i] $fill $ink $total 11 -4152
        Write-ReportCell F H $row $listedRows[$i] $fill $ink $total 11 -4152
    }
    Write-ReportSection 14 'Queue and exceptions'
    if ($isSample) {
        Write-ReportLine 15 'Queue exercise: 65 simulated vessels on 19 Dec. The lists above are a separate fixture.'
        Write-ReportLine 16 'Expected list excludes one duplicate and one held row with an invalid time.'
        Write-ReportLine 17 'Overdue estimates unavailable. The source lists have no verified capture clock.'
        Write-ReportLine 18 'Awaiting, Berthed and Departed are empty in this list fixture.'
    } else {
        Write-ReportLine 15 'Queue unavailable. This morning capture provides no verified 17:00 WAT queue count.'
        Write-ReportLine 16 'Possible overdue dates: Expected rows 1–4 predate capture day. Verify row 5 on capture day.'
        Write-ReportLine 17 'Exclusions: 46 vacant labels, 80 held rows, 1 duplicate and 1 row pending link review.'
        Write-ReportLine 18 'Use source rows for follow-up. Event zones are unknown and waiting limits are disabled.'
    }

    # Weekly snapshots are shown day by day and never combined as a vessel total.
    Write-ReportSection 31 'Daily queue snapshots | vessels'
    Write-ReportCell A A 32 'Day' $paleTeal $navy $true
    Write-ReportCell A A 33 'Queue' $stripe $navy $true
    $days = @('Mon 14','Tue 15','Wed 16','Thu 17','Fri 18','Sat 19','Sun 20')
    $columns = @('B','C','D','E','F','G','H')
    for ($i = 0; $i -lt $days.Count; $i++) {
        $column = $columns[$i]
        $value = if ($isSample -and $i -lt 6) { 60 + $i } else { 'Unavailable' }
        Write-ReportCell $column $column 32 $days[$i] $paleTeal $navy $true 10 -4108
        Write-ReportCell $column $column 33 $value $stripe $ink $false 10 -4108
    }
    Write-ReportSection 35 'Coverage and completed visits'
    Write-ReportCell A D 36 'Measure' $paleTeal $navy $true
    Write-ReportCell E F 36 '14–20 Dec' $paleTeal $navy $true 11 -4152
    Write-ReportCell G H 36 '7–13 Dec' $paleTeal $navy $true 11 -4152
    $weeklyRows = if ($isSample) {
        @(
            @{ Label = 'Synthetic queue days'; ThisWeek = '6 of 7'; PriorWeek = '7 of 7' }
            @{ Label = 'Verified test visits ending in week'; ThisWeek = 0; PriorWeek = 1 }
        )
    } else {
        @(
            @{ Label = 'Days with a shipping snapshot'; ThisWeek = '1 of 7'; PriorWeek = '0 of 7' }
            @{ Label = 'Days with verified queue counts'; ThisWeek = '0 of 7'; PriorWeek = '0 of 7' }
            @{ Label = 'Verified completed visits'; ThisWeek = 'Unavailable'; PriorWeek = 'Unavailable' }
        )
    }
    for ($i = 0; $i -lt $weeklyRows.Count; $i++) {
        $row = $i + 37
        $item = $weeklyRows[$i]
        $fill = if ($i % 2 -eq 0) { $stripe } else { $white }
        Write-ReportCell A D $row $item.Label $fill
        Write-ReportCell E F $row $item.ThisWeek $fill $ink $false 11 -4152
        Write-ReportCell G H $row $item.PriorWeek $fill $ink $false 11 -4152
    }
    if ($isSample) {
        Write-ReportLine 41 'Prior week simulated queue: 53 to 59 vessels across 7 days.'
        Write-ReportLine 42 'Visit comparison uses only TEST-A and TEST-B, grouped by departure week.'
    } else {
        Write-ReportLine 41 'Only 19 December has a saved shipping snapshot. A week-to-week queue change is unavailable.'
        Write-ReportLine 42 'The 33 listed rows support source follow-up for that capture only.'
    }

    # Monthly measures retain the units, coverage, and purpose of the source figures.
    Write-ReportSection 55 'Completed visits and durations'
    Write-ReportSection 60 'Listed cargo and exclusions'
    Write-ReportSection 65 'Forecast accuracy | next-day queue'
    if ($isSample) {
        Write-ReportLine 56 'Test turnaround: 26 and 28 hours. Median 27 hours from 2 of 2 eligible visits.'
        Write-ReportLine 57 'Arrival to berth and time alongside unavailable. Berth and unberth times are missing.'
        Write-ReportLine 61 'Expected import | Test commodity | 12 metric tonnes listed.'
        Write-ReportLine 62 'Excluded source rows: one duplicate and one held. These are fixture quantities.'
        Write-ReportLine 66 'Mean absolute error, 6–19 Dec: prior day 1, 7-day mean 4, smoothing 2.33 vessels.'
        Write-ReportLine 67 'Prior day won the exercise. Next estimate: 65 simulated vessels on 20 Dec.'
    } else {
        Write-ReportLine 56 'Duration distribution and completed visits unavailable. No verified public visit intervals.'
        Write-ReportLine 57 'Capture coverage: 1 of 31 December dates in the pilot.'
        Write-ReportLine 61 'Expected imports | 20,000 AGO; 31,340 gypsum; 5,000 bulk wheat (metric tonnes).'
        Write-ReportLine 62 'Expected imports shown total 56,340 metric tonnes listed. Refer to CargoTotals for other groups.'
        Write-ReportLine 63 'Excluded source rows: 46 vacant, 80 held, 1 duplicate and 1 pending link review.'
        Write-ReportLine 66 'Accuracy and prediction unavailable. Evaluation requires 56 verified daily queue counts.'
    }

    $setup = $sheet.PageSetup
    $setup.PrintArea = '$A$1:$H$72'
    $setup.Orientation = 2
    $setup.PaperSize = 9
    $setup.Zoom = $false
    $setup.FitToPagesWide = 1
    $setup.FitToPagesTall = 3
    $setup.CenterHorizontally = $true
    $setup.LeftMargin = 24
    $setup.RightMargin = 24
    $setup.TopMargin = 18
    $setup.BottomMargin = 18
    $setup.PrintGridlines = $false
    $sheet.ResetAllPageBreaks()
    $null = $sheet.HPageBreaks.Add($sheet.Range('A25'))
    $null = $sheet.HPageBreaks.Add($sheet.Range('A49'))
}
