#requires -Version 7.0
[CmdletBinding()]
param([string]$OutputDirectory = $PSScriptRoot)

$ErrorActionPreference = 'Stop'
$manifestName = 'SHA256SUMS.txt'
$paths = @(
    'START.md', 'README.md', 'STAGE8.md', 'RESEARCH.md'
    'Test-Pilot.ps1', 'CheckRelease.ps1', 'RebindPilot.ps1', 'ReportStamp.ps1'
    'Check.ps1', 'CheckArchive.ps1', 'CheckMeasures.ps1', 'Forecast.ps1'
    'CheckReview.ps1', 'CheckDashboard.ps1', 'CheckModern.ps1', 'CheckOperator.ps1'
    'Archive.ps1', 'Console.ps1', 'Operator.ps1', 'Review.ps1'
    'Capture.csv', 'Apapa.pq', 'Measures.pq', 'Sample/Visits.csv'
    'Sample/Reports/Sample-Operator-v1.xlsm', 'Public/Reports/Public-Modern-17.xlsm'
    'Photos/Executive.csv', 'Photos/Cargo.csv', 'Photos/Apapa_port.lagos.jpg'
    'Photos/Port_Apapa_Lagos_Nigeria.jpg'
    foreach ($module in 'Archive', 'Config', 'Log', 'Metrics', 'Refresh', 'Reports', 'Review', 'Validation') {
        "VBA/mod$module.bas"
    }
    foreach ($sheet in 'Home', 'Executive', 'Schedule', 'Berth', 'Cargo', 'Performance', 'Exceptions', 'Reports') {
        "Public/Reports/Modern-$sheet-17.pdf"
    }
    foreach ($sheet in 'Executive', 'Vessel', 'Berth', 'Cargo', 'Performance', 'Exceptions', 'Reports') {
        "Photos/${sheet}1.jpg"
        "Photos/${sheet}2.jpg"
    }
    foreach ($mode in 'Sample', 'Public') {
        $capture, $stamp = if ($mode -eq 'Sample') {
            'Sample-Apapa-Synthetic01', '20261219T154524834Z'
        } else {
            'Public-Apapa-20261219T074931Z', '20261219T154552225Z'
        }
        $archive = "$mode/Archive/$capture"
        $draft = "$mode/Reports/$mode-Apapa-2026-12-$capture-Draft-$stamp"
        "$mode/Apapa.xlsx"
        "$mode/Reports/December.xlsx"
        "$mode/Reports/Queue-v1.xlsx"
        "$draft.xlsx"
        "$draft.pdf"
        "$archive/Manifest.csv"
        "$archive/Register.xlsx"
        "$archive/Register.sha256"
        foreach ($list in 'Awaiting', 'Berthed', 'Departed', 'Expected') {
            $inputFile = "$mode/Incoming/Apapa/$list/input.csv"
            $inputFile
            "$archive/$inputFile"
        }
    }
    'Sample/Archive/Sample-Apapa-Synthetic01/Sample/Visits.csv'
) | Sort-Object -CaseSensitive

$hashes = [ordered]@{}
foreach ($path in $paths) {
    $source = Join-Path $PSScriptRoot $path
    if (!(Test-Path -LiteralPath $source -PathType Leaf)) { throw "Missing package file $path" }
    $hashes.Add($path, (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash.ToLowerInvariant())
}
$lines = foreach ($path in $paths) { "$($hashes[$path])  $path" }
$manifest = ($lines -join "`n") + "`n"

$target = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
$null = [IO.Directory]::CreateDirectory($target)
$name = 'Apapa-Pilot-17-{0}-{1}' -f [datetime]::UtcNow.ToString('yyyyMMddTHHmmssZ'), [guid]::NewGuid().ToString('N').Substring(0, 8)
$zipPath = Join-Path $target "$name.zip"
$partial = "$zipPath.partial"
$zip = [IO.Compression.ZipFile]::Open($partial, 'Create')
try {
    try {
        foreach ($path in $paths) {
            $source = Join-Path $PSScriptRoot $path
            $null = [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $source, $path)
        }
        $entry = $zip.CreateEntry($manifestName)
        $writer = [IO.StreamWriter]::new($entry.Open())
        try { $writer.Write($manifest) } finally { $writer.Dispose() }
    } finally { $zip.Dispose() }

    $zip = [IO.Compression.ZipFile]::OpenRead($partial)
    try {
        if ($zip.Entries.Count -ne $paths.Count + 1) { throw 'Unexpected ZIP entry count.' }
        $reader = [IO.StreamReader]::new($zip.GetEntry($manifestName).Open())
        try {
            if ($reader.ReadToEnd() -cne $manifest) { throw 'ZIP manifest differs from source hashes.' }
        } finally { $reader.Dispose() }
        foreach ($path in $paths) {
            $entry = $zip.GetEntry($path)
            if (!$entry) { throw "ZIP is missing $path" }
            $stream = $entry.Open()
            try { $hash = (Get-FileHash -InputStream $stream -Algorithm SHA256).Hash }
            finally { $stream.Dispose() }
            if ($hash -ne $hashes[$path]) { throw "ZIP checksum mismatch for $path" }
        }
    } finally { $zip.Dispose() }

    $zipHash = (Get-FileHash -LiteralPath $partial -Algorithm SHA256).Hash
    [IO.File]::Move($partial, $zipPath)
} finally {
    if ([IO.File]::Exists($partial)) { [IO.File]::Delete($partial) }
}

[pscustomobject]@{
    Archive = $zipPath
    SHA256 = $zipHash
    Files = $paths.Count
    Manifest = $manifestName
    ExtractTo = Join-Path $target $name
}
