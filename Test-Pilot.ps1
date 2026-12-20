#requires -Version 7.0
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$timer = [Diagnostics.Stopwatch]::StartNew()
$started = [datetimeoffset]::Now
$folder = Join-Path $PSScriptRoot 'Operations/Sample/Diagnostics'
$null = New-Item -ItemType Directory -Force -Path $folder
$log = Join-Path $folder ("Pilot-{0}.log" -f $started.ToString('yyyyMMdd-HHmmss-fff'))
function Write-Evidence([string]$Message) {
    $line = "[$($timer.Elapsed.ToString('hh\:mm\:ss'))] $Message"
    Add-Content -LiteralPath $log -Value $line
    Write-Host $line
}
function Test-SampleControls {
    $app = New-Object -ComObject Excel.Application
    try {
        $app.EnableEvents = $false
        $app.DisplayAlerts = $false
        Write-Evidence "Excel $($app.Version) build $($app.Build)"
        $file="$PSScriptRoot\Sample\Reports\Sample-Operator-v1.xlsm"
        if(Test-Path "$PSScriptRoot/Sample/Reports/Sample-Operator-17.xlsm"){$file="$PSScriptRoot\Sample\Reports\Sample-Operator-17.xlsm"}
        $book = $app.Workbooks.Open($file,0,$true)
        try {
            $prefix = "'$($book.Name)'!"
            if ($app.Run($prefix+'CheckedMode') -cne 'Sample') {throw 'Expected Sample mode'}
            $null = $app.Run($prefix+'ValidateSummary','Sample')
            $null = $app.Run($prefix+'UpdateSummary')
        } finally { $book.Close($false) }
    } finally { $app.Quit() }
}
Write-Evidence "Automated diagnostic only. Started $($started.ToString('o')). PowerShell $($PSVersionTable.PSVersion)"
Write-Evidence "Log $log"
$failed = @()
Push-Location $PSScriptRoot
try {
    $null = Get-Command pdftotext -CommandType Application
    foreach ($name in 'SampleControls','Check','CheckArchive','CheckMeasures','Forecast','CheckReview','CheckDashboard','CheckModern','CheckOperator') {
        Write-Evidence "Starting $name"
        try {
            if ($name -eq 'SampleControls') {
                Test-SampleControls
            } else {
                $options = @()
                if ($name -eq 'Forecast') { $options = @('-Check') }
                if ($name -eq 'CheckModern') { $options = @('-Version','17') }
                if ($name -eq 'CheckArchive') {
                    foreach ($path in 'Sample/Archive/Sample-Apapa-Synthetic01','Public/Archive/Public-Apapa-20261219T074931Z') {
                        if (!(Test-Path "$path/Register.xlsx" -PathType Leaf)) {throw "Missing $path/Register.xlsx"}
                    }
                }
                & "$PSHOME\pwsh.exe" -NoProfile -File "$PSScriptRoot\$name.ps1" @options 2>&1 |
                    ForEach-Object { Write-Evidence "$_" }
                if ($LASTEXITCODE -ne 0) {throw "Exit code $LASTEXITCODE"}
            }
            Write-Evidence "PASS $name"
        } catch {
            $failed += $name
            Write-Evidence "FAIL $name — $($_.Exception.Message)"
        }
    }
} finally {
    Pop-Location
    Write-Evidence "Finished $([datetimeoffset]::Now.ToString('o')). Elapsed $($timer.Elapsed)."
}
if ($failed.Count) {throw "Failed checks: $($failed -join ', '). See $log"}
Write-Evidence 'All nine automated checks passed. Human trial and release decisions remain separate.'
