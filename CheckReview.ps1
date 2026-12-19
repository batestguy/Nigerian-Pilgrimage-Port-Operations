$ErrorActionPreference='Stop'
$work=Join-Path ([IO.Path]::GetTempPath()) "ApapaReview-$([guid]::NewGuid())"
$null=New-Item -ItemType Directory $work
function Assert-Blocked([scriptblock]$operation,[string]$pattern){
 try{& $operation}catch{if($_.Exception.Message -match $pattern){return};throw}
 throw "Expected block $pattern"
}
try{
 Copy-Item "$PSScriptRoot\Review.ps1","$PSScriptRoot\Capture.csv" $work
 $scriptFile="$work\Review.ps1"
 $null=New-Item -ItemType Directory "$work\Sample\Reports" -Force
 Copy-Item "$PSScriptRoot\Sample\Incoming" "$work\Sample" -Recurse
 Copy-Item "$PSScriptRoot\Sample\Visits.csv" "$work\Sample"
 Copy-Item "$PSScriptRoot\Sample\Reports\*.xlsx" "$work\Sample\Reports"
 $first=& $scriptFile Sample Submit
 $null=& $scriptFile Sample Decide -Run $first.Run -Decision Approved -Reason 'Synthetic acceptance test'
 $saved="$work\Reviews\Sample\$($first.Run)\Final\December.xlsx"
 $original=(Get-FileHash $saved).Hash
 $second=& $scriptFile Sample Submit
 $file="$work\Sample\Reports\December.xlsx"
 Add-Content $file 'corruption'
 Assert-Blocked {& $scriptFile Sample Decide -Run $second.Run -Decision 'Approved with note' -Reason 'Test'} 'differs'
 Assert-Blocked {& $scriptFile Sample Submit} 'differs'
 $null=& $scriptFile Sample Decide -Run $second.Run -Decision Rejected -Reason 'Corrupt synthetic draft'
 Copy-Item "$PSScriptRoot\Sample\Reports\December.xlsx" $file -Force
 Assert-Blocked {& $scriptFile Sample Decide -Run $second.Run -Decision Approved -Reason 'Retry'} 'Already decided'
 $third=& $scriptFile Sample Submit
 if($third.Run -eq $second.Run -or $third.Status -ne 'Pending review'){throw 'Correction state'}
 Assert-Blocked {& $scriptFile Sample Decide -Run $third.Run -Decision Approved -Reason ' '} 'reason required'
 $null=& $scriptFile Sample Decide -Run $third.Run -Decision 'Approved with note' -Reason 'Artificial data only'
 $events=@(& $scriptFile Sample History)
 if($events.Count -ne 6 -or (Get-FileHash $saved).Hash -ne $original){throw 'History or prior package changed'}
 Rename-Item "$work\Sample\Incoming\Apapa\Expected\input.csv" missing.csv
 Assert-Blocked {& $scriptFile Sample Submit} 'cannot find|could not find|does not exist'
 Assert-Blocked {& $scriptFile sAmPle Submit} 'cannot find|could not find|does not exist'
 Set-Content "$work\Sample\Reports\Refresh.failed" 'Simulated query failure'
 Assert-Blocked {& $scriptFile Sample Submit} 'Failed refresh'
 & "$PSScriptRoot\Review.ps1" Public Inspect
 $null=New-Item -ItemType Directory "$work\Public\Reports" -Force
 Copy-Item "$PSScriptRoot\Public\Incoming" "$work\Public" -Recurse
 Copy-Item "$PSScriptRoot\Public\Reports\*.xlsx" "$work\Public\Reports"
 $source=Get-Content $scriptFile -Raw
 foreach($hours in 24,25){
  $clock=([datetimeoffset]'2026-12-19T07:49:31Z').AddHours($hours).ToString('o')
  $source.Replace('[datetimeoffset]::UtcNow-',"[datetimeoffset]'$clock'-") | Set-Content $scriptFile
  $result=& $scriptFile Public Inspect
  if($result.CaptureAgeHours -ne $hours -or [bool]$result.Hold -ne ($hours -gt 24)){throw 'Freshness boundary'}
 }
 Assert-Blocked {& $scriptFile Public Submit} 'Refresh required'
 'Synthetic review checks passed'
}finally{
 if((Split-Path $work -Parent) -eq [IO.Path]::GetTempPath().TrimEnd('\') -and (Split-Path $work -Leaf) -match '^ApapaReview-[0-9a-f-]{36}$'){
  Remove-Item -LiteralPath $work -Recurse -Force
 }
}
