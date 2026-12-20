param(
 [Parameter(Mandatory)][ValidateSet('Public','Sample')]$Mode,
 [Parameter(Mandatory)][ValidateSet('Refresh','Submit','Decide','History','Export')]$Action,
 [guid]$Run,[ValidateSet('Approved','Approved with note','Rejected')]$Decision,[string]$Reason
)
$ErrorActionPreference='Stop'
Set-StrictMode -Version Latest
$Mode=if($Mode -eq 'Sample'){'Sample'}else{'Public'}
$sample=$Mode -eq 'Sample'
$capture=if($sample){'Sample-Apapa-Synthetic01'}else{'Public-Apapa-20261219T074931Z'}
$root=$PSScriptRoot
$dir="$root\$Mode\Reports"
$register="$root\$Mode\Archive\$capture\Register.xlsx"
$registerHash=if($sample){'4110606015785C5A7214C461CB67C51FE7D9EA16928E50D5AC8FD98A8106B9EC'}else{'DE4417040C6C2D6FDE7FF7685F9BC9C0F9D981A1164D17B12CDD9B78872D4E48'}
if($sample){
 $dashboard="$dir\Sample-Apapa-2026-12-$capture-Draft-20261219T154524834Z.xlsx"
 $dashboardHash='310128494850791D3E8107F1F40D63D7AAC395B3F6241760D8C437B89A66B6F2'
}else{
 . "$root\ReportStamp.ps1"
 $dashboard="$dir\Public-Modern-17.xlsm"
 $dashboardHash=$publicTemplateHash
}
$state="$root\Operations\$Mode"
$null=New-Item -ItemType Directory -Force $state
$token=[guid]::NewGuid().ToString()
$ready="$state\Validated.json"
$marker="$state\Refresh.pending"
$review="$root\Review.ps1"
function Test-Snapshot {
 $info=& $review $Mode Inspect
 if((Get-FileHash $register).Hash -ne $registerHash -or (Get-FileHash $dashboard).Hash -ne $dashboardHash){throw 'Wrong version. Restore the original register and dashboard.'}
 $info
}
function Open-Office {
 $script:excel=New-Object -ComObject Excel.Application
 $excel.DisplayAlerts=$false
 $excel.EnableEvents=$false
 $excel.ScreenUpdating=$false
 $excel.AutomationSecurity=3
}
function Test-Table($before,$after,$name){
 if($before.GetLength(0) -ne $after.GetLength(0) -or $before.GetLength(1) -ne $after.GetLength(1)){throw "$name size changed"}
 for($i=1;$i -le $before.GetLength(0);$i++){
  for($j=1;$j -le $before.GetLength(1);$j++){
   if(![object]::Equals($before[$i,$j],$after[$i,$j])){throw "$name mismatch at row $i column $j. Restore the validated inputs."}
  }
 }
}
function Invoke-Replay {
 Open-Office
 $book=$excel.Workbooks.Open("$dir\December.xlsx",0,$true)
 $timer=[Diagnostics.Stopwatch]::StartNew()
 foreach($name in 'Counts','Latest','Daily','CargoTotals','Visits','Periods'){
  $table=$book.Sheets.Item($name).ListObjects.Item("Data$name")
  $before=$table.Range.Value2
  $book.Queries.Item($name).Formula=$template.Replace('@FILE@',$register).Replace('@MODE@',$Mode).Replace('@OUTPUT@',$name)
  $q=$table.QueryTable
  $q.BackgroundQuery=$false
  if(!$q.Refresh($false)){throw "$name query failed. Check the register and retry."}
  while($q.Refreshing){
   if($timer.Elapsed.TotalSeconds -ge 300){$q.CancelRefresh();throw 'Refresh timed out. Check Excel connections and retry.'}
   Start-Sleep -Milliseconds 200
  }
  if($timer.Elapsed.TotalSeconds -ge 300){throw 'Refresh timed out. Retry from the saved snapshot.'}
  Test-Table $before $table.Range.Value2 $name
 }
 $rows=$book.Sheets.Item('Latest').ListObjects.Item(1).DataBodyRange.Value2
 $target=if($sample){3}else{161}
 if($rows.GetLength(0) -ne $target){throw 'Wrong capture size'}
 foreach($i in 1..$target){if($rows[$i,11] -cne "$capture-$($rows[$i,1])-$($rows[$i,2])"){throw 'Capture identity mismatch'}}
 $book.Close($false)
}
function Export-Decision($record){
 $final="$root\Reviews\$Mode\$Run\Final"
 foreach($i in 0,1){
  $file=@('December.xlsx','Queue-v1.xlsx')[$i]
  if((Get-FileHash "$final\$file").Hash -ne $info.Hashes[$i]){throw 'Approved files changed. Restore the approved package.'}
 }
 Open-Office
 $book=$excel.Workbooks.Open($dashboard,0,$true)
 $sheet=$book.Sheets.Item('Reports')
 if(!$sample){
  Set-PublicStamp $sheet $capture "$($record.Status) | $($record.Reviewer) | $($record.UTC)" "$Run"
 }else{
 $banner=if($sample){'SAMPLE — FOR DEMONSTRATION ONLY | '}else{''}
 foreach($offset in 0,24,48){
  if($sheet.Range("A$($offset+5)").Text -ne "Run ID $capture"){throw 'Wrong report mode'}
  $sheet.Range("A$($offset+3)").Value2="$banner$($record.Status) | $($record.Reviewer) | $($record.UTC)"
  $sheet.Range("A$($offset+3):H$($offset+3)").ShrinkToFit=$true
  $sheet.Range("A$($offset+5)").Value2="$capture | Review $Run"
  $sheet.Range("A$($offset+5):F$($offset+5)").ShrinkToFit=$true
 }
 }
 $out="$state\$Mode-Apapa-2026-12-$Run-$token.pdf"
 $null=New-Item -ItemType Directory -Force "$state\Staging"
 $temp="$state\Staging\$token.pdf"
 try{
  $sheet.ExportAsFixedFormat(0,$temp)
  $book.Close($false)
  if(!(Get-Item $temp).Length){throw 'Incomplete PDF. Retry export.'}
  $latest=Test-Snapshot
  if($latest.Hold){throw $latest.Hold}
  [IO.File]::Move($temp,$out)
 }finally{if(Test-Path -LiteralPath $temp){Remove-Item -LiteralPath $temp}}
 "Created $out"
}
$excel=$null
$lock=$null
try{
 $lock=[IO.File]::Open("$root\Operations\Operator.lock",'OpenOrCreate','ReadWrite','None')
 if($Action -eq 'History'){& $review $Mode History;return}
 if($Action -eq 'Refresh'){Set-Content $marker $token}
 elseif(Test-Path $marker){throw 'Incomplete refresh. Run Refresh successfully before continuing.'}
 $info=Test-Snapshot
 if($Action -eq 'Refresh'){
  $queryHash=(Get-FileHash "$root\Measures.pq").Hash
  $template=Get-Content "$root\Measures.pq" -Raw
  if((Get-FileHash "$root\Measures.pq").Hash -ne $queryHash){throw 'Query changed. Retry refresh.'}
  Invoke-Replay
  if((Get-FileHash "$root\Measures.pq").Hash -ne $queryHash){throw 'Query changed. Retry refresh.'}
  $info=Test-Snapshot
  [pscustomobject]@{Mode=$Mode;Capture=$capture;Session=$token;UTC=[datetimeoffset]::UtcNow.ToString('o');Dashboard=$dashboardHash;Query=$queryHash} | ConvertTo-Json | Set-Content "$state\$token.json"
  [IO.File]::Copy("$state\$token.json",$ready,$true)
  Remove-Item -LiteralPath $marker
  "Verified $capture. $($info.Hold)"
 }else{
  if(!(Test-Path $ready)){throw 'Run Refresh before review or export.'}
  $proof=Get-Content $ready -Raw | ConvertFrom-Json
  if($proof.Mode -ne $Mode -or $proof.Capture -ne $capture -or $proof.Dashboard -ne $dashboardHash -or $proof.Query -ne (Get-FileHash "$root\Measures.pq").Hash){throw 'Version changed. Run Refresh again.'}
  if($Action -eq 'Submit'){
   $pending=& $review $Mode Submit -OperationLock $lock
   $pending
  }else{
   if(!$Run){$Run=[guid](Read-Host 'Enter the exact review run ID')}
   if((Get-FileHash "$root\Reviews\$Mode\$Run\Proof.txt").Hash -ne (Get-FileHash $ready).Hash){throw 'Different refresh. Submit the new version for review.'}
   if($Action -eq 'Decide'){
    if(!$Decision){$Decision=Read-Host 'Approved, Approved with note or Rejected'}
    if(!$Reason){$Reason=Read-Host 'Reason for decision'}
    & $review $Mode Decide -Run $Run -Decision $Decision -Reason $Reason -OperationLock $lock
   }else{
    if($info.Hold){throw $info.Hold}
    $record=Get-Content "$root\Reviews\$Mode\$Run\Final\Decision.json" -Raw | ConvertFrom-Json
    if($record.Mode -ne $Mode -or $record.Run -ne "$Run" -or $record.Status -notin 'Approved','Approved with note'){throw 'Select an approved run from History.'}
    Export-Decision $record
   }
  }
 }
 try{Add-Content "$state\History.log" "$([datetimeoffset]::UtcNow.ToString('o')) $token $Action OK $Run"}
 catch{Write-Warning 'Action completed but the activity log could not be updated. Check History before retrying.'}
}catch{
 $message="Stopped $Action. $($_.Exception.Message) Check folder access and other running operations. Previous packages are unchanged."
 if($lock){Add-Content "$state\History.log" "$([datetimeoffset]::UtcNow.ToString('o')) $token $message" -ErrorAction SilentlyContinue}
 throw $message
}finally{
 try{if($null -ne $excel){$excel.Quit()}}finally{if($lock){$lock.Dispose()}}
}
