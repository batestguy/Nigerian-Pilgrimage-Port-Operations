#requires -Version 7.0
$ErrorActionPreference='Stop'
. "$PSScriptRoot/ReportStamp.ps1"
if(Test-Path "$PSScriptRoot/SHA256SUMS.txt"){
 foreach($line in Get-Content "$PSScriptRoot/SHA256SUMS.txt"){
  if($line -notmatch '^([a-f0-9]{64})  (.+)$'){throw 'Invalid inventory'}
  $path=$Matches[2]
  if((Get-FileHash -LiteralPath "$PSScriptRoot/$path").Hash -ne $Matches[1]){throw "Inventory mismatch $path"}
 }
 'Inventory verified'
}
$template="$PSScriptRoot\Public\Reports\Public-Modern-17.xlsm"
if((Get-FileHash $template).Hash -ne $publicTemplateHash){throw 'Template changed'}
$x=New-Object -ComObject Excel.Application
try{
 $x.DisplayAlerts=$false
 $x.EnableEvents=$false
 foreach($mode in 'Sample','Public'){
  $path="$PSScriptRoot\$mode\Reports\$mode-Operator-17.xlsm"
  $b=$x.Workbooks.Open($path,0,$true)
  try{
   $prefix="'$($b.Name)'!"
   if($x.Run($prefix+'CheckedMode') -cne $mode){throw 'Incorrect installed mode'}
   $null=$x.Run($prefix+'ValidateSummary',$mode)
   $actions=foreach($btn in $b.Sheets.Item('Home').Buttons()){
    $target,$action=$btn.OnAction.Split('!')
    if($target.Trim("'") -notin $path,$b.Name){throw "Wrong button target $target"}
    $action
   }
   if(Compare-Object $actions @('RefreshAndValidate','SubmitRun','ReviewHistory','RecordDecision','PreviewDraft','ExportApproved')){throw 'Button mismatch'}
   "Verified $mode controls"
  }finally{$b.Close($false)}
 }
 $x.AutomationSecurity=3
 $b=$x.Workbooks.Open($template,0,$true)
 try{
  $s=$b.Sheets.Item('Reports')
  $id=[guid]::NewGuid().ToString()
  Set-PublicStamp $s 'Public-Apapa-20261219T074931Z' 'DRAFT | TEST ONLY | NO OPERATIONAL DECISION' $id
  $out=Join-Path ([IO.Path]::GetTempPath()) "Apapa-TEST-$id.pdf"
  $s.ExportAsFixedFormat(0,$out)
  $text=pdftotext -layout $out - | Out-String
  $pages=@($text.Split([char]12) | Where-Object {$_.Trim()})
  if($LASTEXITCODE -or $pages.Count -ne 3){throw 'PDF page count'}
  foreach($i in 0..2){
   $page=$pages[$i]
   if($page -notmatch $id -or $page -notmatch 'TEST ONLY' -or $page -notmatch 'Public-Apapa-20261219T074931Z' -or $page -notmatch 'Source appendix' -or $page -notmatch @('69.7%','Not yet due','full calendar month')[$i]){throw "Bad page $($i+1) in $out"}
  }
  "Verified three marked test pages in $out"
 }finally{$b.Close($false)}
}finally{$x.Quit()}
