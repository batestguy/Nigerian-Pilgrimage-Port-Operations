$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
try{
 foreach($mode in 'Sample','Public'){
  $sample=$mode -eq 'Sample'
  $file=Get-ChildItem "$mode/Reports/$mode-Apapa-*-Draft-*.xlsx" | Sort-Object Name -Descending | Select-Object -First 1
  if(!$file){throw "Missing $mode dashboard"}
  $pdf=[io.path]::ChangeExtension($file.FullName,'pdf')
  $b=$x.Workbooks.Open($file.FullName,0,$true)
  if($b.Sheets.Count -ne 8 -or $b.Sheets.Item('Home').Hyperlinks.Count -ne 8){throw 'Navigation'}
  foreach($s in $b.Sheets){
   if(!$s.Hyperlinks.Count){throw "Missing link on $($s.Name)"}
   if($sample -and $s.Name -ne 'Reports' -and $s.Range('A1').Text -notlike 'SAMPLE — FOR DEMONSTRATION ONLY*'){throw 'Sample banner'}
  }
  $s=$b.Sheets.Item('Executive Summary')
  $t=$b.Sheets.Item('Vessel Schedule').ListObjects.Item(1)
  $r=$b.Sheets.Item('Reports')
  $n=if($sample){3}else{161}
  $listed=if($sample){1}else{33}
  if($t.ListRows.Count -ne $n -or $s.Range('B12').Value2 -ne $n -or $s.Range('C12').Value2 -ne $listed -or $r.Range('D13').Value2 -ne $n -or $r.Range('F13').Value2 -ne $listed){throw 'Full totals'}
  if($t.DataBodyRange.Cells.Item(1,8).Text -notlike "$mode-Apapa-*-Expected-1"){throw 'Source trace'}
  $null=$s.ListObjects.Item(1).Range.AutoFilter(1,'Expected')
  $x.CalculateFull()
  $expected=if($sample){'1 listed rows out of 3'}else{'3 listed rows out of 11'}
  if($s.Range('A15').Text -notlike "$expected*"){throw "Filtered narrative $($s.Range('A15').Text)"}
  $null=$t.Range.AutoFilter(5,'Listed row')
  $x.CalculateFull()
  if($b.Sheets.Item('Vessel Schedule').Range('A5').Text -ne "$listed visible"){throw 'Schedule filter'}
  $null=$t.Range.AutoFilter(5,'Impossible')
  $x.CalculateFull()
  if($b.Sheets.Item('Vessel Schedule').Range('A5').Text -ne 'No matches'){throw 'Empty state'}
  $b.Close($false)
  $pages=(pdftotext -layout $pdf - | Out-String).Split([char]12) | Where-Object {$_.Trim()}
  if($pages.Count -ne 3){throw "PDF pages $($pages.Count)"}
  foreach($i in 0..2){
   $title=@('Daily brief','Weekly comparison','Monthly report')[$i]
   if($pages[$i] -notmatch $title -or $pages[$i] -notmatch 'Source appendix' -or $pages[$i] -notmatch 'Queue-v1' -or $pages[$i] -notmatch 'Reviewer decision' -or $pages[$i] -match '###|#REF!'){throw "PDF page $title"}
   if($sample -and $pages[$i] -notmatch 'FOR DEMONSTRATION ONLY'){throw 'Sample page'}
  }
  if(!$sample -and $pages[2] -notmatch '5,000 bulk wheat'){throw 'Commodity'}
  "$mode passed filters, trace, totals and PDF checks"
 }
}finally{$x.Quit()}
