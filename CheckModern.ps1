param([string]$Version='16')
$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
$x.EnableEvents=$false
try{
 $file="$pwd\Public\Reports\Public-Modern-$Version.xlsm"
 if(Test-Path "Public/Reports/Public-Operator-$Version.xlsm"){$file="$pwd\Public\Reports\Public-Operator-$Version.xlsm"}
 $b=$x.Workbooks.Open($file,0,$true)
 $prefix="'$($b.Name)'!"
 if($x.Run($prefix+'CheckedMode') -ne 'Public'){throw 'Wrong mode'}
 $null=$x.Run($prefix+'ValidateSummary','Public')
 $null=$x.Run($prefix+'UpdateSummary')
 if($b.Sheets.Count -ne 8){throw 'Sheet count'}
 $credits=Import-Csv -LiteralPath Photos/Executive.csv,Photos/Cargo.csv
 $hashes=Get-FileHash (Get-ChildItem Photos/*.jpg).FullName
 if(@($hashes.Hash | Sort-Object -Unique).Count -ne 16){throw 'Expected sixteen distinct images'}
 $keys='Home','Executive','Vessel','Berth','Cargo','Performance','Exceptions','Reports'
 foreach($s in $b.Sheets){
  if(@($s.Shapes | Where-Object Type -eq 13).Count -lt 2){throw "Photos $($s.Name)"}
  if(!$s.Hyperlinks.Count){throw "Navigation $($s.Name)"}
  if($s.Index -gt 1){
   foreach($no in 1,2){
    $file=$keys[$s.Index-1]+$no+'.jpg'
    $credit=$credits | Where-Object File -eq $file
    $row=29+2*($s.Index-2)+$no
    if(!$credit -or $b.Sheets.Item('Home').Range("H$row").Value2 -ne $credit.Author){throw "Photo credit $file"}
    if(!($s.Shapes | Where-Object {$_.AlternativeText -and $_.AlternativeText.Contains($credit.Alt)})){throw "Missing photo $file"}
   }
  }
  if($s.ListObjects.Count -and $s.ListObjects.Item(1).HeaderRowRange.Interior.Color -ne 0x4C1423){throw 'Header colour'}
 }
 $desk=$b.Sheets.Item('Home')
 if($desk.Buttons().Count -ne 6){throw 'Button count'}
 foreach($btn in $desk.Buttons()){if(!$btn.OnAction.Contains($b.Name)){throw $btn.OnAction}}
 $series=$desk.ChartObjects().Item(1).Chart.SeriesCollection(1)
 if(($series.Values -join ',') -ne '3,1,6,23'){throw 'Chart data'}
 foreach($i in 1..4){
  $label=$series.Points($i).DataLabel.Text -replace '\s+',' '
  if($label -ne @('3 (9.1%)','1 (3.0%)','6 (18.2%)','23 (69.7%)')[$i-1]){throw "Wrong label $label"}
  if($series.Points($i).Format.Fill.ForeColor.RGB -ne @(0xEB6325,0x0095FF,0x8525F7,0xFF3B6C)[$i-1]){throw 'Colour'}
 }
 $summary=$b.Sheets.Item('Executive Summary')
 if([int]$Version -ge 4 -and ($summary.Range('D15').Text -ne '33 (20.5%)' -or $summary.Range('H15').Text -ne '80 (62.5%)')){throw 'Executive Summary shares'}
 $null=$summary.ListObjects.Item(1).Range.AutoFilter(1,'Expected')
 $x.CalculateFull()
 if($summary.Range('C12').Value2 -ne 3 -or $desk.Range('E7').Value2 -ne 33){throw 'Filtered totals'}
 if($series.Points(4).DataLabel.Text -notmatch '69\.7%'){throw 'Chart denominator changed'}
 if([int]$Version -ge 4){
  if($summary.Range('D15').Text -ne '3 (27.3%)' -or $summary.Range('H15').Text -ne '8 (100.0%)'){throw 'Filtered summary shares'}
  $executive=pdftotext -layout "Public/Reports/Modern-Executive-$Version.pdf" - | Out-String
  foreach($share in '20.5%','49.7%','62.5%','35.9%'){if(!$executive.Contains($share)){throw "Missing executive share $share"}}
 }
 $schedule=$b.Sheets.Item('Vessel Schedule')
 $null=$schedule.ListObjects.Item(1).Range.AutoFilter(5,'Listed row')
 $x.CalculateFull()
 if($schedule.Range('A5').Text -ne '33 visible'){throw 'Schedule filter'}
 if([int]$Version -ge 5){
  if($schedule.Range('G4').Text -notmatch '23 +\(69.7%\)' -or $schedule.Range('H4').Text -notmatch '33 +\(100.0%\)'){throw 'Schedule shares'}
  $null=$schedule.ListObjects.Item(1).Range.AutoFilter(1,'No such list')
  $x.CalculateFull()
  if($schedule.Range('A5').Text -ne 'No matches' -or $schedule.Range('H4').Text -match '#|%'){throw 'Empty schedule'}
 }
 if([int]$Version -ge 7){
  $berth=$b.Sheets.Item('Berth Monitor')
  if($berth.Range('A5').Text -ne '68 visible' -or $berth.Range('C4').Text -notmatch '46 +\(67\.6%\)'){throw 'Berth totals'}
  $table=$berth.ListObjects.Item(1).Range
  $null=$table.AutoFilter(4,'Road')
  $x.CalculateFull()
  if($berth.Range('A4').Text -notmatch '1 +\(25\.0%\)' -or $berth.Range('E4').Text -notmatch '3 +\(75\.0%\)'){throw 'Road filter'}
  $null=$table.AutoFilter(5,'Vacant label')
  $x.CalculateFull()
  if($berth.Range('A5').Text -ne 'No matches' -or $berth.Range('C4').Text -match '#|%'){throw 'Empty berth selection'}
 }
 if([int]$Version -ge 16){
  $cargo=$b.Sheets.Item('Cargo Analysis')
  $ct=$cargo.ListObjects.Item(1).Range
  if($ct.Columns.Count -ne 7 -or $cargo.Range('J1').Value2 -ne 56340 -or $cargo.Range('J2').Value2 -ne 13199.297){throw 'Cargo totals'}
  $null=$ct.AutoFilter(3,'CONTAINER')
  $x.CalculateFull()
  if($cargo.Range('J1').Text -or $cargo.Range('J2').Text){throw 'Container units'}
  $perf=$b.Sheets.Item('Performance')
  if($perf.Range('G8').Text -notmatch '3.2%' -or $perf.Range('G9').Text -notmatch '0 of 56'){throw 'Coverage'}
  $issues=$b.Sheets.Item('Exceptions')
  if($issues.Range('A5').Text -ne '82 visible' -or $issues.Range('B94').Validation.Type -ne 3){throw 'Review notes'}
  $null=$issues.ListObjects.Item(1).Range.AutoFilter(4,'Duplicate')
  $x.CalculateFull()
  if($issues.Range('D4').Text -notmatch '100.0%'){throw 'Duplicate filter'}
  $reports=$b.Sheets.Item('Reports')
  if($reports.Range('D13').Value2 -ne 161 -or $reports.Range('F13').Value2 -ne 33 -or $reports.Range('H12').Text -ne '69.7%' -or $reports.Range('H60').Text -ne '55.6%'){throw 'Report filter isolation'}
  foreach($r in 5,29,53){
   if($reports.Range("G$r").Hyperlinks.Item(1).SubAddress -ne "'Reports'!A49"){throw 'Report navigation'}
  }
 }
 $b.Close($false)
 $preview=pdftotext -layout "Public/Reports/Modern-Home-$Version.pdf" - | Out-String
 foreach($label in '9.1%','3.0%','18.2%','69.7%'){if(!$preview.Contains($label)){throw "Missing printed share $label"}}
 $text=pdftotext -layout "Public/Reports/Modern-Reports-$Version.pdf" - | Out-String
 if([regex]::Matches($text,'Source appendix').Count -ne 3 -or [regex]::Matches($text,'Queue-v1').Count -ne 3 -or $text -notmatch '56,340'){throw 'Report content'}
 if([int]$Version -ge 16){
  $pages=@($text.Split([char]12) | Where-Object {$_.Trim()})
  if($pages.Count -ne 3){throw 'Report page count'}
  foreach($i in 0..2){
   $heading=@('Daily brief','Weekly comparison','Monthly report')[$i]
   if($pages[$i].TrimStart() -notmatch ('^0'+($i+1)+'\s+/\s+'+$heading) -or $pages[$i] -notmatch 'DRAFT' -or $pages[$i] -notmatch 'Source appendix'){throw "Page layout $heading"}
  }
 }
 'Passed workbook and report checks'
}finally{$x.Quit()}
