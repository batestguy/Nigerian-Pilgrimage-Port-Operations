$s.Activate()
$x.ActiveWindow.Zoom=85
function Set-ReportBar($row,$ratio,$color){
 $track=$s.Range("E$row`:G$row")
 $track.Merge()
 $track.Interior.Color=$paper
 $s.Range("E$row").Formula=$ratio
 $bar=$track.FormatConditions.AddDatabar()
 $bar.MinPoint.Modify(0,0)
 $bar.MaxPoint.Modify(0,1)
 $bar.BarFillType=0
 $bar.BarColor.Color=$color
 $bar.ShowValue=$false
 Set-SummaryBlock "H$row" "=E$row" $white $purple 11
 $s.Range("H$row").NumberFormat='0.0%'
}
function Set-ReportLine($row,$title,$fill,$ink,$size){
 $area=$s.Range("A$row`:H$row")
 $area.UnMerge()
 $area.Clear() | Out-Null
 Set-SummaryBlock "A$row`:H$row" $title $fill $ink $size
 $area.HorizontalAlignment=-4131
 $area.IndentLevel=1
}
foreach($page in 0..2){
 $offset=24*$page
 $n=$offset+1
 $title=@('Daily brief','Weekly comparison','Monthly report')[$page]
 $period=@('19 December','14 to 20 December','1 to 31 December')[$page]
 $s.Range("A$n").Value2="0$($page+1)    /    $title"
 $s.Range("A$n").Font.Size=20
 $s.Range("A$n").RowHeight=36
 $s.Range("A$($n+1)").Value2="APAPA    /    $period 2026    /    PUBLIC SNAPSHOT"
 Paint "A$($n+1):F$($n+1)" $purple $cyan
 $s.Range("A$($n+1)").Font.Size=11
 Set-ReportLine ($n+2) 'DRAFT    /    No reviewer decision recorded' $orange $purple 10
 Set-ReportLine ($n+3) 'Captured 19 Dec 2026 at 08:49:31 WAT     /     Queue cutoff 17:00 WAT     /     Publication time unknown' $paper $purple 10
 $r=$n+4
 $line=$s.Range("A$r`:H$r")
 $line.Hyperlinks.Delete()
 $line.UnMerge()
 $line.Clear() | Out-Null
 Set-SummaryBlock "A$r`:D$r" 'Run ID   Public-Apapa-20261219T074931Z' $paper $purple 10
 foreach($i in 0..3){
  $cell=$s.Cells.Item($r,5+$i)
  $dest=@("'Reports'!A1","'Reports'!A25","'Reports'!A49","'Home'!A1")[$i]
  $label=@('Daily','Weekly','Monthly','Home')[$i]
  $null=$s.Hyperlinks.Add($cell,'',$dest,"Open $label",$label)
  $cell.HorizontalAlignment=-4108
  $cell.Interior.Color=if($i -eq $page){$violet}else{$purple}
  $cell.Font.Color=if($i -eq 3){$cyan}else{$white}
  $cell.Font.Bold=$true
 }
 $s.Range("A$($n+5)").RowHeight=7
 $s.Range("A$($n+18)").RowHeight=7
 $s.Range("A$n`:H$($n+23)").VerticalAlignment=-4108
 Set-ReportLine ($n+19) "Source appendix     /     $title     /     0$($page+1) of 03" $purple $white 10
 foreach($j in 20..23){
  $r=$n+$j
  $area=$s.Range("A$r`:H$r")
  $area.RowHeight=18
  $area.Font.Size=9
  $area.Font.Bold=$false
  $area.IndentLevel=1
  $area.ShrinkToFit=$true
 }
}
Set-ReportLine 7 'SHIPPING POSITION     /     Share of the 33 listed rows' $purple $white 11
$s.Range('A8:H13').UnMerge()
$s.Range('A8:H13').Clear() | Out-Null
foreach($i in 0..4){
 $r=$i+8
 $bg=if($i -eq 0){$paper}else{$white}
 Set-SummaryBlock "A$r`:B$r" @('Source list','Expected','Awaiting','Berthed','Departed','Total')[$i] $bg $purple 11
 foreach($col in 'C','D'){
  $value=if($i -eq 0){if($col -eq 'D'){'Source rows'}else{'Listed'}}else{
   $src=if($col -eq 'D'){'B'}else{'C'}
   "='Executive Summary'!$src$($r-1)"
  }
  Set-SummaryBlock "$col$r" $value $bg $purple 11
 }
 if($i -in 1..4){Set-ReportBar $r ('=C{0}/$F$13' -f $r) $status[$i-1]}
}
Set-SummaryBlock 'E8:H8' 'Share of listed rows' $paper $purple 11
# Preserve D13 and F13 for the existing dashboard and operator checks.
Set-SummaryBlock 'A13:C13' 'Total source rows' $cyan $purple 11
Set-SummaryBlock 'D13' '=SUM(D9:D12)' $cyan $purple 11
Set-SummaryBlock 'E13' 'Listed' $violet $white 11
Set-SummaryBlock 'F13' '=SUM(C9:C12)' $violet $white 11
Set-SummaryBlock 'G13:H13' '=TEXT(F13/D13,"0.0%")&" of source rows"' $violet $white 10
Set-ReportLine 14 'FOLLOW-UP     /     Queue and exceptions' $violet $white 11
Set-ReportLine 15 'Queue unavailable. The morning snapshot cannot establish the 17:00 WAT count.' $paper $purple 10
Set-ReportLine 16 'Check Expected rows 1 to 4 for possible overdue dates and row 5 for the capture date.' $white $purple 10
Set-ReportLine 17 'Excluded from the list     /     46 vacant labels     /     80 held     /     1 duplicate     /     1 unresolved link' $paper $purple 10
Set-ReportLine 18 'Rows can repeat a vessel. Event time zones are unknown and waiting limits are disabled.' $white $purple 10
Set-ReportLine 31 'DAILY COVERAGE     /     Shipping snapshots and the 17:00 queue' $purple $white 11
$s.Range('A32:H34').HorizontalAlignment=-4108
$s.Range('A32:H34').Font.Size=10
$s.Range('A34').Value2='Snapshot'
foreach($col in 2..8){$s.Cells.Item(34,$col).Value2='No capture'}
$s.Range('G34').Value2='08:49 WAT'
$s.Range('H33:H34').Value2='Not yet due'
Paint 'A32:H32' $paper
Paint 'A33:H33' $white
Paint 'A34:H34' $paper
Paint 'A32:A34' $purple $white
Paint 'G32' $violet $white
Paint 'G34' $cyan
$s.Range('G34').Font.Bold=$true
Set-ReportLine 35 'WEEKLY COMPARISON     /     Available observations' $violet $white 11
$s.Range('A36:H39').UnMerge()
$s.Range('A36:H39').Clear() | Out-Null
foreach($i in 0..3){
 $r=36+$i
 $bg=if($i -eq 0){$cyan}elseif($i%2){$paper}else{$white}
 Set-SummaryBlock "A$r`:D$r" @('Measure','Dates with a shipping snapshot','Dates with a verified queue count','Verified completed visits')[$i] $bg $purple 11
 Set-SummaryBlock "E$r`:F$r" @('14 to 20 Dec','1 of 7  (14.3%)','0 of 7','Unavailable')[$i] $bg $purple 11
 Set-SummaryBlock "G$r`:H$r" @('7 to 13 Dec','0 of 7','0 of 7','Unavailable')[$i] $bg $purple 11
}
Set-ReportLine 41 'Coverage uses all seven days. Sunday 20 December falls after the 19 December snapshot.' $paper $purple 11
Set-ReportLine 42 'The 33 listed rows support follow-up for that morning only. A weekly change cannot be calculated.' $white $purple 10
Set-ReportLine 55 'DECEMBER COVERAGE     /     As of 19 December 2026' $purple $white 11
$s.Range('A56:H63').UnMerge()
$s.Range('A56:H63').Clear() | Out-Null
Set-SummaryBlock 'A56:C56' '1 of 31 dates' $violet $white 15
Set-SummaryBlock 'A57:C57' '3.2% of the full calendar month' $violet $white 10
Set-SummaryBlock 'D56:F56' '56,340 MT' $cyan $purple 15
Set-SummaryBlock 'D57:F57' 'Listed expected imports' $cyan $purple 10
Set-SummaryBlock 'G56:H56' 'Unavailable' $paper $purple 13
Set-SummaryBlock 'G57:H57' 'Completed visits' $paper $purple 10
Set-ReportLine 58 'Without verified visit intervals, we cannot calculate turnaround times or their distribution.' $white $purple 10
Set-ReportLine 59 'EXPECTED IMPORTS     /     Share of 56,340 metric tonnes listed on 19 December' $purple $white 11
foreach($i in 0..2){
 $r=60+$i
 Set-SummaryBlock "A$r`:B$r" @('Gypsum','AGO','Bulk wheat')[$i] $white $purple 11
 Set-SummaryBlock "C$r`:D$r" @('=31340','=20000','=5000')[$i] $white $purple 11
 $s.Range("C$r").NumberFormat='#,##0" MT"'
 Set-ReportBar $r ('=C{0}/SUM($C$60:$C$62)' -f $r) @($violet,0xEB6325,$orange)[$i]
}
Set-ReportLine 63 'These listed quantities cannot establish monthly throughput. See CargoTotals for other groups.' $paper $purple 10
Set-ReportLine 64 'Excluded rows     /     46 vacant labels     /     80 held     /     1 duplicate     /     1 unresolved link' $white $purple 10
Set-ReportLine 65 'NEXT-DAY QUEUE     /     Forecast withheld' $violet $white 11
Set-ReportLine 66 'Prediction and accuracy are unavailable. Evaluation requires 56 verified daily queue counts.' $paper $purple 10
$s.Range('A1:H72').VerticalAlignment=-4108
$s.PageSetup.CenterHorizontally=$true

$s.PageSetup.Zoom=100
$s.ResetAllPageBreaks()
$null=$s.HPageBreaks.Add($s.Range('A25'))
$null=$s.HPageBreaks.Add($s.Range('A49'))
$x.CalculateFull()
if($s.Range('D13').Value2 -ne 161 -or $s.Range('F13').Value2 -ne 33){throw 'Report totals'}
