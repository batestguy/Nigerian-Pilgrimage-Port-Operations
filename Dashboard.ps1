param([ValidateSet('Sample','Public','Both')]$Mode='Both')
$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
. ./ReportPages.ps1
$nav='Home','Executive Summary','Vessel Schedule','Berth Monitor','Cargo Analysis','Performance','Exceptions','Reports'
$navy=0x4B3518
$teal=0x6B7900
$mist=0xF5F2E9
$white=0xFFFFFF
function Set-Band($tab,$address,$caption,$fill=$mist,$ink=$navy,$size=11){
 $cell=$tab.Range($address)
 $cell.Merge()
 $cell.Value2=[string]$caption
 $cell.Interior.Color=$fill
 $cell.Font.Color=$ink
 $cell.Font.Size=$size
 $cell.Font.Bold=($size -ge 12)
 $cell.IndentLevel=1
}
function Set-Jump($tab,$address,$caption,$dest){
 Set-Band $tab $address $caption $teal $white 12
 $c=$tab.Range($address)
 $null=$tab.Hyperlinks.Add($c.Cells.Item(1,1),'',"'$dest'!A1",$caption,$caption)
 $c.Font.Color=$white
 $c.Font.Bold=$true
}
function Set-Grid($tab,$headers,$data,$widths){
 if(!$data.Count){Set-Band $tab 'A8:H8' 'No records in this capture.';return}
 $n=$data.Count
 $m=$headers.Count
 $matrix=[object[,]]::new(($n+1),$m)
 for($j=0;$j -lt $m;$j++){
  $matrix[0,$j]=$headers[$j]
  $tab.Columns.Item(($j+1)).ColumnWidth=$widths[$j]
  for($i=0;$i -lt $n;$i++){
   $val=$data[$i][$j]
   if($val -is [string] -and $val -match '^[=+@-]'){$val="'$val"}
   $matrix[($i+1),$j]=$val
  }
 }
 $area=$tab.Range('A7').Resize(($n+1),$m)
 $area.RowHeight=28
 $area.WrapText=$true
 $null=$area.GetType().InvokeMember("Value2",[Reflection.BindingFlags]::SetProperty,$null,$area,(,$matrix))
 $tbl=$tab.ListObjects.Add(1,$area,$null,1)
 $tbl.TableStyle='TableStyleLight9'
 $tbl.HeaderRowRange.Interior.Color=$navy
 $tbl.HeaderRowRange.Font.Color=$white
 $tbl.HeaderRowRange.Font.Bold=$true
 $tbl.DataBodyRange.Rows.AutoFit() | Out-Null
 $tab.Range('A5').Formula='=IF(SUBTOTAL(103,A8:A'+($n+7)+')=0,"No matches",SUBTOTAL(103,A8:A'+($n+7)+')&" visible")'
 $tab.Activate()
 $x.ActiveWindow.SplitRow=7
 $x.ActiveWindow.FreezePanes=$true
}
function Get-GridRows($values){
 for($i=2;$i -le $values.GetLength(0);$i++){
  $line=foreach($j in 1..$values.GetLength(1)){,$values[$i,$j]}
  ,$line
 }
}
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
$x.ScreenUpdating=$false
try{
 foreach($kind in 'Sample','Public'){
  if($Mode -ne 'Both' -and $kind -ne $Mode){continue}
  $sample=$kind -eq 'Sample'
  $run=if($sample){'Sample-Apapa-Synthetic01'}else{'Public-Apapa-20261219T074931Z'}
  $dir="$pwd\$kind\Reports"
  $label=if($sample){'SAMPLE — FOR DEMONSTRATION ONLY'}else{'PUBLIC  /  ARCHIVED SNAPSHOT'}
  $clock=if($sample){'Artificial clock  •  No live capture'}else{'19 Dec 2026  /  08:49:31 WAT'}
  $check=& ./Review.ps1 $kind Inspect
  $key=[datetime]::UtcNow.ToString('yyyyMMddTHHmmssfffZ')
  $base="$dir\$kind-Apapa-2026-12-$run-Draft-$key"
  $inputBook=$x.Workbooks.Open("$dir\December.xlsx",0,$true)
  $values=@{}
  foreach($name in 'Counts','Latest','CargoTotals','Visits','Periods'){
   $values[$name]=$inputBook.Sheets.Item($name).ListObjects.Item(1).Range.Value2
  }
  $inputBook.Close($false)
  $raw=@{}
  foreach($list in 'Expected','Awaiting','Berthed','Departed'){
   $raw[$list]=@(Import-Csv "$pwd\$kind\Incoming\Apapa\$list\input.csv")
  }
  $schedule=@();$berths=@();$issues=@()
  foreach($r in (Get-GridRows $values.Latest)){
   $list=$r[0]
   $src=$raw[$list][([int]$r[1]-1)]
   $ship=$src.SHIP ?? $src.VESSELNAME
   $place=$src.BERTH ?? $src.TERMINAL ?? $src.LOCATION
   $one=$src.'EXPECTEDTIME(ETA)' ?? $src.BERTHDATE ?? $src.ETD
   $two=$src.DATEOFARRIVAL ?? $src.DEPARTUREDATE
   if($list -eq 'Berthed'){$two=$src.ETD}
   $line=@($list,$r[1],$ship,$place,$r[2],$one,$two,$r[10])
   $schedule+=,$line
   if($list -in 'Awaiting','Berthed'){$berths+=,$line}
   if($r[2] -ne 'Listed row' -and $r[2] -ne 'Vacant label'){
    $issues+=,@($list,$r[1],$ship,$r[2],$r[3],$r[10])
   }
  }
  $b=$x.Workbooks.Add(-4167)
  $tabs=@{}
  foreach($name in $nav){
   $s=if($name -eq 'Home'){$b.Sheets.Item(1)}else{$b.Sheets.Add([Type]::Missing,$b.Sheets.Item($b.Sheets.Count))}
   $s.Name=$name
   $tabs[$name]=$s
   $s.Activate()
   $x.ActiveWindow.DisplayGridlines=$false
   $x.ActiveWindow.Zoom=85
   $canvas=$s.Range('A1:H72')
   $canvas.ColumnWidth=15
   $canvas.RowHeight=24
   $canvas.Font.Name='Calibri'
   $canvas.Font.Color=$navy
   $canvas.VerticalAlignment=-4108
   $s.Tab.Color=$teal
   if($name -eq 'Reports'){continue}
   Set-Band $s 'A1:H1' "$label    /    APAPA    /    DEC 2026    /    DRAFT" $navy $white 12
   Set-Band $s 'A2:F2' $name $navy $white 18
   $s.Rows.Item(2).RowHeight=38
   Set-Jump $s 'G2:H2' $(if($name -eq 'Home'){'View reports'}else{'Return home'}) $(if($name -eq 'Home'){'Reports'}else{'Home'})
   Set-Band $s 'A3:H3' "$clock    •    $run    •    Unapproved" $mist
  }
  $s=$tabs.Home
  Set-Band $s 'A5:H5' 'Operations desk    /    Apapa' $white $navy 18
  $descriptions='Reconcile all four lists and exclusions','Find a vessel and trace its source row','Inspect reported activity by location','Filter by direction, commodity and unit','Check visit duration and forecast evidence','Review held records and draft a response','Preview daily, weekly and monthly pages'
  foreach($i in 1..7){
   $row=6+$i
   Set-Jump $s "A$row:C$row" $nav[$i] $nav[$i]
   Set-Band $s "D$row:H$row" $descriptions[($i-1)]
   $s.Rows.Item($row).RowHeight=33
  }
  Set-Band $s 'A15:H15' 'Source checks    /    Offline copy' $navy $white 12
  Set-Band $s 'A16:H16' "Verified $key UTC   •   Four input lists and both report files matched the pilot."
  Set-Band $s 'A17:H17' "Source folder    /    $kind\Incoming\Apapa       •       Output    /    $kind\Reports"
  Set-Band $s 'A18:H18' 'Refresh from the project folder with ./Dashboard.ps1. A failed build leaves this copy unchanged.'
  Set-Band $s 'A19:H19' 'Use Ctrl + Page Down to move through sheets. Press Alt + Down Arrow in a table header to filter.'
  Set-Band $s 'A20:H20' 'Historical draft only. Source publication time is unknown. Check the review history before use.' 0xDDF1FF
  $s=$tabs['Executive Summary']
  $counts=@(Get-GridRows $values.Counts)
  Set-Grid $s @('List','Source rows','Listed','Vacant','Held','Duplicates','Link review') $counts @(18,17,14,14,14,16,17)
  $s.Range('A12').Value2='Visible total'
  $s.Range('B12:G12').FormulaR1C1='=SUBTOTAL(109,R8C:R11C)'
  $s.Range('A12:G12').Font.Bold=$true
  $s.Range('A12:G12').Interior.Color=$mist
  Set-Band $s 'A14:H14' 'Visible selection' $teal $white 12
  $s.Range('A15:H15').Merge()
  $s.Range('A15').Formula='=IF(B12=0,"No matching source rows",C12&" listed rows out of "&B12&" source rows. "&D12&" vacant labels and "&SUM(E12:G12)&" other exclusions.")'
  Set-Band $s 'A17:H17' $(if($sample){'Artificial schedule only. Three other lists were confirmed empty.'}else{'Only 19 December was captured. The other 30 dates are unavailable. No trend can be inferred.'})
  Set-Band $s 'A18:H18' 'Rows may describe the same ship. Queue size and unique vessel counts are unavailable.'
  Set-Jump $s 'A20:C20' 'Inspect source rows' 'Vessel Schedule'
  Set-Jump $s 'E20:H20' 'Review exclusions' 'Exceptions'
  foreach($name in 'Vessel Schedule','Berth Monitor'){
   $s=$tabs[$name]
   Set-Band $s 'A4:H4' 'Raw clocks, zone unknown    /    Expected and awaiting • ETA then arrival    /    Berthed • berth then ETD    /    Departed • ETD then departure'
   Set-Band $s 'B5:H5' 'Filter by list and location. Unknown intervals cannot establish berth conflicts or queue length.'
   $items=if($name -eq 'Vessel Schedule'){,$schedule}else{,$berths}
   Set-Grid $s @('List','Row','Vessel','Location','Treatment','First event','Second event','Source reference') $items @(17,10,24,22,20,28,28,45)
  }
  $s=$tabs['Cargo Analysis']
  Set-Band $s 'A4:H4' 'Listed quantities only. Separate units and lists. Blank amounts are excluded from calculation.'
  Set-Grid $s @('List','Direction','Commodity','Unit','Treatment','Lines','Listed amount') @(Get-GridRows $values.CargoTotals) @(17,17,29,12,24,12,19)
  $s.Range('G8:G500').NumberFormat='#,##0.00'
  Set-Band $s 'B5:H5' 'Choose one list, direction and unit before comparing commodities. No throughput is inferred.'
  $s=$tabs.Performance
  if(!$sample){Set-Band $s 'A5:H5' 'No verified visit boundaries. Turnaround and berth duration are unavailable.' $teal $white 12}
  if($sample){
   Set-Grid $s @('Visit','Arrival','Departure','Hours','To berth','Alongside','Week of','Month','Evidence') @(Get-GridRows $values.Visits) @(16,22,22,12,14,15,17,14,28)
   Set-Band $s 'B5:H5' 'Full sample    /    26 and 28 hours    /    December median 27 hours'
  }
  Set-Band $s 'A12:H12' $(if($sample){'Test series    /    Previous day won with mean absolute error of 1 vessel over 14 days.'}else{'Forecast withheld. No verified daily queue counts in the required 56-day window.'})
  Set-Band $s 'A14:H14' $(if($sample){'Open Queue-v1.xlsx → Scenario in a separate copy to vary arrivals, departures or berth closures.'}else{'No complete public berth intervals. A missing conflict assessment does not mean a berth is free.'})
  $s=$tabs.Exceptions
  Set-Band $s 'A4:H4' 'Review worksheet only. Record decisions with Review.ps1. A note cannot override failed checks.' 0xDDF1FF
  Set-Band $s 'B5:H5' 'Excluded records by list and source row. Vacant labels are counted separately.'
  Set-Grid $s @('List','Row','Vessel','Treatment','Review evidence','Source reference') $issues @(16,10,22,19,39,45)
  $at=$issues.Count+10
  Set-Band $s "A$at:H$at" 'Draft review    /    Working notes only' $navy $white 12
  foreach($field in 'Reviewer','Proposal','Reason'){
   $at++
   $s.Range("A$at").Value2=$field
   Set-Band $s "B$at:F$at" ''
   if($field -eq 'Proposal'){$s.Range("B$at").Validation.Add(3,1,1,'Approved,Approved with note,Rejected')}
  }
  Set-ReportPages $tabs.Reports $kind $run
  $tabs.Home.Activate()
  $x.CalculateFull()
  $null=& ./Review.ps1 $kind Inspect
  $b.SaveAs("$base.xlsx",51)
  $tabs.Reports.ExportAsFixedFormat(0,"$base.pdf")
  $b.Close($false)
  "Created $base"
 }
}finally{$x.Quit()}
