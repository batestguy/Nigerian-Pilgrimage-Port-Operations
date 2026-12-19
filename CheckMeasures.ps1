$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$x=New-Object -ComObject Excel.Application
try{
 foreach($mode in 'Sample','Public'){
  $book=$x.Workbooks.Open("$pwd\$mode\Reports\December.xlsx",0,$true)
  $counts=$book.Sheets.Item('Counts').UsedRange.Value2
  $daily=$book.Sheets.Item('Daily').UsedRange.Value2
  $period=$book.Sheets.Item('Periods').UsedRange.Value2
  $visit=$book.Sheets.Item('Visits').UsedRange.Value2
  $cargo=$book.Sheets.Item('CargoTotals').UsedRange.Value2
  $pivot=$book.Sheets.Item('Summary').Range('B11').Value2
  foreach($i in 4..7){
   $sum=0
   foreach($j in 3..7){$sum+=$counts[$i,$j]}
   if($sum -ne $counts[$i,2]){throw "Row reconciliation $mode $i"}
  }
  if($mode -eq 'Public'){
   if($pivot -ne 33 -or $counts[6,4] -ne 46 -or $counts[6,7] -ne 1){throw 'Status exclusions'}
   foreach($i in 4..34){
    if($i -eq 22){
     if($daily[$i,3] -ne '08:49:31' -or $daily[$i,4] -ne 161 -or $daily[$i,5] -ne 33){throw 'Snapshot'}
    }elseif($daily[$i,2] -ne 'Unavailable' -or $null -ne $daily[$i,4]){throw 'Missing day'}
   }
   if($null -ne $visit[4,4] -or $null -ne $period[4,3]){throw 'Unsupported public result'}
   $mt=0
   foreach($i in 4..$cargo.GetLength(0)){
    if($cargo[$i,5] -ne 'Listed' -and $null -ne $cargo[$i,7]){throw 'Excluded cargo'}
    if($cargo[$i,1] -eq 'Expected' -and $cargo[$i,4] -eq 'MT'){$mt+=$cargo[$i,7]}
   }
   if($mt -ne 56340){throw "Expected tonnes $mt"}
  }else{
   if($pivot -ne 1 -or $visit[4,4] -ne 26 -or $visit[5,4] -ne 28 -or $null -ne $visit[4,6]){throw 'Visit boundaries'}
   if($period[4,1] -ne '2026-11-30' -or $period[5,1] -ne '2026-12-07' -or $period[4,3] -ne 1 -or $period[5,3] -ne 1 -or $period[6,3] -ne 2 -or $period[6,4] -ne 27){throw 'Period totals'}
  }
  "$mode measures passed"
  $book.Close($false)
 }
}finally{$x.Quit()}
