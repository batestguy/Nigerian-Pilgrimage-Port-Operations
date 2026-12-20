$ErrorActionPreference='Stop'
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
try{
 foreach($mode in 'Public','Sample'){
  $b=$x.Workbooks.Open("$PSScriptRoot\$mode\Apapa.xlsx",0,$true)
  $s=$b.Worksheets.Item(1)
  $t=$s.ListObjects.Item(1)
  $v=$t.Range.Value2
  $expected=if($mode -eq 'Public'){'80,80,1,0'}else{'1,1,1,3'}
  $counts=foreach($status in 'Accepted','Quarantined','Duplicate','Confirmed empty'){
   @(2..$v.GetLength(0) | Where-Object {$v[$_,9] -eq $status}).Count
  }
  if(($counts -join ',') -ne $expected){throw "$mode counts"}
  "$mode counts passed"
  if($mode -eq 'Sample'){
   $q=$b.Queries.Item(1)
   $q.Formula=$q.Formula.Replace('D:\VBAPilgrimage',$PSScriptRoot)
   $q.Formula=$q.Formula.Replace('file = root & name','file = root & (if name="Awaiting" then "MissingTest" else name)').Replace('SHIP|IMONUMBER|TERMINAL','SHIP|IMONUMBER|MissingHeader')
   $null=$t.QueryTable.Refresh($false)
   $v=$t.Range.Value2
   $col=$t.ListColumns.Item("Disposition").Index
   2..$v.GetLength(0) | ForEach-Object {"$($v[$_,3]) $($v[$_,$col]) $($v[$_,($col+1)])"}
   if($v[2,$col] -ne 'FAILED' -or $v[3,$col] -ne 'FAILED' -or $v[4,$col] -ne 'Confirmed empty'){throw 'Failure handling'}
  }
  $b.Close($false)
 }
}finally{$x.Quit()}
