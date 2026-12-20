$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
if(Test-Path ./SHA256SUMS.txt){
 if((Get-FileHash Capture.csv).Hash -ne 'C8B00DF58511E1C24B7DE87E3CADA695FAD33B12996B2F276FB23A5DE11187EF'){throw 'Changed capture manifest'}
 foreach($run in 'Sample-Apapa-Synthetic01','Public-Apapa-20261219T074931Z'){
  $mode=$run.Split('-')[0]
  $base="$mode/Archive/$run"
  $entries=@(Import-Csv Capture.csv | Where-Object {$_.File.StartsWith("$mode\")})
  if(Compare-Object $entries (Import-Csv "$base/Manifest.csv") -Property File,Hash){throw 'Manifest mismatch'}
  foreach($entry in $entries){
   if($entry.File -eq 'Public\Archive\apapa-20261219T074931Z.html'){'Raw HTML excluded from distribution. Checking archived datasets only.';continue}
   foreach($file in $entry.File,"$base/$($entry.File)"){
    if((Get-FileHash -LiteralPath $file).Hash -ne $entry.Hash){throw "Changed $file"}
   }
  }
  if((Get-FileHash "$base/Register.xlsx").Hash -ne (Get-Content "$base/Register.sha256")){throw 'Changed register'}
 }
}else{& ./Archive.ps1}
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
try{
 foreach($mode in 'Sample','Public'){
  $dir=if($mode -eq 'Public'){"$pwd\Public\Archive\Public-Apapa-20261219T074931Z"}else{"$pwd\Sample\Archive\Sample-Apapa-Synthetic01"}
  $b=$x.Workbooks.Open("$dir\Register.xlsx",0,$true)
  if($b.Sheets.Count -ne 12 -or $b.Queries.Count){throw 'Snapshot structure'}
  $t=$b.Sheets.Item('Observations').ListObjects.Item(1)
  $v=$t.Range.Value2
  $calls=$b.Sheets.Item('Calls').ListObjects.Item(1)
  if($mode -eq 'Sample'){
   $a=$calls.Range.Value2
   if($a.GetLength(0) -ne 3 -or $a[2,1] -ne 'TEST-A' -or $a[3,1] -ne 'TEST-B' -or $a[2,3] -ne 'IMO-0012345' -or $a[2,3] -ne $a[3,3]){throw 'Repeat visit'}
   'Two distinct test visits passed'
  }else{
   if($v.GetLength(0) -ne 162 -or $calls.ListRows.Count -gt 0){throw 'Unexpected public rows or calls'}
   $raw=@(Import-Csv "$dir\Public\Incoming\Apapa\Berthed\input.csv")
   $vacant=@($raw | Where-Object VESSELNAME -eq VACANT).Count
   $derived=@(2..162 | Where-Object {$v[$_,3] -eq 'Berthed' -and $v[$_,11] -eq 'Vacancy'}).Count
   if($vacant -ne 46 -or $derived -ne $vacant){throw "Vacancies $derived / $vacant"}
   foreach($list in 'Expected','Awaiting','Berthed','Departed'){
    $records=@(Import-Csv "$dir\Public\Incoming\Apapa\$list\input.csv")
    $indexes=@(2..162 | Where-Object {$v[$_,3] -eq $list})
    if($indexes.Count -ne $records.Count){throw $list}
    $col=$t.ListColumns.Item('IMONUMBER').Index
    for($j=0;$j -lt $indexes.Count;$j++){
     $i=$indexes[$j]
     if($v[$i,8] -ne $j+1 -or [string]$v[$i,$col] -ne $records[$j].IMONUMBER){throw "Source mismatch $list $i"}
    }
   }
   '161 references passed. 46 vacancy labels reconstructed.'
   $c=$b.Sheets.Item('Candidates').UsedRange.Value2
   "$($c[2,1]) $($c[2,2]) $($c[2,4])"
  }
  $b.Close($false)
 }
}finally{$x.Quit()}
