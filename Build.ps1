$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
try{
 foreach($mode in 'Sample','Public'){
  $path="$pwd\$mode\Apapa.xlsx"
  if(Test-Path $path){throw "Already exists $path"}
  $b=$x.Workbooks.Add(-4167)
  $s=$b.Worksheets.Item(1)
  $s.Name=$mode
  $q=(Get-Content Apapa.pq -Raw).Replace('@ROOT@',"$pwd").Replace('@MODE@',$mode)
  $null=$b.Queries.Add('Apapa',$q)
  $t=$s.ListObjects.Add(0,'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Apapa;Extended Properties=""',$true,1,$s.Range('A1'))
  $qt=$t.QueryTable
  $qt.CommandType=2
  $qt.CommandText='SELECT * FROM [Apapa]'
  $qt.BackgroundQuery=$false
  $null=$qt.Refresh($false)
  $t.TableStyle='TableStyleMedium2'
  $s.UsedRange.Columns.AutoFit() | Out-Null
  $x.ActiveWindow.SplitRow=1
  $x.ActiveWindow.FreezePanes=$true
  $values=$s.UsedRange.Value2
  $mode
  2..$values.GetLength(0) | ForEach-Object {"$($values[$_,3]) $($values[$_,9]) $($values[$_,10])"} | Group-Object | Select-Object Count,Name | Out-String
  $b.SaveAs($path,51)
  $b.Close($false)
 }
}finally{$x.Quit()}
