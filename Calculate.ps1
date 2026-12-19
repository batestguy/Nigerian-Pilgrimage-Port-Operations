$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
$x.ScreenUpdating=$false
try{
 foreach($mode in 'Sample','Public'){
  $run=if($mode -eq 'Public'){'Public-Apapa-20261219T074931Z'}else{'Sample-Apapa-Synthetic01'}
  $file="$pwd\$mode\Archive\$run\Register.xlsx"
  if((Get-FileHash $file).Hash -ne (Get-Content "$pwd\$mode\Archive\$run\Register.sha256")){throw 'Register changed'}
  $out="$pwd\$mode\Reports\December.xlsx"
  if(Test-Path $out){Write-Output "Existing $out skipped";continue}
  $null=New-Item -ItemType Directory -Force "$pwd\$mode\Reports"
  $hold="$pwd\$mode\Reports\Refresh.failed"
  if(Test-Path $hold){throw "Review prior failed refresh before retrying $mode"}
  Set-Content -LiteralPath $hold -Value "Incomplete build started $([datetimeoffset]::UtcNow.ToString('o'))"
  $book=$x.Workbooks.Add(-4167)
  $summary=$book.Sheets.Item(1)
  $summary.Name='Summary'
  $basis=if($mode -eq 'Public'){'19 Dec 2026 at 08:49:31 WAT | 17:00 cutoff | Archived snapshot'}else{'Synthetic visits only | Test clock | No public observations'}
  $banner="$mode | Apapa | December 2026 | $basis"
  $summary.Range('A1').Value2=$banner
  $summary.Range('A3').Value2='Listed rows by status after exclusions'
  $summary.Range('A4').Value2='Counts describe source rows. See Counts for holds, vacancies and duplicates.'
  $summary.Range('A14').Value2=if($mode -eq 'Public'){'Visit durations unavailable. One possible link needs review.'}else{'See Periods for weekly and monthly turnaround. No unberthing times are available.'}
  $summary.Range('A16').Value2='CargoTotals groups listed quantities by list, direction, commodity and unit. Do not add across lists.'
  $summary.Range('A18').Value2='Daily leaves unobserved dates blank. Latest shows the source row and exclusion.'
  foreach($name in 'Counts','Latest','Daily','CargoTotals','Visits','Periods'){
   "$mode $name"
   $s=$book.Sheets.Add([Type]::Missing,$book.Sheets.Item($book.Sheets.Count))
   $s.Name=$name
   $formula=(Get-Content Measures.pq -Raw).Replace('@MODE@',$mode).Replace('@FILE@',$file).Replace('@OUTPUT@',$name)
   $null=$book.Queries.Add($name,$formula)
   $t=$s.ListObjects.Add(0,('OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location='+$name+';Extended Properties=""'),$true,1,$s.Range('A3'))
   $t.Name="Data$name"
   $qt=$t.QueryTable
   $qt.CommandType=2
   $qt.CommandText="SELECT * FROM [$name]"
   $qt.BackgroundQuery=$false
   if(!$qt.Refresh($false)){throw "Failed query $mode $name"}
   $t.TableStyle='TableStyleMedium2'
   $null=$t.Range.Columns.AutoFit()
   $s.Range('A1').Value2=$banner
   $x.ActiveWindow.SplitRow=3
   $x.ActiveWindow.FreezePanes=$true
  }
  $cache=$book.PivotCaches().Create(1,'DataCounts')
  $pivot=$cache.CreatePivotTable($summary.Range('A6'),'StatusSummary')
  $pivot.PivotFields('ListName').Orientation=1
  $null=$pivot.AddDataField($pivot.PivotFields('Listed'),'Listed rows',-4157)
  $summary.Columns.Item(1).ColumnWidth=26
  $summary.Columns.Item(2).ColumnWidth=20
  foreach($sheet in $book.Sheets){
   $sheet.Range('A1:N1').Interior.Color=6042400
   $sheet.Range('A1:N1').Font.Color=16777215
   $sheet.Range('A1:N1').Font.Bold=$true
   $sheet.Rows.Item(1).RowHeight=24
  }
  $summary.Activate()
  $book.SaveAs($out,51)
  $book.Close($false)
  Remove-Item -LiteralPath $hold
 }
}finally{$x.Quit()}
