$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
function Write-Register($book,$name,$headers,$items){
 $sheet=$book.Sheets.Add([Type]::Missing,$book.Sheets.Item($book.Sheets.Count))
 $sheet.Name=$name
 $fields=$headers.Split(' ')
 $matrix=[object[,]]::new(($items.Count+1),$fields.Count)
 for($j=0;$j -lt $fields.Count;$j++){
  $matrix[0,$j]=$fields[$j]
  for($i=0;$i -lt $items.Count;$i++){
   $matrix[($i+1),$j]=[string]$items[$i][$j]
  }
 }
 $area=$sheet.Range('A1').Resize($items.Count+1,$fields.Count)
 $area.NumberFormat='@'
 $area.Value2=$matrix
 $table=$sheet.ListObjects.Add(1,$area,$null,1)
 $table.Name=$name
 $table.TableStyle='TableStyleMedium2'
 $null=$area.Columns.AutoFit()
 foreach($column in $area.Columns){if($column.ColumnWidth -gt 48){$column.ColumnWidth=48}}
 $sheet.Activate()
 $excel.ActiveWindow.SplitRow=1
 $excel.ActiveWindow.FreezePanes=$true
}
function New-Capture($mode){
 $start=[datetime]::UtcNow.ToString('o')
 $public=$mode -eq 'Public'
 $stamp=if($public){'20261219T074931Z'}else{'Synthetic01'}
 $run="$mode-Apapa-$stamp"
 $dest="$pwd\$mode\Archive\$run"
 $entries=@(Import-Csv Capture.csv | Where-Object {$_.File.StartsWith("$mode\")})
 if($entries.Count -ne 5){throw 'Incomplete capture manifest'}
 foreach($e in $entries){
  if((Get-FileHash -LiteralPath $e.File).Hash -ne $e.Hash){throw "Input changed $($e.File)"}
 }
 if(Test-Path $dest){
  $saved=@(Import-Csv "$dest\Manifest.csv")
  if($saved.Count -ne $entries.Count -or (Compare-Object $saved $entries -Property File,Hash)){throw 'Archived manifest mismatch'}
  foreach($e in $entries){
   if((Get-FileHash "$dest\$($e.File)").Hash -ne $e.Hash){throw 'Archive mismatch'}
  }
  if((Get-FileHash "$dest\Register.xlsx").Hash -ne (Get-Content "$dest\Register.sha256")){throw 'Register changed'}
  "Replay verified $run"
  return
 }
 $temp="$pwd\$mode\Archive\pending-$([guid]::NewGuid())"
 foreach($e in $entries){
  $target="$temp\$($e.File)"
  $null=New-Item -ItemType Directory -Force (Split-Path $target)
  Copy-Item -LiteralPath $e.File -Destination $target
  if((Get-FileHash $target).Hash -ne $e.Hash){throw 'Copy mismatch'}
 }
 $entries | Export-Csv "$temp\Manifest.csv"
 $book=$excel.Workbooks.Add(-4167)
 $sheet=$book.Sheets.Item(1)
 $sheet.Name='Observations'
 $query=(Get-Content Apapa.pq -Raw).Replace('@ROOT@',$temp).Replace('@MODE@',$mode)
 $null=$book.Queries.Add('Snapshot',$query)
 $t=$sheet.ListObjects.Add(0,'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Snapshot;Extended Properties=""',$true,1,$sheet.Range('A1'))
 $t.Name='Observations'
 $qt=$t.QueryTable
 $qt.CommandType=2
 $qt.CommandText='SELECT * FROM [Snapshot]'
 $null=$qt.Refresh($false)
 $v=$t.Range.Value2
 $t.Unlist()
 $book.Queries.Item(1).Delete()
 $range=$sheet.UsedRange
 $table=$sheet.ListObjects.Add(1,$range,$null,1)
 $table.Name='Observations'
 $table.TableStyle='TableStyleMedium2'
 $excel.ActiveWindow.SplitRow=1
 $excel.ActiveWindow.FreezePanes=$true
 $sources=@();$issues=@();$events=@();$cargo=@();$calls=@();$vessels=@();$locations=@();$candidates=@()
 $seen=@{};$locs=@{};$obs=@()
 $url=if($public){'https://shippos.nigerianports.gov.ng/'}else{'Synthetic'}
 foreach($entry in $entries){
  $path=$entry.File
  if($path -notlike '*.csv'){continue}
  $list=if($path -like '*Visits.csv'){'Visits'}else{Split-Path (Split-Path $path) -Leaf}
  $count=@(Import-Csv "$temp\$path").Count
  $sources+=,@("$run-$list",$run,'Apapa',$list,$url,$path,$stamp,'',$count,$entry.Hash)
 }
 $col=@{}
 for($j=1;$j -le $v.GetLength(1);$j++){$col[$v[1,$j]]=$j}
 for($i=2;$i -le $v.GetLength(0);$i++){
  $r=@{}
  foreach($k in $col.Keys){$r[$k]=$v[$i,$col[$k]]}
  if($r.Disposition -eq 'FAILED'){throw $r.Review}
  if($r.Disposition -eq 'Confirmed empty'){continue}
  $list=$r.ListName
  $id="$run-$list-$($r.SourceRow)"
  $imo=[string]$r.IMONUMBER
  $ship=$r.SHIP ?? $r.VESSELNAME
  $place=$r.BERTH ?? $r.TERMINAL ?? $r.LOCATION
  $type=if($r.BERTH){'Berth'}elseif($r.TERMINAL){'Terminal'}else{'Location'}
  $loc="$type-$place"
  if($place -and !$locs[$loc]){$locations+=,@($loc,'Apapa',$type,$place,'');$locs[$loc]=$true}
  if($r.Disposition -ne 'Accepted'){$issues+=,@("I$i",$run,$id,$r.Disposition,'Hold',$r.Review,'Open')}
  if($r.Kind -eq 'Vacancy' -or $r.Disposition -eq 'Duplicate'){continue}
  if($imo -match '^\d{7}$' -and !$seen["$imo|$ship"]){
   $vessels+=,@("IMO-$imo",$imo,$ship,'Reported')
   $seen["$imo|$ship"]=$true
  }
  $labels=@{Expected='ETA';Awaiting='ETA Arrival';Berthed='Berth ETD';Departed='ETD Departure'}[$list].Split(' ')
  for($j=0;$j -lt $labels.Count;$j++){
   $time=if($j){$r.SecondTime}else{$r.FirstTime}
   $date=if($null -ne $time){[datetime]::FromOADate($time).ToString('yyyy-MM-dd HH:mm')}
   $kind=if($labels[$j] -in 'ETA','ETD'){'Estimate'}else{'Reported actual'}
   $events+=,@($id,'',$labels[$j],$place,$kind,$date,'Minute','Unknown',$r.Disposition)
  }
  if($list -ne 'Berthed'){
   $direction=if($list -eq 'Departed'){'Export'}else{'Import'}
   $cargo+=,@($id,'',$direction,($r.CARGO ?? $r['CARGO(EXPORT)']),($r['TONNAGE(IMPORT)'] ?? $r['TONNAGE(EXPORT)']),$r.Amount,$r.Unit,$r.Disposition)
  }
  if($imo -match '^\d{7}$'){
   $obs+=[pscustomobject]@{Id=$id;IMO=$imo;List=$list;Berth=$r.BERTH;State=$r.Disposition;Time=if($list -in 'Awaiting','Departed'){$r.SecondTime}else{$r.FirstTime}}
  }
 }

 $order=@('Expected','Awaiting','Berthed','Departed')
 foreach($a in $obs){
  foreach($b in $obs){
   if($a.IMO -ne $b.IMO -or $order.IndexOf($a.List) -ge $order.IndexOf($b.List)){continue}
   $reason=if($a.State -ne 'Accepted' -or $b.State -ne 'Accepted'){'Held for source checks'}
    elseif($a.Berth -and $b.Berth -and $a.Berth -ne $b.Berth){'Different berths'}
    elseif(!$a.Time -or !$b.Time -or $a.Time -gt $b.Time){'Check chronology'}
    elseif(!$a.Berth -or !$b.Berth){'Location unconfirmed'}else{'Possible match'}
   $candidates+=,@($a.Id,$b.Id,$a.IMO,$reason,'Review required')
  }
 }
 if(!$public){
  foreach($row in Import-Csv "$temp\Sample\Visits.csv"){
   $ref=$row.Visit
   if(!$ref -or $ref -in ($calls | ForEach-Object {$_[0]})){throw 'Invalid test visit'}
   $calls+=,@($ref,'Apapa',"IMO-$($row.IMO)",'','Explicit synthetic visit','Test only')
   foreach($label in 'Arrival','Departure'){
    $events+=,@("$run-Visits-$($calls.Count)",$ref,$label,$row.Berth,'Synthetic',$row.$label,'Minute','Test clock','Test only')
   }
  }
 }
 $null=$sheet.UsedRange.Columns.AutoFit()
 Write-Register $book Sources 'SourceID RunID Port ListName URL File CaptureUTC PublishedUTC Rows SHA256' $sources
 Write-Register $book Vessels 'VesselID IMO ReportedName Status' $vessels
 Write-Register $book Locations 'LocationID Parent Type SourceLabel ApprovedAlias' $locations
 Write-Register $book Calls 'CallID Port VesselID Rotation Basis Review' $calls
 Write-Register $book Candidates 'Earlier Later IMO Evidence Status' $candidates
 Write-Register $book Events 'Observation CallID Event Location Kind LocalTime Precision Zone Status' $events
 Write-Register $book Cargo 'Observation CallID Direction Commodity RawQuantity Amount Unit Status' $cargo
 Write-Register $book Issues 'IssueID RunID Observation Rule Severity Evidence Status' $issues
 Write-Register $book Decisions 'Target Reviewer Time Previous NewStatus Rationale' @()
 Write-Register $book Settings 'Name Scope Value Unit Effective Approver' @(, @('Automatic match','Apapa','Explicit verified visit only','Rule',$stamp,'Pilot'))
 Write-Register $book Runs 'RunID Mode Operator StartUTC EndUTC Version Outcome PreviousApproved' @(, @($run,$mode,$env:USERNAME,$start,[datetime]::UtcNow.ToString('o'),'2.0','Draft',''))
 $sheet.Activate()
 $book.SaveAs("$temp\Register.xlsx",51)
 $book.Close($false)
 (Get-FileHash "$temp\Register.xlsx").Hash | Set-Content "$temp\Register.sha256"
 [IO.Directory]::Move($temp,$dest)
 "$run calls=$($calls.Count) candidates=$($candidates.Count) events=$($events.Count)"
}
$excel=New-Object -ComObject Excel.Application
$excel.DisplayAlerts=$false
try{
 foreach($mode in 'Sample','Public'){New-Capture $mode}
}finally{$excel.Quit()}
