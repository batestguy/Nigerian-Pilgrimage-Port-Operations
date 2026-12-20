$ErrorActionPreference='Stop'
$work=Join-Path ([IO.Path]::GetTempPath()) "ApapaOps-$([guid]::NewGuid())"
$null=New-Item -ItemType Directory $work
function Assert-Stopped([scriptblock]$test,$match){
 try{& $test}catch{if($_.Exception.Message -match $match){return};throw}
 throw "Missing stop for $match"
}
try{
 foreach($file in 'Operator.ps1','Review.ps1','Capture.csv','Measures.pq'){
  Copy-Item "$PSScriptRoot\$file" $work
 }
 $op="$work\Operator.ps1"
 $source=Get-Content $op -Raw
 $dir="$work\Sample"
 $null=New-Item -ItemType Directory "$dir\Reports","$dir\Archive\Sample-Apapa-Synthetic01" -Force
 Copy-Item "$PSScriptRoot\Sample\Incoming" $dir -Recurse
 Copy-Item "$PSScriptRoot\Sample\Visits.csv" $dir
 Copy-Item "$PSScriptRoot\Sample\Archive\Sample-Apapa-Synthetic01\Register.xlsx" "$dir\Archive\Sample-Apapa-Synthetic01"
 Copy-Item "$PSScriptRoot\Sample\Reports\*.xlsx" "$dir\Reports"
 Assert-Stopped {& $op Sample Submit} 'Run Refresh'
 & $op Sample Refresh
 $pending=& $op Sample Submit
 $id=$pending.Run
 Assert-Stopped {& "$work\Review.ps1" Sample Decide -Run $id -Decision Approved -Reason 'test'} 'Use Operator'
 $null=& $op Sample Decide -Run $id -Decision 'Approved with note' -Reason 'Synthetic disposable exercise'
 $archive="$work\Reviews\Sample\$id\Final\December.xlsx"
 $hash=(Get-FileHash $archive).Hash
 & $op Sample Export -Run $id
 $state="$work\Operations\Sample"
 $pdf=Get-ChildItem "$state\*.pdf"
 $pdfHash=(Get-FileHash $pdf.FullName).Hash
 $text=pdftotext -layout $pdf.FullName - | Out-String
 $pages=@($text.Split([char]12) | Where-Object {$_.Trim()})
 if($LASTEXITCODE -ne 0 -or $pages.Count -ne 3){throw 'Expected three readable PDF pages'}
 foreach($page in $pages){
  if($page -notmatch 'FOR DEMONSTRATION ONLY' -or $page -notmatch 'Approved with note' -or $page -notmatch $id -or $page -notmatch 'Sample-Apapa-Synthetic01'){throw 'Missing sample or decision evidence on a PDF page'}
 }
 if(([regex]::Matches($text,'Approved with note')).Count -ne 3 -or $text -notmatch $id -or $text -match 'None recorded'){throw 'Decision label missing'}
 $lock=[IO.File]::Open("$work\Operations\Operator.lock",'Open','ReadWrite','None')
 try{Assert-Stopped {& $op Sample Export -Run $id} 'other running operations'}finally{$lock.Dispose()}
 $source.Replace('[IO.File]::Move($temp,$out)',"throw 'Interrupted export'") | Set-Content $op
 Assert-Stopped {& $op Sample Export -Run $id} 'Interrupted export'
 if(Get-ChildItem "$state\Staging"){throw 'Staging leak'}
 $source.Replace('Open-Office','Open-Office').Replace('$sheet.ExportAsFixedFormat(0,$temp)',"throw [UnauthorizedAccessException]::new('Access denied')") | Set-Content $op
 Assert-Stopped {& $op Sample Export -Run $id} 'Access denied'
 $source.Replace('TotalSeconds -ge 300','TotalSeconds -ge 0') | Set-Content $op
 Assert-Stopped {& $op Sample Refresh} 'timed out'
 Assert-Stopped {& $op Sample Export -Run $id} 'Incomplete refresh'
 $source | Set-Content $op
 Set-Content "$work\Measures.pq" 'error "Intentional query failure"'
 Assert-Stopped {& $op Sample Refresh} 'Stopped Refresh'
 Assert-Stopped {& $op Sample Export -Run $id} 'Incomplete refresh'
 Copy-Item "$PSScriptRoot\Measures.pq" "$work\Measures.pq" -Force
 & $op Sample Refresh
 Assert-Stopped {& $op Sample Export -Run $id} 'Different refresh'
 if((Get-FileHash $archive).Hash -ne $hash -or (Get-FileHash $pdf.FullName).Hash -ne $pdfHash -or @(Get-ChildItem "$state\*.pdf").Count -ne 1){throw 'Existing output changed'}
 'Synthetic approval, export and recovery checks passed'
}finally{
 if((Split-Path $work -Parent) -eq [IO.Path]::GetTempPath().TrimEnd('\') -and (Split-Path $work -Leaf) -match '^ApapaOps-[0-9a-f-]{36}$'){
  Remove-Item -LiteralPath $work -Recurse -Force
 }
}
