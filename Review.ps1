param(
 [ValidateSet('Public','Sample')][string]$Mode='Public',
 [ValidateSet('Inspect','Submit','Decide','History')][string]$Action='Inspect',
 [guid]$Run,
 [ValidateSet('Approved','Approved with note','Rejected')][string]$Decision,
 [string]$Reason,
 [IO.FileStream]$OperationLock
)
$ErrorActionPreference='Stop'
Set-StrictMode -Version Latest
$Mode=if($Mode -eq 'Public'){'Public'}else{'Sample'}
$identity=[Security.Principal.WindowsIdentity]::GetCurrent()
$root=Join-Path $PSScriptRoot "Reviews\$Mode"
$report=Join-Path $PSScriptRoot "$Mode\Reports"
$expected=if($Mode -eq 'Public'){
 @('6BF15DE126F0DD1B3BC23704D730E4BF7EF037D3DE4CBD1CC596CC8F985DE22F','BA21754D806D12AD32C2C1D2B887A59904943BBC04A048794DD251138B82AE00')
}else{
 @('314EA416B50BC1B9AE855B2BCAB978EB29921EE49211D61DDE14AC290783537E','A606FCD873403A92EAC001CBCF3D5ECBC687E55B0E5C9D3C69F332B26CF7EC69')
}
function Test-PackageFiles($folder){
 $i=0
 foreach($name in 'December.xlsx','Queue-v1.xlsx'){
  if((Get-FileHash -LiteralPath (Join-Path $folder $name)).Hash -ne $expected[$i]){
   throw "Blocked. $name differs from the validated pilot."
  }
  $i++
 }
}
function Get-PilotStatus {
 if(Test-Path -LiteralPath "$report\Refresh.failed"){throw 'Blocked. Failed refresh. Investigate and revalidate before review.'}
 $manifest=Join-Path $PSScriptRoot Capture.csv
 if((Get-FileHash $manifest).Hash -ne 'C8B00DF58511E1C24B7DE87E3CADA695FAD33B12996B2F276FB23A5DE11187EF'){throw 'Blocked. Capture manifest changed.'}
 $inputs=Import-Csv $manifest | Where-Object { $_.File.StartsWith("$Mode\Incoming\") -or ($Mode -eq 'Sample' -and $_.File -eq 'Sample\Visits.csv') }
 if(@($inputs | Where-Object File -Like '*\Incoming\*').Count -ne 4){throw 'Four source lists required'}
 foreach($item in $inputs){
  if((Get-FileHash -LiteralPath (Join-Path $PSScriptRoot $item.File)).Hash -ne $item.Hash){throw "Blocked. Changed input $($item.File)"}
 }
 Test-PackageFiles $report
 $age=$null
 $hold=''
 $flags='Synthetic only. No operational use.'
 if($Mode -eq 'Public'){
  $age=([datetimeoffset]::UtcNow-[datetimeoffset]'2026-12-19T07:49:31Z').TotalHours
  if($age -lt 0 -or $age -gt 24){$hold='Current reporting blocked. Refresh required.'}
  $flags='Verify possible overdue estimates in Expected rows 1-4 dated before capture day and row 5 dated on capture day. Clock zones unknown. Exclude held times, ambiguous quantities and unresolved links. No visit or queue claims.'
 }
 [pscustomobject]@{Mode=$Mode;Scope='Apapa December 2026 fixed draft v1';CaptureAgeHours=$age;SourcePublicationAge='Unknown';WaitThreshold='Disabled';Warnings=$flags;Hold=$hold;Hashes=$expected}
}
if($Action -eq 'Inspect'){Get-PilotStatus;return}
if($Action -in 'Submit','Decide' -and (Test-Path "$PSScriptRoot\Operator.ps1")){
 if(!$OperationLock -or !$OperationLock.CanWrite -or $OperationLock.Name -ne "$PSScriptRoot\Operations\Operator.lock"){
  throw 'Use Operator.ps1 for Stage 7 submissions and decisions.'
 }
}
if($Action -eq 'History' -and !(Test-Path $root)){return}
$null=New-Item -ItemType Directory -Force -Path $root
$acl=Get-Acl $root
if(!$acl.AreAccessRulesProtected){
 if(Get-ChildItem -LiteralPath $root -Force){throw 'Review folder permissions changed'}
 $acl.SetAccessRuleProtection($true,$false)
 $acl.SetAccessRule([Security.AccessControl.FileSystemAccessRule]::new($identity.User,'FullControl','ContainerInherit,ObjectInherit','None','Allow'))
 Set-Acl -LiteralPath $root -AclObject $acl
}
$acl=Get-Acl $root
if(!$acl.AreAccessRulesProtected -or ($acl.GetAccessRules($true,$true,[Security.Principal.SecurityIdentifier]) | Where-Object {$_.IdentityReference -ne $identity.User})){throw 'Restricted review folder required'}
if($Action -eq 'History'){
 Get-ChildItem $root -Directory | Where-Object Name -NotLike '*.tmp' | ForEach-Object {
  Get-ChildItem $_.FullName -Filter '*.json' -File -Recurse | ForEach-Object {Get-Content $_.FullName -Raw | ConvertFrom-Json}
 } | Sort-Object UTC
 return
}
$status='Pending review'
if($Action -eq 'Submit'){
 $Run=[guid]::NewGuid()
 $Reason='Validated fixed pilot submitted'
}else{
 if(!$Run -or !$Decision -or [string]::IsNullOrWhiteSpace($Reason)){throw 'Run, decision and reason required'}
 $status=$Decision
}
$folder=Join-Path $root "$Run"
$stage=Join-Path $root "$([guid]::NewGuid()).tmp"
$target=$folder
if($Action -eq 'Decide'){
 $pending=Get-Content "$folder\Pending.json" -Raw | ConvertFrom-Json
 if($pending.Run -ne "$Run" -or $pending.Mode -ne $Mode -or $pending.Status -ne 'Pending review'){throw 'Invalid submission'}
 $target="$folder\Final"
 if(Test-Path $target){throw 'Already decided. Submit a new run.'}
}
$info=if($status -eq 'Rejected'){$pending.Validation}else{Get-PilotStatus}
if($status -ne 'Rejected' -and $info.Hold){throw $info.Hold}
$null=New-Item -ItemType Directory $stage
if($status -like 'Approved*'){
 if(($pending.Validation.Hashes -join ',') -ne ($expected -join ',')){throw 'Revision requires new submission'}
 foreach($name in 'December.xlsx','Queue-v1.xlsx'){Copy-Item -LiteralPath "$report\$name" -Destination $stage}
 Test-PackageFiles $stage
}
$record=[pscustomobject]@{Run="$Run";Mode=$Mode;Status=$status;Reviewer=$identity.Name;UTC=[datetimeoffset]::UtcNow.ToString('o');Reason=$Reason;Validation=$info}
$file=if($Action -eq 'Submit'){'Pending.json'}else{'Decision.json'}
$record | ConvertTo-Json -Depth 5 | Set-Content "$stage\$file"
if($OperationLock -and $Action -eq 'Submit'){
 [IO.File]::Copy("$PSScriptRoot\Operations\$Mode\Validated.json","$stage\Proof.txt")
}
[IO.Directory]::Move($stage,$target)
$record
