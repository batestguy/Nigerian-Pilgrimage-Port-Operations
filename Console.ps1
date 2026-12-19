param([ValidateSet('Sample','Public')]$Mode,[ValidateSet('Refresh','Submit','History','Decide','Export')]$Action)
$ErrorActionPreference='Stop'
try{
 Write-Host "Apapa | $Mode | $Action"
 & "$PSScriptRoot\Operator.ps1" $Mode $Action | Format-List | Out-Host
 $code=0
}catch{
 Write-Host $_.Exception.Message -ForegroundColor Yellow
 $code=1
}
$null=Read-Host 'Press Enter to return to Excel'
exit $code
