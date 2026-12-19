$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
$x.EnableEvents=$false
$x.ScreenUpdating=$false
try{
 foreach($mode in 'Sample','Public'){
  $null=& ./Review.ps1 $mode Inspect
  $dir="$pwd\$mode\Reports"
  $out="$dir\$mode-Operator-v1.xlsm"
  if(Test-Path $out){throw "Keep existing copy $out. Build in a clean folder."}
  $stamp=if($mode -eq 'Sample'){'20261219T154524834Z'}else{'20261219T154552225Z'}
  $source=Get-Item "$dir\$mode-Apapa-*-Draft-$stamp.xlsx"
  $book=$x.Workbooks.Open($source.FullName,0,$true)
  if(!$book.VBProject){throw 'VBA project access unavailable. Use the existing workbook or approved build environment.'}
  foreach($file in Get-ChildItem "$pwd\VBA\*.bas"){
   $module=$book.VBProject.VBComponents.Import($file.FullName)
   if($module.Name -ne $file.BaseName){throw 'Unexpected module'}
  }
  $code=$book.VBProject.VBComponents.Item('modConfig').CodeModule
  $code.InsertLines(2,"Public Const PilotFolder As String = `"$pwd`"`r`nPublic Const PilotShell As String = `"$PSHOME\pwsh.exe`"")
  $desk=$book.Sheets.Item('Home')
  $desk.Range('A27').Value2=$mode
  $desk.Range('B27').Value2='v1'
  $desk.Range('A18').Value2='Saved December snapshot. Refresh requires authorized macros. Leave security settings unchanged.'
  $desk.Range('A21:H21').Merge()
  $desk.Range('A21').Value2='Operator controls   /   Verify the mode and date before refreshing. A new refresh requires a new review.'
  $desk.Range('A21:H21').Interior.Color=0x4B3518
  $desk.Range('A21:H21').Font.Color=0xFFFFFF
  $desk.Range('A21:H21').Font.Bold=$true
  $labels='Refresh and validate','Submit for review','Decision history','Record decision','Preview draft','Export approved PDF'
  $actions='RefreshAndValidate','SubmitRun','ReviewHistory','RecordDecision','PreviewDraft','ExportApproved'
  foreach($i in 0..5){
   $area=$desk.Range(@('A22:D22','E22:H22','A23:D23','E23:H23','A24:D24','E24:H24')[$i])
   $btn=$desk.Buttons().Add($area.Left,$area.Top,$area.Width-3,$area.Height-2)
   $btn.Caption=$labels[$i]
   $btn.OnAction="'$mode-Operator-v1.xlsm'!$($actions[$i])"
  }
  $desk.Range('A25:H25').Merge()
  $desk.Range('A25').Value2='Keyboard access via Alt + F8. Select RefreshAndValidate first. History and decisions open in a console.'
  $desk.Activate()
  $book.SaveAs($out,52)
  $book.Close($false)
  "Built $out"
 }
}finally{$x.Quit()}
