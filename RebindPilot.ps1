#requires -Version 7.0
$ErrorActionPreference='Stop'
. "$PSScriptRoot/ReportStamp.ps1"
if((Get-FileHash "$PSScriptRoot/Public/Reports/Public-Modern-17.xlsm").Hash -ne $publicTemplateHash){throw 'Unexpected public template'}
$x=New-Object -ComObject Excel.Application
try{
 $x.DisplayAlerts=$false
 $x.EnableEvents=$false
 $x.AutomationSecurity=3
 foreach($mode in 'Sample','Public'){
  $dir="$PSScriptRoot\$mode\Reports"
  $name="$mode-Operator-17.xlsm"
  $source=if($mode -eq 'Sample'){'Sample-Operator-v1.xlsm'}else{'Public-Modern-17.xlsm'}
  if(Test-Path "$dir\$name"){throw "Existing $name preserved. Use a fresh extraction."}
  $book=$x.Workbooks.Open("$dir\$source",0,$true)
  try{
   if(!$book.VBProject){throw 'Use an authorized Excel VBA build environment. No security settings were changed.'}
   $code=$book.VBProject.VBComponents.Item('modConfig').CodeModule
   foreach($i in 1..$code.CountOfLines){
    $line=$code.Lines($i,1)
    if($line -like 'Public Const PilotFolder *'){$code.ReplaceLine($i,"Public Const PilotFolder As String = `"$PSScriptRoot`"")}
    elseif($line -like 'Public Const PilotShell *'){$code.ReplaceLine($i,"Public Const PilotShell As String = `"$PSHOME\pwsh.exe`"")}
    elseif($line -like '*If ThisWorkbook.Name <>*'){$code.ReplaceLine($i,"    If ThisWorkbook.Name <> `"$name`" Or mode <> `"$mode`" Then Err.Raise 5, , `"Wrong operator workbook.`"")}
   }
   foreach($btn in $book.Sheets.Item('Home').Buttons()){
    $btn.OnAction="'$dir\$name'!"+$btn.OnAction.Split('!')[-1]
   }
   $book.SaveAs("$dir\$name",52)
   "Installed $name"
  }finally{$book.Close($false)}
 }
}finally{$x.Quit()}
