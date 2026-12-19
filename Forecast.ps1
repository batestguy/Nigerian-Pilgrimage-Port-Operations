param([switch]$Check)
$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
function Set-Headers($sheet,$names){
 $i=0
 foreach($name in $names){$sheet.Cells.Item(3,(++$i)).Value2=$name}
 $sheet.Range('A3:L3').Interior.Color=0x623518
 $sheet.Range('A3:L3').Font.Color=0xffffff
}
function Assert-Cell($sheet,$address,$expected){
 $actual=$sheet.Range($address).Value2
 if("$actual" -ne "$expected"){throw "$address expected $expected got $actual"}
}
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
$x.Visible=$false
try{
 foreach($mode in 'Public','Sample'){
  $sample=$mode -eq 'Sample'
  $source="$pwd\$mode\Reports\December.xlsx"
  $hash=(Get-FileHash $source).Hash
  $path="$pwd\$mode\Reports\Queue-v1.xlsx"
  if($Check){
   $b=$x.Workbooks.Open($path,0,$true)
   $s=$b.Sheets.Item('Queue')
   $x.CalculateFull()
   Assert-Cell $s B62 $hash
   if($sample){
    Assert-Cell $s B1 'Previous day'
    Assert-Cell $s D1 65
    Assert-Cell $s F60 1
    Assert-Cell $s G60 4
    Assert-Cell $s E5 10
    Assert-Cell $s C46 51
    $before=$s.Range('C46:E59').Value2
    $s.Range('B59').Value2=200.0
    $after=$s.Range('C46:E59').Value2
    for($i=1;$i -le 14;$i++){foreach($j in 1..3){
     if($before[$i,$j] -ne $after[$i,$j]){throw 'Future leakage'}
    }}
    $s.Range('B4:B59').Value2=7.0
    Assert-Cell $s B1 'Previous day'
    Assert-Cell $s D1 7
    $null=$s.Range('B4').ClearContents()
    Assert-Cell $s B1 'Withheld'
    Assert-Cell $s D1 ''
    $s.Range('B4').Value2=0.0
    Assert-Cell $s I4 1
    $s.Range('A20').Value2=[double]$s.Range('A19').Value2
    Assert-Cell $s B1 'Withheld'
    $t=$b.Sheets.Item('Scenario')
    Assert-Cell $t F4 'Clear'
    $t.Range('D4').Value2=12.0
    Assert-Cell $t F5 'Overlap'
    Assert-Cell $t F6 'Unknown'
    Assert-Cell $t H4 10
    $t.Range('A7').Value2='Closure'
    $t.Range('B7').Value2='A'
    $t.Range('C7').Value2=13.0
    $t.Range('D7').Value2=15.0
    Assert-Cell $t F7 'Overlap'
   }else{
    Assert-Cell $s B1 'Withheld'
    Assert-Cell $s D1 ''
    Assert-Cell $s I60 0
   }
   $b.Close($false)
   if((Get-FileHash $source).Hash -ne $hash){throw 'Source changed'}
   "$mode checks passed"
   continue
  }
  if(Test-Path $path){Write-Output "Preserved $path";continue}
  $b=$x.Workbooks.Add(-4167)
  $s=$b.Sheets.Item(1)
  $s.Name='Queue'
  $s.Range('A1').Value2='Method'
  $s.Range('C1').Value2='Vessels'
  $s.Range('E1').Value2='Target date'
  $s.Range('A2').Value2=if($sample){'SYNTHETIC • Apapa • 17:00 WAT • invented daily counts for testing only'}else{'PUBLIC • Apapa • 17:00 WAT • one morning capture, no verified queue counts'}
  Set-Headers $s @('Date','Queue','Previous day','7-day mean','Smoothed','Error • day','Error • mean','Error • smooth','Valid day')
  $s.Range('A4').Formula='=DATE(2026,10,25)'
  $s.Range('A5:A59').FormulaR1C1='=R[-1]C+1'
  $s.Range('A4:A59').NumberFormat='yyyy-mm-dd'
  if($sample){
   $s.Range('B4:B59').Formula='=ROW()+6'
   foreach($row in 4..59){$s.Range("B$row").Value2=[double]($row+6)}
  }
  $s.Range('I4:I59').FormulaR1C1='=IFERROR(--AND(RC1=DATE(2026,10,25)+ROW()-4,ISNUMBER(RC2),RC2>=0,INT(RC2)=RC2),0)'
  $s.Range('I60').Formula='=SUM(I4:I59)'
  $s.Range('C5:C59').FormulaR1C1='=IF(R[-1]C9,R[-1]C2,"")'
  $s.Range('D11:D59').FormulaR1C1='=IF(SUM(R[-7]C9:R[-1]C9)=7,AVERAGE(R[-7]C2:R[-1]C2),"")'
  $s.Range('E5').Formula='=C5'
  $s.Range('E6:E59').FormulaR1C1='=IF(AND(R[-1]C9,ISNUMBER(R[-1]C)),0.3*R[-1]C2+0.7*R[-1]C,"")'
  $s.Range('F46:H59').FormulaR1C1='=IF(R60C9=56,ABS(RC2-RC[-3]),"")'
  $s.Range('A60').Value2='Mean abs. error'
  $s.Range('F60:H60').FormulaR1C1='=IF(R60C9=56,AVERAGE(R46C:R59C),"")'
  $s.Range('B1').Formula='=IF(I60<>56,"Withheld",IF(F60=MIN(F60:H60),"Previous day",IF(G60<=H60,"7-day mean","Smoothing")))'
  $s.Range('D1').Formula='=IF(I60=56,IF(B1="Previous day",B59,IF(B1="7-day mean",AVERAGE(B53:B59),0.3*B59+0.7*E59)),"")'
  $s.Range('F1').Formula='=A59+1'
  $s.Range('F1').NumberFormat='yyyy-mm-dd'
  $s.Range('A62').Value2='December SHA256'
  $s.Range('B62').Value2=$hash
  $s.Range('A63').Value2='Draft v1 • Errors in vessels, 6–19 Dec 2026 • smoothing factor 0.3 • no approved version'
  $s.Range('A:I').ColumnWidth=19
  $s.Range('C4:H60').NumberFormat='0.00'
  $s.Range('A46:I59').Interior.Color=0xF5F2DE
  if($sample){
   $t=$b.Sheets.Add([Type]::Missing,$s)
   $t.Name='Scenario'
   $t.Range('A1').Value2='SYNTHETIC • hours from midnight • change A:D for arrivals, departures and closures'
   $t.Range('A2').Value2='Use Visit or Closure. Touching endpoints are clear. Blank rows are unused.'
   Set-Headers $t @('Type','Berth','Start','End','Known','Conflict','Original start','Original end')
   foreach($r in 4..6){
    $t.Range("A$r").Value2='Visit'
    $t.Range("B$r").Value2='A'
   }
   $t.Range('C4').Value2=6.0
   $t.Range('D4').Value2=10.0
   $t.Range('C5').Value2=10.0
   $t.Range('D5').Value2=14.0
   $t.Range('C4:D6').Copy($t.Range('G4:H6'))
   $t.Range('E4:E53').FormulaR1C1='=--AND(OR(RC1="Visit",RC1="Closure"),LEN(TRIM(RC2))>0,COUNT(RC3:RC4)=2,RC4>RC3)'
   $t.Range('F4:F53').FormulaR1C1='=IF(COUNTA(RC1:RC4)=0,"",IF(RC5=0,"Unknown",IF(SUMPRODUCT((R4C2:R53C2=RC2)*(R4C5:R53C5=1)*(R4C3:R53C3<RC4)*(R4C4:R53C4>RC3))>1,"Overlap","Clear")))'
   $t.Range('A:H').ColumnWidth=18
   $t.Range('A4:D53').Interior.Color=0xD8F5FF
   $t.Range('F4:F53').FormatConditions.Add(1,3,'="Overlap"').Interior.Color=0xCCCCFF
  }else{$s.Protect()}
  $x.CalculateFull()
  $b.SaveAs($path,51)
  $b.Close($false)
 }
}finally{$x.Quit()}
