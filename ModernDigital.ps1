param([string][ValidatePattern('^\d{2}$')]$Version='08')
$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$dir="$pwd\Public\Reports"
$name="Public-Modern-$Version.xlsm"
if(Test-Path "$dir\$name"){throw 'Use a fresh version for this design.'}
$purple=0x4C1423
$violet=0xFF3B6C
$cyan=0xFFD400
$orange=0x0095FF
$paper=0xFFF1F5
$white=0xFFFFFF
$status=0xEB6325,$orange,0x8525F7,$violet
$keys='Home','Executive','Vessel','Berth','Cargo','Performance','Exceptions','Reports'
$photos=@{}
foreach($entry in (Import-Csv -LiteralPath Photos/Executive.csv,Photos/Cargo.csv)){
 if($entry.File -notmatch '^[a-z]+[12]\.jpg$' -or !$entry.Author -or !$entry.License -or $entry.Source -notlike 'https://*'){throw "Check credit $($entry.File)"}
 $photos.Add($entry.File,$entry)
}
if($photos.Count -ne 14){throw 'Expected 14 additional photos'}
function Paint($addr,$fill,$ink=$purple){
 $range=$s.Range($addr)
 $range.Interior.Color=$fill
 $range.Font.Color=$ink
}
function Add-PortHeader($start){
 $last=$start+1
 foreach($row in $start,$last){
  $s.Range("A$row").MergeArea.UnMerge()
  $s.Range("A$($row):F$row").Merge()
  $s.Range("A$($row):F$row").ShrinkToFit=$true
 }
 foreach($column in 'G','H'){
  $r=$s.Range("$column$start`:$column$last")
  $file=$keys[$s.Index-1]+$(if($column -eq 'G'){'1.jpg'}else{'2.jpg'})
  $credit=$photos[$file]
  $p=$s.Shapes.AddPicture("$pwd\Photos\$file",0,-1,0,0,-1,-1)
  $p.Name=$file
  $p.AlternativeText="$($credit.Alt) | Illustrative crop by the workbook team. Photo by $($credit.Author) • $($credit.License). Credits on Home."
  $scale=[math]::Max($r.Width/$p.Width,$r.Height/$p.Height)
  $w=$scale*$p.Width
  $h=$scale*$p.Height
  $p.LockAspectRatio=0
  $crop=$p.PictureFormat.Crop
  $crop.ShapeWidth=$r.Width-2
  $crop.ShapeHeight=$r.Height-10
  $crop.PictureWidth=$w
  $crop.PictureHeight=$h
  $crop.PictureOffsetX=0
  $crop.PictureOffsetY=0
  $p.Left=$r.Left+2
  $p.Top=$r.Top+9
  $p.Placement=1
 }
}
$x=New-Object -ComObject Excel.Application
$x.AutomationSecurity=3
$x.DisplayAlerts=$false
$x.EnableEvents=$false
$x.ScreenUpdating=$false
try{
 $b=$x.Workbooks.Open("$dir\Public-Home-03.xlsm",0,$true)
 $code=$b.VBProject.VBComponents.Item('modConfig').CodeModule
 foreach($n in 1..$code.CountOfLines){
  $line=$code.Lines($n,1)
  if($line.Contains('Public-Home-03.xlsm')){$code.ReplaceLine($n,$line.Replace('Public-Home-03.xlsm',$name))}
 }
 $s=$b.Sheets.Item('Home')
 $s.Tab.Color=$violet
 foreach($btn in $s.Buttons()){$btn.OnAction="'$name'!"+($btn.OnAction.Split('!')[-1])}
 foreach($a in 'A1:G4','A10:L10','A19:L19'){Paint $a $purple $white}
 $s.Range('A1:G1').Font.Color=$orange
 Paint 'A5:G5' $orange
 foreach($a in 'A11:C17','E7:H8'){Paint $a $violet $white}
 foreach($a in 'D12:F12','D14:F14','D16:F16','G17:L17','A22:L22','A7:D8'){Paint $a $paper}
 Paint 'I7:L8' $cyan
 $s.Range('A24:L24').Font.Color=$purple
 $chart=$s.ChartObjects().Item(1).Chart
 $chart.ChartGroups(1).GapWidth=65
 $chart.Axes(2).MajorTickMark=-4142
 $chart.Axes(2).Format.Line.Visible=0
 $chart.Axes(1).Format.Line.Visible=0
 $series=$chart.SeriesCollection(1)
 $chart.Axes(2).MaximumScale=31
 $chart.PlotVisibleOnly=$false
 $s.Range('G10').Value2='LISTED ROWS BY SOURCE LIST    /    COUNT AND SHARE'
 $s.Range('G17').Value2='Shares use all 33 listed rows. A ship may appear on multiple lists.'
 $s.Range('G17:L17').ShrinkToFit=$true
 foreach($i in 1..4){
  $pt=$series.Points($i)
  $j=$i+7
  $s.Range("N$i").Formula="='Executive Summary'!C$j&`"  (`"&TEXT('Executive Summary'!C$j/E7,`"0.0%`")&`")`""
  $pt.DataLabel.Formula="=Home!`$N`$$i"
  $pt.DataLabel.Font.Size=10
  $pt.Format.Fill.Solid()
  $pt.Format.Fill.ForeColor.RGB=$status[$i-1]
  $pt.DataLabel.Font.Color=$purple
 }
 $s.Columns.Item(14).Hidden=$true
 $null=$s.Hyperlinks.Add($s.Range('A25'),'',"'Home'!A29",'View photo credits','Photo credits for the other seven sheets')
 $s.Range('A25:L25').Merge()
 $s.Range('A29:L29').Merge()
 $s.Range('A29').Value2='Illustrative port photographs   /   Cropped to fit. Select a title or licence for details. Locations vary.'
 Paint 'A29:L29' $purple $white
 foreach($idx in 2..8){
  foreach($pos in 1,2){
   $credit=$photos[$keys[$idx-1]+$pos+'.jpg']
   $row=29+2*($idx-2)+$pos
   $s.Range("A$($row):B$row").Merge()
   $s.Range("A$row").Value2=$b.Sheets.Item($idx).Name
   $null=$s.Hyperlinks.Add($s.Range("C$row"),$credit.Source,'','Original photograph',$credit.Title)
   $s.Range("C$($row):G$row").Merge()
   $s.Range("H$($row):J$row").Merge()
   $s.Range("H$row").Value2=$credit.Author
   if($credit.LicenseURL -like 'https://*'){
    $null=$s.Hyperlinks.Add($s.Range("K$row"),$credit.LicenseURL,'','Licence terms',$credit.License)
   }else{$s.Range("K$row").Value2=$credit.License}
   $s.Range("K$($row):L$row").Merge()
   $line=$s.Range("A$($row):L$row")
   $line.ShrinkToFit=$true
   $line.RowHeight=24
   if($pos -eq 1){Paint "A$($row):L$row" $paper}
  }
 }
 foreach($idx in 2..7){
  $s=$b.Sheets.Item($idx)
  $s.Tab.Color=$violet
  $s.Range('G2').Hyperlinks.Delete()
  $s.Range('G2:H2').UnMerge()
  $s.Range('G2:H2').ClearContents() | Out-Null
  $s.Range('A3:H3').UnMerge()
  $s.Range('A3:F3').Merge()
  $s.Range('A3:F3').ShrinkToFit=$true
  $null=$s.Hyperlinks.Add($s.Range('G3'),'',"'Home'!A1",'Return to Home','Return home')
  $s.Range('G3:H3').Merge()
  $s.Range('G3:H3').HorizontalAlignment=-4108
  Add-PortHeader 1
  $null=$s.Hyperlinks.Add($s.Range('A6'),'',"'Home'!A29",'Photo sources','Illustrative photos from other ports    /    View credits')
  $s.Range('A6:H6').Merge()
  $s.Range('A6:H6').Font.Size=10
  $s.Range('A6:H6').Font.Color=$purple
  Paint 'A1:F1' $purple $orange
  Paint 'A2:F2' $purple $white
  Paint 'A3:F3' $paper
  Paint 'G3:H3' $violet $white
  if($s.ListObjects.Count){
   $t=$s.ListObjects.Item(1)
   $t.TableStyle='TableStyleLight1'
   $t.HeaderRowRange.Interior.Color=$purple
   $t.HeaderRowRange.Font.Color=$white
   $body=$t.DataBodyRange
   $body.Font.Color=$purple
   $body.Interior.Color=$white
   $stripe=$body.FormatConditions.Add(2,[Type]::Missing,'=MOD(ROW(),2)=1')
   $stripe.Interior.Color=$paper
   foreach($i in 0..3){
    $list=@('Expected','Awaiting','Berthed','Departed')[$i]
    $rule=$body.Columns.Item(1).FormatConditions.Add(1,3,('="'+$list+'"'))
    $rule.SetFirstPriority()
    $rule.Interior.Color=$status[$i]
    $rule.Font.Color=if($i -in 0,3){$white}else{0}
    $rule.StopIfTrue=$true
   }
   Paint 'A5' $cyan
   $s.Range('A5').ShrinkToFit=$true
  }
  if($idx -in 3,4,5,7){Paint 'A4:H4' $paper;Paint 'B5:H5' $paper}
  switch($idx){
   2 {
    Paint 'A12:G12' $cyan
    foreach($a in 'A14:H14','A20:C20','E20:H20'){Paint $a $violet $white}
    foreach($a in 'A17:H17','A18:H18'){Paint $a $paper}
    . ./ExecutivePreview.ps1
   }
   {$_ -in 3,4} { . ./SchedulePreview.ps1 }
   6 {
    Paint 'A5:H5' $orange
    Paint 'A12:H12' $paper
    Paint 'A14:H14' $paper
    $s.Range('A7:H7').Merge()
    $s.Range('A7').Value2='    December coverage    /    1 of 31 dates captured'
    Paint 'A7:H7' $violet $white
    $s.Range('A8:H8').Merge()
    $s.Range('A8').Value2='    19 December at 08:49 WAT     •     No verified 17:00 queue observation'
    Paint 'A8:H8' $paper
   }
   7 {
    $s.Tab.Color=$orange
    Paint 'A4:H4' $orange
    $s.Range('A4').Value2='Working notes only. Use Record decision on Home for formal review.'
    $at=$t.ListRows.Count+10
    Paint "A$($at):H$at" $purple $white
    foreach($j in 1..3){$r=$at+$j;Paint "B$($r):F$r" $paper}
   }
  }
 }
 $s=$b.Sheets.Item('Reports')
 $s.Tab.Color=$cyan
 foreach($k in 0,24,48){
  Add-PortHeader ($k+1)
  foreach($j in 1..24){
   $row=$j+$k
   $addr="A$($row):H$row"
   if($j -eq 1){Paint $addr $purple $white}
   elseif($j -eq 3){Paint $addr $orange}
   elseif($j -in 7,20 -or $row -in 14,35,60,65){Paint $addr $violet $white}
   elseif($j -eq 2 -or $row -in 8,13,32,36){Paint $addr $cyan}
   elseif($j -in 5,21,23 -or $row -in 9,11,33,37,39){Paint $addr $paper}
  }
 }
 $left=$photos['Reports1.jpg']
 $right=$photos['Reports2.jpg']
 $s.PageSetup.CenterFooter="&8Illustrative images, cropped   /   $($left.Author) • $($left.License)   /   $($right.Author) • $($right.License)   /   Credits on Home"
 $s.PageSetup.FooterMargin=5
 $b.Sheets.Item('Home').Activate()
 $x.CalculateFull()
 $b.Sheets.Item("Executive Summary").ExportAsFixedFormat(0,"$dir\Modern-Executive-$Version.pdf")
 $b.SaveAs("$dir\$name",52)
 $s.ExportAsFixedFormat(0,"$dir\Modern-Reports-$Version.pdf")
 $b.Sheets.Item('Home').ExportAsFixedFormat(0,"$dir\Modern-Home-$Version.pdf")
 $b.Close($false)
}finally{$x.Quit()}
