param([string]$Version='03')
$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
if($Version -notmatch '^\d{2}$'){throw 'Use a two-digit preview version'}
$name="Public-Home-$Version.xlsm"
$dest="$pwd\Public\Reports\$name"
if(Test-Path $dest){throw 'Choose a new preview number'}
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
$x.EnableEvents=$false
$x.ScreenUpdating=$false
$navy=0x4B3518
$teal=0x6B7900
$white=0xFFFFFF
$mist=0xF5F2E9
function Write-Band($address,$text,$bg=$white,$ink=$navy,$size=11,$bold=$false){
 $r=$s.Range($address)
 $r.Merge()
 $r.Value2=[string]$text
 $r.Interior.Color=$bg
 $r.Font.Color=$ink
 $r.Font.Size=$size
 $r.Font.Bold=$bold
 $r.IndentLevel=1
}
function Add-Photo($area,$file,$alt){
 $r=$s.Range($area)
 $p=$s.Shapes.AddPicture("$pwd\Photos\$file",0,-1,0,0,-1,-1)
 $p.AlternativeText=$alt
 $scale=[Math]::Max($r.Width/$p.Width,$r.Height/$p.Height)
 $w=$scale*$p.Width
 $h=$scale*$p.Height
 $p.LockAspectRatio=0
 $crop=$p.PictureFormat.Crop
 $crop.ShapeWidth=$r.Width-2
 $crop.ShapeHeight=$r.Height
 $crop.PictureWidth=$w
 $crop.PictureHeight=$h
 $crop.PictureOffsetX=0
 $crop.PictureOffsetY=0
 $p.Left=$r.Left+2
 $p.Top=$r.Top
}
try{
 $b=$x.Workbooks.Open("$pwd\Public\Reports\Public-Operator-v1.xlsm",0,$true)
 $code=$b.VBProject.VBComponents.Item('modConfig').CodeModule
 foreach($n in 1..$code.CountOfLines){
  if($code.Lines($n,1) -like '*If ThisWorkbook.Name*'){$code.ReplaceLine($n,"    If ThisWorkbook.Name <> `"$name`" Then Err.Raise 5, , `"Restore the preview name.`"")}
 }
 $s=$b.Sheets.Item('Home')
 $s.Activate()
 $x.ActiveWindow.Zoom=80
 $s.Buttons().Delete()
 $s.Hyperlinks.Delete()
 $r=$s.Range('A1:L26')
 $r.UnMerge()
 $r.Clear() | Out-Null
 $r.ColumnWidth=12
 $r.RowHeight=22
 $r.VerticalAlignment=-4108
 $r.Font.Name='Calibri'
 $r.Interior.Color=$white
 Write-Band 'A1:G1' 'NIGERIAN PORT OPERATIONS     /     PUBLIC SNAPSHOT' $navy 0xD6DB81 11 $true
 Write-Band 'A2:G3' 'Apapa Harbour' $navy $white 28 $true
 Write-Band 'A4:G4' '19 December 2026     •     08:49 WAT     /     Lagos, Nigeria' $navy $white 13
 Write-Band 'A5:G5' 'DRAFT     /     One morning capture. Current queue size unavailable.' 0xDDF1FF $navy 11 $true
 Add-Photo 'H1:J5' 'Apapa_port.lagos.jpg' 'Red cargo ship with deck cranes at Apapa, photographed by Quadrex24.'
 Add-Photo 'K1:L5' 'Port_Apapa_Lagos_Nigeria.jpg' 'Container ship alongside the quay at Apapa, photographed by Bernd S.'
 $s.Rows.Item(6).RowHeight=7
 $s.Rows.Item(7).RowHeight=34
 $summary=$b.Sheets.Item('Executive Summary')
 $i=0
 foreach($col in 'B','C','D'){
  $letter=@('A','E','I')[$i]
  $end=@('D','H','L')[$i]
  $bg=@($mist,$teal,$mist)[$i]
  $ink=@($navy,$white,$navy)[$i]
  Write-Band "$($letter)7:$($end)7" '' $bg $ink 23 $true
  $s.Range("$($letter)7").Formula="=SUM('Executive Summary'!$($col)8:$($col)11)"
  $s.Range("$($letter)7").HorizontalAlignment=-4131
  Write-Band "$($letter)8:$($end)8" @('Source rows across four lists','Listed rows after checks','Vacant berth labels')[$i] $bg $ink 11 $true
  $i++
 }
 $s.Rows.Item(9).RowHeight=7
 Write-Band 'A10:F10' 'EXPLORE THE SNAPSHOT' $navy $white 11 $true
 Write-Band 'G10:L10' 'LISTED ROWS BY SOURCE LIST' $navy $white 11 $true
 $nav='Executive Summary','Vessel Schedule','Berth Monitor','Cargo Analysis','Performance','Exceptions','Reports'
 $help='Check counts and exclusions','Find a vessel or source row','Inspect activity by location','Compare cargo within a unit','Check data availability','Investigate held rows','Read the three draft briefs'
 foreach($i in 0..6){
  $j=$i+11
  $s.Rows.Item($j).RowHeight=25
  Write-Band "A$($j):C$j" $nav[$i] $teal $white 12 $true
  $null=$s.Hyperlinks.Add($s.Range("A$j"),'',"'$($nav[$i])'!A1",$help[$i],$nav[$i])
  $link=$s.Range("A$($j):C$j")
  $link.Merge()
  $link.Interior.Color=$teal
  $link.Font.Color=$white
  $link.Font.Bold=$true
  Write-Band "D$($j):F$j" $help[$i] @($white,$mist)[$i%2] $navy 10
 }
 $area=$s.Range('G11:L16')
 $chart=$s.ChartObjects().Add($area.Left,$area.Top,$area.Width,$area.Height).Chart
 $chart.ChartType=57
 $chart.HasLegend=$false
 $chart.HasTitle=$false
 $chart.PlotVisibleOnly=$false
 $series=$chart.SeriesCollection().NewSeries()
 $series.Name='Listed rows'
 $series.XValues=$summary.Range('A8:A11')
 $series.Values=$summary.Range('C8:C11')
 $chart.HasTitle=$false
 $series.Format.Fill.ForeColor.RGB=$teal
 $series.ApplyDataLabels() | Out-Null
 $series.DataLabels().Position=2
 $series.DataLabels().Font.Size=12
 $series.DataLabels().Font.Bold=$true
 $chart.Axes(1).ReversePlotOrder=$true
 $chart.Axes(1).TickLabels.Font.Size=12
 $chart.Axes(2).MaximumScale=27
 $chart.Axes(2).HasMajorGridlines=$false
 $chart.Axes(2).TickLabelPosition=-4142
 $chart.ChartArea.Format.Line.Visible=0
 Write-Band 'G17:L17' 'Departed accounts for 23 of 33 listed rows. Ships may repeat.' $mist $navy 10
 Write-Band 'A18:L18' 'Full snapshot    /    80 held rows, 1 duplicate and 1 unresolved link excluded alongside 46 vacant labels. Filters apply only on their own sheets.' $white $navy 10
 Write-Band 'A19:L19' 'OPERATOR CONTROLS     /     Authorized macros required. A new refresh requires a new review.' $navy $white 11 $true
 $actions='RefreshAndValidate','SubmitRun','ReviewHistory','RecordDecision','PreviewDraft','ExportApproved'
 $labels='Refresh and validate','Submit for review','Decision history','Record decision','Preview draft','Export approved PDF'
 foreach($i in 0..5){
  $a=$s.Range(@('A20:D20','E20:H20','I20:L20','A21:D21','E21:H21','I21:L21')[$i])
  $btn=$s.Buttons().Add($a.Left,$a.Top,$a.Width-2,$a.Height-1)
  $btn.Caption=$labels[$i]
  $btn.PrintObject=$true
  $btn.OnAction="'$name'!$($actions[$i])"
 }
 Write-Band 'A22:L22' 'Ctrl + Page Down switches sheets. Alt + F8 opens macros. The preview uses saved data. Approved exports use the original report layout.' $mist $navy 10
 Write-Band 'A23:L23' 'Historical photographs of Apapa    /    Wikimedia Commons    •    Cropped for display    •    Select a title or licence for details.' $white $navy 10
 $links=@('https://commons.wikimedia.org/wiki/File:Apapa_port.lagos.jpg','https://creativecommons.org/licenses/by-sa/4.0/','https://commons.wikimedia.org/wiki/File:Port_Apapa_Lagos_Nigeria.jpg','https://creativecommons.org/licenses/by/2.0/')
 foreach($i in 0..3){
  $r=$s.Range(@('A24:D24','E24:F24','G24:J24','K24:L24')[$i])
  $r.Merge()
  $null=$s.Hyperlinks.Add($r.Cells.Item(1,1),$links[$i],'','Photo credit',@('Apapa port.lagos • Quadrex24','CC BY-SA 4.0','Port Apapa Lagos Nigeria • scenar308 (Bernd S)','CC BY 2.0')[$i])
  $r.Merge()
  $r.Font.Size=10
  $r.Font.Color=$teal
 }
 $s.PageSetup.PrintArea='$A$1:$L$24'
 $s.PageSetup.Orientation=2
 $s.PageSetup.Zoom=$false
 $s.PageSetup.FitToPagesWide=1
 $s.PageSetup.FitToPagesTall=1
 $s.Range('A1').Select()
 $x.CalculateFull()
 $b.SaveAs($dest,52)
 $s.ExportAsFixedFormat(0,"$pwd\Public\Reports\Home-$Version.pdf")
 $b.Close($false)
}finally{$x.Quit()}
