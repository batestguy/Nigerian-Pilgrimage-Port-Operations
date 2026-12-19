$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
Add-Type -AssemblyName System.Drawing
function Get-Ink($hex){
 [Drawing.ColorTranslator]::ToOle([Drawing.ColorTranslator]::FromHtml("#$hex"))
}
$themes=[ordered]@{
 '01 Electric Maritime'='071D49 0066FF 00CFFF FFCC00 F3F7FF 0066FF FF6B00 783BFF 00CFFF'
 '02 Royal Blue and Gold'='27187E 1746D1 FFB800 38BDF8 F3F5FF 1746D1 FFB800 27187E 38BDF8'
 '03 Ocean Sunset'='003566 FF7900 FF4D6D FFD60A FFF4E9 00B4D8 FF7900 FF4D6D 003566'
 '04 Modern Digital'='23144C 6C3BFF 00D4FF FF9500 F5F1FF 2563EB FF9500 F72585 6C3BFF'
}
$folder="$pwd\Public\Palettes"
$null=New-Item -ItemType Directory -Force $folder
$x=New-Object -ComObject Excel.Application
$x.AutomationSecurity=3
$x.DisplayAlerts=$false
$x.EnableEvents=$false
$x.ScreenUpdating=$false
$pdfs=@()
try{
 $b=$x.Workbooks.Open("$pwd\Public\Reports\Public-Home-03.xlsm",0,$true)
 $s=$b.Sheets.Item('Home')
 $chart=$s.ChartObjects().Item(1).Chart
 $series=$chart.SeriesCollection(1)
 if(($series.Values -join ',') -ne '3,1,6,23'){throw 'Unexpected list counts'}
 $chart.HasTitle=$false
 $chart.Axes(2).MajorTickMark=-4142
 $chart.Axes(2).Format.Line.Visible=0
 $chart.Axes(1).Format.Line.Visible=0
 $chart.ChartGroups(1).GapWidth=65
 $s.Range('A26:L26').Merge()
 $s.PageSetup.PrintArea='$A$1:$L$26'
 $s.PageSetup.LeftMargin=16
 $s.PageSetup.RightMargin=16
 $s.PageSetup.TopMargin=18
 $s.PageSetup.BottomMargin=18
 $s.PageSetup.PaperSize=9
 $s.PageSetup.CenterHorizontally=$true
 foreach($title in $themes.Keys){
  $c=$themes[$title].Split(' ') | ForEach-Object {Get-Ink $_}
  $ink=if($title.StartsWith('03')){$c[0]}else{16777215}
  foreach($addr in 'A1:G4','A10:L10','A19:L19','A26:L26'){
   $s.Range($addr).Interior.Color=$c[0]
   $s.Range($addr).Font.Color=16777215
  }
  $s.Range('A1:G1').Font.Color=$c[3]
  $s.Range('A5:G5').Interior.Color=$c[3]
  $s.Range('A5:G5').Font.Color=$c[0]
  foreach($addr in 'A11:C17','E7:H8'){
   $s.Range($addr).Interior.Color=$c[1]
   $s.Range($addr).Font.Color=$ink
  }
  foreach($addr in 'D12:F12','D14:F14','D16:F16','G17:L17','A22:L22'){
   $s.Range($addr).Interior.Color=$c[4]
   $s.Range($addr).Font.Color=$c[0]
  }
  $s.Range('A7:D8').Interior.Color=$c[4]
  $s.Range('A7:D8').Font.Color=$c[0]
  $s.Range('I7:L8').Interior.Color=$c[2]
  $s.Range('I7:L8').Font.Color=$c[0]
  $s.Range('A24:L24').Font.Color=$c[0]
  $s.Range('A26').Value2="    $title     /     HOME DESIGN PREVIEW"
  $s.Range('A26').Font.Bold=$true
  foreach($i in 1..4){
   $p=$series.Points($i)
   $p.Format.Fill.Solid()
   $p.Format.Fill.ForeColor.RGB=$c[($i+4)]
   $p.DataLabel.Font.Color=$c[0]
  }
  $pdf="$folder\$title.pdf"
  $s.ExportAsFixedFormat(0,$pdf)
  $pdfs+=$pdf
  $lines=pdftotext -layout $pdf - | Out-String
  if(!$lines.Contains($title) -or $lines -notmatch 'Executive Summary' -or $lines -notmatch '161\s+33\s+46'){throw "Check $title"}
  pdftoppm -singlefile -scale-to 1400 -png $pdf "$folder\$title"
  $title
 }
 $b.Close($false)
}finally{$x.Quit()}
pdfunite @pdfs "$folder\Home palettes.pdf"
if($LASTEXITCODE){throw 'Could not assemble preview'}
$first=[Drawing.Image]::FromFile([IO.Path]::ChangeExtension($pdfs[0],"png"))
$w=$first.Width+8
$h=$first.Height+8
$first.Dispose()
$board=[Drawing.Bitmap]::new((2*$w),(2*$h))
$g=[Drawing.Graphics]::FromImage($board)
$g.Clear([Drawing.Color]::FromArgb(218,225,235))
for($j=0;$j -lt 4;$j++){
 $im=[Drawing.Image]::FromFile([IO.Path]::ChangeExtension($pdfs[$j],'png'))
 $g.DrawImage($im,[Drawing.Rectangle]::new(($w*($j%2)),($h*[math]::Floor($j/2)),$im.Width,$im.Height),0,0,$im.Width,$im.Height,[Drawing.GraphicsUnit]::Pixel)
 $im.Dispose()
}
$board.Save("$folder\Comparison.png",[Drawing.Imaging.ImageFormat]::Png)
$board.GetThumbnailImage(1200,[int](1200*$h/$w),$null,[intptr]::Zero).Save("$folder\Overview.png",[Drawing.Imaging.ImageFormat]::Png)
$g.Dispose()
$board.Dispose()
