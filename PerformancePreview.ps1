# Performance is a coverage view for the fixed public capture.
$s.Activate()
$x.ActiveWindow.Zoom=85
$s.Range('A3').Value2='    19 Dec 2026    /    08:49:31 WAT    /    Apapa    /    Unapproved'
foreach($n in 5,12,14){$s.Range("A$n").MergeArea.UnMerge()}
$s.Range('A4:H5').Clear() | Out-Null
$s.Range('A7:H21').Clear() | Out-Null
$s.Range('A4').RowHeight=34
$s.Range('A5').RowHeight=21
$s.Range('A6').RowHeight=21
Set-SummaryBlock 'A4:C4' '19 Dec' $violet $white 21
Set-SummaryBlock 'A5:C5' 'Only date captured' $violet $white 11
Set-SummaryBlock 'D4:F4' '08:49 WAT' $cyan $purple 21
Set-SummaryBlock 'D5:F5' 'Morning snapshot' $cyan $purple 11
Set-SummaryBlock 'G4:H4' '17:00 WAT' $orange $purple 18
Set-SummaryBlock 'G5:H5' 'Queue check missing' $orange $purple 10
Set-SummaryBlock 'A7:H7' 'OBSERVATION COVERAGE    /    Share of dates with data' $purple $white 11
$s.Range('A7').RowHeight=24
foreach($i in 0,1){
 $r=8+$i
 $s.Range("J$r").Value2=[double]@(1,0)[$i]
 $s.Range("K$r").Value2=[double]@(31,56)[$i]
 Set-SummaryBlock "A$r`:C$r" @('December snapshot dates','Verified 17:00 queue counts')[$i] $white $purple 11
 $track=$s.Range("D$r`:F$r")
 $track.Merge()
 $track.Interior.Color=$paper
 $s.Range("D$r").Formula="=J$r/K$r"
 $bar=$track.FormatConditions.AddDatabar()
 $bar.MinPoint.Modify(0,0)
 $bar.MaxPoint.Modify(0,1)
 $bar.BarFillType=0
 $bar.BarColor.Color=$violet
 $bar.ShowValue=$false
 Set-SummaryBlock "G$r`:H$r" ('=J{0}&" of "&K{0}&"  ("&TEXT(D{0},"0.0%")&")"' -f $r) $white $purple 11
}
$s.Range('J:K').EntireColumn.Hidden=$true
$s.Range('A8:A9').RowHeight=27
Set-SummaryBlock 'A10:H10' 'The morning snapshot cannot tell us how many vessels were waiting at 17:00.' $paper $purple 11
$s.Range('A10').RowHeight=25
$s.Range('A11').RowHeight=7
Set-SummaryBlock 'A12:B12' 'MEASURE' $purple $white 10
Set-SummaryBlock 'C12:D12' 'STATUS' $purple $white 10
Set-SummaryBlock 'E12:H12' 'WHAT IS MISSING' $purple $white 10
$s.Range('A12').RowHeight=23
foreach($i in 0..4){
 $r=13+$i
 $bg=if($i%2){$paper}else{$white}
 $label=@('Vessel turnaround','Time at berth','Berth conflicts','Queue at 17:00','Queue forecast')[$i]
 $reason=@('Verified arrival and departure for the same visit.','Confirmed start and end times at the berth.','Complete time intervals for vessels at the same berth.','A verified count at 17:00 WAT on 19 December.','Daily queue counts for the required 56-day window.')[$i]
 Set-SummaryBlock "A$r`:B$r" $label $bg $purple 11
 if($i -eq 4){Set-SummaryBlock "C$r`:D$r" 'Withheld' $orange $purple 11}
 else{Set-SummaryBlock "C$r`:D$r" 'Unavailable' $(if($i%2){0xFFEBDE}else{0xFFF4EA}) $purple 10}
 Set-SummaryBlock "E$r`:H$r" $reason $bg $purple 10
 $cells=$s.Range("E$r`:H$r")
 $cells.HorizontalAlignment=-4131
 $cells.IndentLevel=1
 $cells.Font.Bold=$false
}
$s.Range('A13:A17').RowHeight=27
$s.Range('A18').RowHeight=7
Set-SummaryBlock 'A19:H19' 'A missing conflict assessment does not mean a berth is free.' $paper $purple 11
$s.Range('A19').RowHeight=25
foreach($i in 0,1){
 $dest=@('Vessel Schedule','Berth Monitor')[$i]
 $address=@('A20:D20','E20:H20')[$i]
 $null=$s.Hyperlinks.Add($s.Range($address).Cells.Item(1,1),'',"'$dest'!A1","Open $dest","Open $dest")
 $s.Range($address).Merge()
 $s.Range($address).HorizontalAlignment=-4108
 Paint $address @($violet,0xEB6325)[$i] $white
}
$s.Range('A20').RowHeight=25
$s.PageSetup.Orientation=2
$s.PageSetup.Zoom=$false
$s.PageSetup.FitToPagesWide=1
$s.PageSetup.FitToPagesTall=1
$s.PageSetup.PrintArea='$A$1:$H$20'
$x.CalculateFull()
$s.ExportAsFixedFormat(0,"$dir\Modern-Performance-$Version.pdf")
