$s.Activate()
$x.ActiveWindow.Zoom=80
$s.Tab.Color=$orange
$s.Range('A3').Value2='    19 Dec 2026    /    08:49:31 WAT    /    Apapa    /    Unapproved'
$s.Range('A4:H4').UnMerge()
$s.Range('A4:H4').Clear() | Out-Null
$s.Range('A4').RowHeight=38
$s.Range('J8:J89').FormulaR1C1='=SUBTOTAL(103,RC1)'
$s.Range('J:J').EntireColumn.Hidden=$true
foreach($i in 0..2){
 $key=@('Quarantined','Duplicate','Link review')[$i]
 $formula='="{0}    "&SUMIF(D8:D89,"{0}",J8:J89)&IF(SUM(J8:J89)=0,"","  ("&TEXT(SUMIF(D8:D89,"{0}",J8:J89)/SUM(J8:J89),"0.0%")&")")' -f $key
 Set-SummaryBlock @('A4:C4','D4:E4','F4')[$i] $formula @($orange,$violet,$cyan)[$i] @($purple,$white,$purple)[$i] 13
 $rule=$s.Range('D8:D89').FormatConditions.Add(1,3,('="'+$key+'"'))
 $rule.SetFirstPriority()
 $rule.Interior.Color=@(0xD9EFFF,$violet,$cyan)[$i]
 $rule.Font.Color=if($i -eq 1){$white}else{$purple}
 $rule.StopIfTrue=$true
}
$s.Range('A5').HorizontalAlignment=-4108
$s.Range('B5').Value2='    Shares use visible exceptions only. Vacant labels are separate. For a formal decision, choose Record decision on Home.'
$s.Range('B5:H5').ShrinkToFit=$true
$s.Range('A6:H6').UnMerge()
$s.Range('A6:D6').Merge()
Set-SummaryBlock 'E6:H6' 'Filter Treatment to isolate a review group. Open a source row to check the original entry.' $paper $purple 10
$s.Range('E6:H6').Font.Underline=-4142
$s.Range('B8:B89').HorizontalAlignment=-4108
$s.Range('C8:C89').Font.Bold=$true
$s.Range('D8:D89').HorizontalAlignment=-4108
$s.Range('F8:F89').Font.Size=9
$s.Range('F8:F89').ShrinkToFit=$true
$s.Range('A8:H89').RowHeight=26
Set-SummaryBlock 'G7:H7' 'VESSEL SCHEDULE' $purple $white 10
foreach($r in 8..89){
 $formula='=IFERROR(HYPERLINK("#''Vessel Schedule''!C"&(MATCH(F{0},''Vessel Schedule''!$H$8:$H$168,0)+7),"Open source row"),"Check reference")' -f $r
 Set-SummaryBlock "G$r`:H$r" $formula $paper 0xA8234E 10
}
$s.Range('G8:H89').Font.Underline=2
if($t.ListColumns.Count -ne 6){throw 'Exceptions table changed'}
$s.Range('A92').Value2='    DRAFT REVIEW    /    Working notes only. These entries do not change approval status.'
Paint 'A92:H92' $purple $white
foreach($r in 93..95){
 Paint "B$r`:F$r" $paper
 $s.Range("A$r").Font.Bold=$true
 $s.Range("A$r").RowHeight=29
}
foreach($i in 0,1){
 $addr=@('G4:H4','G92:H92')[$i]
 $target=@('A92','A1')[$i]
 $caption=@('Draft notes','Back to top')[$i]
 $null=$s.Hyperlinks.Add($s.Range($addr).Cells.Item(1,1),'',"'Exceptions'!$target",$caption,$caption)
 $s.Range($addr).Merge()
 $s.Range($addr).HorizontalAlignment=-4108
 Paint $addr $purple $white
}
$s.PageSetup.Orientation=2
$s.PageSetup.Zoom=$false
$s.PageSetup.FitToPagesWide=1
$s.PageSetup.FitToPagesTall=$false
$s.PageSetup.PrintTitleRows='$1:$7'
$s.PageSetup.PrintArea='$A$1:$H$95'
$x.CalculateFull()
$s.Range('A1:H22').ExportAsFixedFormat(0,"$dir\Modern-Exceptions-$Version.pdf",0,$true,$true)
