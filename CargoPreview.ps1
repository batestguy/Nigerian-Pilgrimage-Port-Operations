$s.Activate()
$x.ActiveWindow.Zoom=80
$s.Range('A3').Value2='    19 Dec 2026    /    08:49:31 WAT    /    Apapa    /    Unapproved'
$s.Range('A4:H4').UnMerge()
$s.Range('A4:H4').Clear() | Out-Null
$s.Range('A4').RowHeight=43
$s.Range('J8:J22').FormulaR1C1='=SUBTOTAL(103,RC1)'
$s.Range('J:J').EntireColumn.Hidden=$true
foreach($i in 0,1){
 $list=@('Expected','Awaiting')[$i]
 $s.Range("J$($i+1)").Formula='=IF(COUNTIFS(A8:A22,"{0}",B8:B22,"Import",D8:D22,"MT",E8:E22,"Listed",J8:J22,1,G8:G22,"<>"),SUMIFS(G8:G22,A8:A22,"{0}",B8:B22,"Import",D8:D22,"MT",E8:E22,"Listed",J8:J22,1),"")' -f $list
 $formula='="{0} imports    "&IF(ISNUMBER(J{1}),TEXT(J{1},"{2}")&" MT","No listed MT")' -f $list,($i+1),@('#,##0','#,##0.000')[$i]
 Set-SummaryBlock @('A4:C4','D4:F4')[$i] $formula $status[$i] @($white,$purple)[$i] 14
}
Set-SummaryBlock 'G4:H4' '=SUBTOTAL(109,F8:F22)&" source lines"' $cyan $purple 13
$s.Range('A5').Formula='=IF(SUM(J8:J22)=0,"No matches",SUM(J8:J22)&IF(SUM(J8:J22)=1," group"," groups"))'
$s.Range('A5').HorizontalAlignment=-4108
$s.Range('B5').Value2='    Shares use visible listed tonnes within each import list. Blank amounts are excluded. These figures do not measure throughput.'
$s.Range('B5:H5').ShrinkToFit=$true
$s.Range('A6:H6').UnMerge()
$s.Range('A6:D6').Merge()
Set-SummaryBlock 'E6:H6' 'MT = metric tonnes     /     FCL = full container load' $paper $purple 10
$s.Range('E6:H6').Font.Underline=-4142
# Leave a gap while writing formulas so Excel does not enlarge the source table.
$s.Range('H8:H22').FormulaR1C1='=IF(AND(RC10=1,RC2="Import",RC4="MT",RC5="Listed",ISNUMBER(RC7)),IFERROR(RC7/IF(RC1="Expected",R1C10,IF(RC1="Awaiting",R2C10,0)),""),"")'
Set-SummaryBlock 'H7' 'List share' $purple $white 11
if($t.ListColumns.Count -gt 7){$t.Resize($s.Range('A7:G22'))}
if($t.ListColumns.Count -ne 7){throw 'Cargo table expanded'}
$s.Range('H8:H22').NumberFormat='0.0%'
$s.Range('H8:H22').HorizontalAlignment=-4108
$s.Range('H8:H22').Font.Bold=$true
Paint 'H8:H22' $paper
$bar=$s.Range('H8:H22').FormatConditions.AddDatabar()
$bar.MinPoint.Modify(0,0)
$bar.MaxPoint.Modify(0,1)
$bar.BarFillType=0
$bar.BarColor.Color=$cyan
$s.Range('A8:H22').RowHeight=21
$s.Range('C8:C22').Font.Bold=$true
$s.Range('G8:G22').Font.Bold=$true
$s.Range('G8:G22').NumberFormat='#,##0.000'
$s.Range('D8:F22').HorizontalAlignment=-4108
$s.Range('E8:E22').ShrinkToFit=$true
foreach($k in 0..2){
 $key=@('Listed','Held','Missing quantity or unit')[$k]
 $rule=$s.Range('E8:E22').FormatConditions.Add(1,3,('="'+$key+'"'))
 $rule.SetFirstPriority()
 $rule.Interior.Color=@($cyan,0xD9EFFF,0xEAD8FF)[$k]
 $rule.Font.Color=$purple
 $rule.StopIfTrue=$true
}
$s.Range('A23').RowHeight=6
Set-SummaryBlock 'A24:H24' 'EXPECTED IMPORTS    /    Share of visible listed tonnes' $purple $white 11
foreach($i in 0..2){
 $row=25+$i
 $item=@('B/GYPSUM','AGO','BULK WHEAT')[$i]
 Set-SummaryBlock "A$row`:B$row" $item $white $purple 11
 $s.Range("J$row").Formula='=SUMIFS(G8:G22,C8:C22,"{0}",A8:A22,"Expected",B8:B22,"Import",D8:D22,"MT",E8:E22,"Listed",J8:J22,1)' -f $item
 $track=$s.Range("C$row`:F$row")
 $track.Merge()
 $track.Interior.Color=$paper
 $s.Range("C$row").Formula='=IFERROR(J{0}/J1,0)' -f $row
 $bar=$track.FormatConditions.AddDatabar()
 $bar.MinPoint.Modify(0,0)
 $bar.MaxPoint.Modify(0,1)
 $bar.BarFillType=0
 $bar.ShowValue=$false
 $bar.BarColor.Color=@($violet,0xEB6325,$orange)[$i]
 Set-SummaryBlock "G$row`:H$row" ('=IF(J{0}=0,"—",TEXT(J{0},"#,##0")&" MT  ("&TEXT(C{0},"0.0%")&")")' -f $row) $white $purple 11
}
$s.Range('A24:A27').RowHeight=23
$s.PageSetup.Orientation=2
$s.PageSetup.Zoom=$false
$s.PageSetup.FitToPagesWide=1
$s.PageSetup.FitToPagesTall=1
$s.PageSetup.PrintArea='$A$1:$H$27'
$x.CalculateFull()
$s.ExportAsFixedFormat(0,"$dir\Modern-Cargo-$Version.pdf")
