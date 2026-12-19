# Keep the original table, row references and filter positions intact.
$berthView=$s.Name -eq 'Berth Monitor'
$lastRow=$t.DataBodyRange.Row+$t.DataBodyRange.Rows.Count-1
$s.Activate()
$x.ActiveWindow.Zoom=80
$s.Range('A4:H4').UnMerge()
$s.Range('A4:H4').Clear() | Out-Null
$s.Range('A4').RowHeight=36
$s.Range("J8:J$lastRow").FormulaR1C1='=SUBTOTAL(103,RC1)'
$s.Range('J:J').EntireColumn.Hidden=$true
foreach($i in 0..4){
 $label=@('Expected','Awaiting','Berthed','Departed','Listed row')[$i]
 $field=if($i -eq 4){'E'}else{'A'}
 $title=if($i -eq 4){'Listed after checks'}else{$label}
 $addr=@('A4:B4','C4:D4','E4:F4','G4','H4')[$i]
 $bg=if($i -eq 4){$purple}else{$status[$i]}
 $ink=if($i -in 0,3,4){$white}else{$purple}
 if($berthView){
  $field='E'
  $label=@('Listed row','Vacant label','Quarantined','Duplicate','Link review')[$i]
  $title=@('Listed','Vacant labels','Quarantined','Duplicate','Link review')[$i]
  $bg=@($violet,$cyan,$orange,0x8525F7,$purple)[$i]
 }
 $f='="{0}    "&SUMIF({1}8:{1}{3},"{2}",J8:J{3})&IF(SUM(J8:J{3})=0,"","  ("&TEXT(SUMIF({1}8:{1}{3},"{2}",J8:J{3})/SUM(J8:J{3}),"0.0%")&")")' -f $title,$field,$label,$lastRow
 Set-SummaryBlock $addr $f $bg $ink 12
}
$s.Range('A5').Font.Bold=$true
$s.Range('A5').HorizontalAlignment=-4108
$s.Range('B5').Value2='    Search Vessel or filter Location and Treatment. Percentages use visible rows. Vacant labels are not ships.'
$s.Range('B5:H5').Font.Size=11
$s.Range('A6:H6').UnMerge()
$s.Range('A6:D6').Merge()
$s.Range('A6:D6').ShrinkToFit=$true
Set-SummaryBlock 'E6:H6' 'Raw times • Time zone unknown    /    Expected & Awaiting: ETA then arrival    /    Berthed: berth then ETD    /    Departed: ETD then departure' $white $purple 10
$s.Range('A3').Value2='    19 Dec 2026    /    08:49:31 WAT    /    Public-Apapa-20261219T074931Z    /    Unapproved'
$s.Range("B8:B$lastRow").HorizontalAlignment=-4108
$s.Range('E6:H6').Font.Underline=-4142
$s.Range("C8:C$lastRow").Font.Bold=$true
$s.Range("H8:H$lastRow").Font.Size=9
$s.Range("H8:H$lastRow").ShrinkToFit=$true
$s.Range("A8:H$lastRow").RowHeight=31
$s.Range("F8:G$lastRow").HorizontalAlignment=-4131
$s.Range("D8:G$lastRow").WrapText=$true
$s.Range("D8:G$lastRow").Font.Size=10
$s.Range("E8:E$lastRow").HorizontalAlignment=-4108
foreach($k in 0..4){
 $key=@('Listed row','Quarantined','Vacant label','Duplicate','Link review')[$k]
 $rule=$s.Range("E8:E$lastRow").FormatConditions.Add(1,3,('="'+$key+'"'))
 $rule.SetFirstPriority()
 $rule.Interior.Color=@($cyan,0xD9EFFF,0xF6F3F2,0xEAD8FF,0xEAD8FF)[$k]
 $rule.Font.Color=$purple
 $rule.Font.Bold=($k -eq 0)
 $rule.StopIfTrue=$true
}
$previewName='Schedule'
if($berthView){
 $previewName='Berth'
 $s.Range('B5').Value2='    Filter Location to inspect a berth. Percentages count visible rows. Locations can repeat, so vacant labels do not measure live availability.'
 $s.Range('E6').Value2='Raw times, zone unknown     |     Awaiting / Estimated arrival then arrival     |     Berthed / Berthing then estimated departure'
 $s.Range("C8:C$lastRow").Font.Bold=$false
 $s.Range("D8:D$lastRow").Font.Bold=$true
 $vacancy=$s.Range("C8:C$lastRow").FormatConditions.Add(2,[Type]::Missing,'=$E8="Vacant label"')
 $vacancy.SetFirstPriority()
 $vacancy.Font.Color=0x705E62
 $vacancy.Font.Italic=$true
 $vacancy.StopIfTrue=$true
}
$s.PageSetup.Orientation=2
$s.PageSetup.Zoom=$false
$s.PageSetup.FitToPagesWide=1
$s.PageSetup.FitToPagesTall=$false
$s.PageSetup.PrintTitleRows='$1:$7'
$s.PageSetup.PrintArea=('$A$1:$H$'+$lastRow)
$x.CalculateFull()
$s.Range('A1:H19').ExportAsFixedFormat(0,"$dir\Modern-$previewName-$Version.pdf",0,$true,$true)
