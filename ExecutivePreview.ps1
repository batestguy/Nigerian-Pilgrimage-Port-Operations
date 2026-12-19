function Set-SummaryBlock($address,$value,$fill,$ink,$size){
 $block=$s.Range($address)
 if($address.Contains(":")){$block.Merge()}
 $cell=$block.Cells.Item(1,1)
 if($value.StartsWith('=')){$cell.Formula=$value}else{$cell.Value2=$value}
 Paint $address $fill $ink
 $block.Font.Size=$size
 $block.Font.Bold=$true
 $block.HorizontalAlignment=-4108
 $block.VerticalAlignment=-4108
 $block.WrapText=$false
 $block.ShrinkToFit=$true
}
$s.Activate()
$x.ActiveWindow.Zoom=85
$s.Range('A4:H5').Clear() | Out-Null
$s.Range('A4').RowHeight=32
$s.Range('A5').RowHeight=19
foreach($card in @(
 @('A','B','=B12','Source rows',$paper,$purple),
 @('C','D','=C12','Listed rows',$violet,$white),
 @('E','F','=B12-C12','Excluded rows',$cyan,$purple),
 @('G','H','=IFERROR(C12/B12,"—")','Share listed',$purple,$white)
)){
 $l,$r,$f,$title,$bg,$fg=$card
 Set-SummaryBlock "$($l)4:$($r)4" $f $bg $fg 21
 Set-SummaryBlock "$($l)5:$($r)5" $title $bg $fg 11
}
$s.Range('G4').NumberFormat='0.0%'
$s.Range('A6').RowHeight=19
$s.Range('A8:H11').RowHeight=21
$s.Range('A13').RowHeight=7
$s.Range('A14:H18').UnMerge()
$caption=$s.Range('A15').Formula
$s.Range('A14:H18').Clear() | Out-Null
Set-SummaryBlock 'A14:D14' 'SOURCE ROWS    /    Share of visible total' $purple $white 11
Set-SummaryBlock 'E14:H14' 'EXCLUSIONS    /    Share of excluded rows' $purple $white 11
foreach($i in 0..3){
 $row=15+$i
 foreach($side in 0,1){
  if($side){
   $label=@('Held','Vacant labels','Duplicate','Link review')[$i]
   $expr=@('E12','D12','F12','G12')[$i]
   $total='E4'
   $first='E';$mid='F';$end='G';$last='H'
   $color=@(0x8525F7,$cyan,$orange,0xEB6325)[$i]
  }else{
   $label=@('Listed','Held','Vacant labels','Other checks')[$i]
   $expr=@('C12','E12','D12','SUM(F12:G12)')[$i]
   $total='A4'
   $first='A';$mid='B';$end='C';$last='D'
   $color=@($violet,0x8525F7,$cyan,$orange)[$i]
  }
  Set-SummaryBlock "$first$row" $label $white $purple 10
  $formula='=IF({0}=0,"—",{1}&" ("&TEXT({1}/{0},"0.0%")&")")' -f $total,$expr
  Set-SummaryBlock "$last$row" $formula $white $purple 10
  $track=$s.Range("$mid$row`:$end$row")
  $track.Merge()
  $track.Interior.Color=$paper
  $track.Cells.Item(1,1).Formula="=IFERROR($expr/$total,0)"
  $bar=$track.FormatConditions.AddDatabar()
  $bar.MinPoint.Modify(0,0)
  $bar.MaxPoint.Modify(0,1)
  $bar.BarFillType=0
  $bar.BarColor.Color=$color
  $bar.ShowValue=$false
 }
}
$s.Range('A15:H18').RowHeight=23
Set-SummaryBlock 'A19:H19' $caption $paper $purple 11
$s.Range('A19').RowHeight=26
Set-SummaryBlock 'A21:H21' 'Other checks cover duplicates and unresolved links. A vacant label marks a berth without a vessel entry.' $white $purple 10
Set-SummaryBlock 'A22:H22' 'Only 19 December was captured. Ships may appear more than once. Queue size and trends are unavailable.' $paper $purple 10
$s.Range('A21:A22').RowHeight=21
$s.PageSetup.PrintArea='$A$1:$H$22'
$s.PageSetup.Orientation=2
$s.PageSetup.Zoom=$false
$s.PageSetup.FitToPagesWide=1
$s.PageSetup.FitToPagesTall=1

Set-SummaryBlock 'H7' 'Listed %' $purple $white 10
foreach($j in 8..12){
 $shade=if($j -eq 12){$cyan}elseif($j%2){$paper}else{$white}
 Set-SummaryBlock "H$j" ('=IFERROR(C{0}/B{0},"—")' -f $j) $shade $purple 10
 $s.Range("H$j").NumberFormat='0.0%'
}
