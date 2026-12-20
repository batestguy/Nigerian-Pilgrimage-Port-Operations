$publicTemplateHash='7F6B917BDF8DB4804265D8FDA82235849A9C5BB7060752EB1B5693B6BA629221'
function Set-PublicStamp($Sheet,[string]$Capture,[string]$Banner,[string]$Reference) {
    if ($Capture -cne 'Public-Apapa-20261219T074931Z') { throw 'Unexpected public capture' }
    foreach ($offset in 0,24,48) {
        $r=$offset+5
        $line=$Sheet.Range("A$r")
        if ($line.Text -cnotmatch "^Run ID\s+$Capture$" -or $Sheet.Range("A$($r-2)").Text -notlike 'DRAFT*') {
            throw "Unexpected template at row $r"
        }
        $decision=$Sheet.Range("A$($r-2)")
        $decision.Value2=$Banner
        $decision.MergeArea.ShrinkToFit=$true
        # The PDF needs room for the review ID in place of the Excel navigation links.
        $band=$Sheet.Range("A${r}:H$r")
        $band.Hyperlinks.Delete()
        $band.UnMerge()
        $band.ClearContents() | Out-Null
        $band.Merge()
        $band.Interior.Color=0xFFF1F5
        $band.Font.Color=0x4C1423
        $band.Font.Size=10
        $band.ShrinkToFit=$true
        $line.Value2="$Capture | Review $Reference"
    }
}
