Attribute VB_Name = "modValidation"
Option Explicit

Public Sub ValidateSummary(ByVal mode As String)
    Dim schedule As ListObject, expected As Long
    Set schedule = ThisWorkbook.Worksheets("Vessel Schedule").ListObjects(1)
    expected = IIf(mode = "Sample", 3, 161)
    If schedule.ListRows.Count <> expected Then Err.Raise 5, , "Restore the original schedule."
    If InStr(1, schedule.DataBodyRange.Cells(1, 8).Value2, mode & "-Apapa-") <> 1 Then Err.Raise 5, , "Mixed data sources."
    If ThisWorkbook.Worksheets("Reports").Range("D13").Value2 <> expected Then Err.Raise 5, , "Source count mismatch."
End Sub
