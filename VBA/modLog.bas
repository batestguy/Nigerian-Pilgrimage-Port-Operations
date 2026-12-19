Attribute VB_Name = "modLog"
Option Explicit

Public Sub ReportProblem(ByVal task As String, ByVal detail As String)
    MsgBox task & " stopped. " & detail & " Keep the previous package and retry after correction.", vbExclamation, "Apapa"
End Sub

Public Sub Auto_Open()
    ThisWorkbook.Worksheets("Home").Activate
    ThisWorkbook.Worksheets("Home").Range("A21").Select
End Sub
