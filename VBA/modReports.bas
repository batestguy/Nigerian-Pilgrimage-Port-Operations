Attribute VB_Name = "modReports"
Option Explicit

Public Sub PreviewDraft()
    On Error GoTo Failed
    ThisWorkbook.Worksheets("Reports").PrintPreview
    Exit Sub
Failed:
    ReportProblem "Preview", Err.Description
End Sub

Public Sub ExportApproved()
    RunOperation "Export"
End Sub
