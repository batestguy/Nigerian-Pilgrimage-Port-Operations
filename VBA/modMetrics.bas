Attribute VB_Name = "modMetrics"
Option Explicit

Public Sub UpdateSummary()
    ThisWorkbook.Worksheets("Executive Summary").Calculate
    ThisWorkbook.Worksheets("Performance").Calculate
End Sub
