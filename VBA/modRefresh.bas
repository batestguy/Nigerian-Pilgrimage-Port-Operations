Attribute VB_Name = "modRefresh"
Option Explicit

Public Sub RefreshAndValidate()
    RunOperation "Refresh"
End Sub

Public Sub RunOperation(ByVal task As String)
    Static busy As Boolean
    Dim events As Boolean, screen As Boolean, calc As XlCalculation
    Dim mode As String, cmd As String, rc As Long, problem As String
    If busy Then Exit Sub
    events = Application.EnableEvents
    screen = Application.ScreenUpdating
    calc = Application.Calculation
    On Error GoTo Failed
    busy = True
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    mode = CheckedMode()
    ValidateSummary mode
    Select Case task
        Case "Refresh", "Submit", "Decide", "History", "Export"
        Case Else
            Err.Raise 5, , "Unknown operation."
    End Select
    cmd = Chr(34) & PilotShell & Chr(34)
    cmd = cmd & " -NoProfile -File " & Chr(34) & ProjectRoot & "\Console.ps1" & Chr(34) & " " & mode & " " & task
    rc = CreateObject("WScript.Shell").Run(cmd, 1, True)
    If rc <> 0 Then Err.Raise 5, , "Action stopped. Check Operations history and folder access."
    UpdateSummary
    GoTo Restore
Failed:
    problem = Err.Description
Restore:
    On Error Resume Next
    Application.Calculation = calc
    Application.ScreenUpdating = screen
    Application.EnableEvents = events
    busy = False
    On Error GoTo 0
    If Len(problem) > 0 Then ReportProblem task, problem
End Sub
