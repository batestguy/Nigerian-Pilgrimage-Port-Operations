Attribute VB_Name = "modReview"
Option Explicit

Public Sub SubmitRun()
    If MsgBox("Submit this validated capture for review?", vbYesNo + vbDefaultButton2) = vbYes Then RunOperation "Submit"
End Sub

Public Sub RecordDecision()
    RunOperation "Decide"
End Sub
