Attribute VB_Name = "modConfig"
Option Explicit

Public Function CheckedMode() As String
    Dim mode As String
    mode = ThisWorkbook.Worksheets("Home").Range("A27").Value2
    If mode <> "Sample" And mode <> "Public" Then Err.Raise 5, , "Invalid mode."
    If ThisWorkbook.Name <> mode & "-Operator-v1.xlsm" Then Err.Raise 5, , "Restore the original workbook name."
    If ThisWorkbook.Path <> ProjectRoot & "\" & mode & "\Reports" Then Err.Raise 5, , "Rebuild the controls in this location."
    If ThisWorkbook.Worksheets("Home").Range("B27").Value2 <> "v1" Then Err.Raise 5, , "Wrong workbook version."
    If Dir(ProjectRoot & "\Console.ps1") = "" Then Err.Raise 53, , "Restore the operator scripts."
    CheckedMode = mode
End Function

Public Function ProjectRoot() As String
    ProjectRoot = PilotFolder
End Function
