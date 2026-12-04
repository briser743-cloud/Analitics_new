Attribute VB_Name = "SheetFocus"
Option Explicit

Public Sub SelectA1(ByVal ws As Worksheet)
    On Error Resume Next
    Application.CutCopyMode = False
    ws.Activate
    ws.Range("A1").Select
    On Error GoTo 0
End Sub
