VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ЭтаКнига"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Workbook_Open()
    On Error GoTo failed
    ThisWorkbook.Worksheets("Настройка столбцов").Visible = xlSheetHidden
    Comp4Values.RefreshFprice
    Exit Sub
failed:
    Application.EnableEvents = True
    Comp4Values.Comp4Message "Не удалось обновить Fprice: " & Err.description, vbExclamation, "Comp4"
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal target As Range)
    If Comp4Values.Comp4Busy Then Exit Sub
    If Sh.Name = "Fprice" Then
        Dim changed As Range, cell As Range
        Set changed = Application.Intersect(target, Sh.Range("A5:A" & Sh.Rows.count))
        If changed Is Nothing Then Exit Sub
        On Error GoTo failed
        Application.EnableEvents = False
        For Each cell In changed.Cells
            Sh.Cells(cell.row, 52).Value2 = cell.Value2
            Sh.Cells(cell.row, 53).ClearContents
        Next cell
        Application.EnableEvents = True
    ElseIf Sh.Name <> "AxStockForecast" And Sh.Name <> "Complect_FERPA" Then
        Exit Sub
    End If
    On Error GoTo failed
    Comp4Values.RefreshFprice
    Exit Sub
failed:
    Application.EnableEvents = True
    Comp4Values.Comp4Message "Не удалось обновить Fprice: " & Err.description, vbExclamation, "Comp4"
End Sub

