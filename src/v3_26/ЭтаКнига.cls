Attribute VB_Name = "ЭтаКнига"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit

Private Sub Workbook_Open()
    On Error GoTo failed
    ThisWorkbook.Worksheets("Настройка столбцов").Visible = xlSheetHidden
    Comp4Values.RefreshFprice
    Exit Sub
failed:
    Comp4Values.Comp4Message "Не удалось обновить Fprice: " & Err.description, vbExclamation, "Comp4"
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal target As Range)
    If Comp4Values.Comp4Busy Then Exit Sub
    If Sh.Name = "Fprice" Then
        If Application.Intersect(target, Sh.Range("A5:A" & Sh.Rows.count)) Is Nothing Then Exit Sub
    ElseIf Sh.Name <> "AxStockForecast" And Sh.Name <> "Complect_FERPA" Then
        Exit Sub
    End If
    On Error GoTo failed
    Comp4Values.RefreshFprice
    Exit Sub
failed:
    Comp4Values.Comp4Message "Не удалось обновить Fprice: " & Err.description, vbExclamation, "Comp4"
End Sub
