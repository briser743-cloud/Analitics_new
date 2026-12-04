Attribute VB_Name = "SourceReset"
Option Explicit

Public Sub ClearStock()
    ClearSource "AxStockForecast", "Пустой AxStockForecast", "остатки, продажи и транзит"
End Sub

Public Sub ClearCatalog()
    ClearSource "Complect_FERPA", "Пустой Complect_FERPA", "каталог"
End Sub

Private Sub ClearSource(ByVal sourceName As String, ByVal templateName As String, ByVal description As String)
    Dim ws As Worksheet, template As Worksheet, lastCol As Long, lastRow As Long
    Dim i As Long, cleared As Boolean, failure As String
    Dim oldEvents As Boolean, oldScreen As Boolean, oldStatus As Variant
    If Comp4Values.Comp4Message("Очистить загруженные данные: " & description & "?" & vbCrLf & _
        "Данные на этом листе будут удалены.", vbYesNo Or vbQuestion Or vbDefaultButton2, _
        "Подтверждение очистки") <> vbYes Then
        SheetFocus.SelectA1 ThisWorkbook.Worksheets(sourceName)
        Exit Sub
    End If
    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating
    oldStatus = Application.StatusBar
    On Error GoTo failed
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.StatusBar = "Очищаю " & description & "..."
    Set ws = ThisWorkbook.Worksheets(sourceName)
    Set template = ThisWorkbook.Worksheets(templateName)
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.UsedRange.UnMerge
    ws.UsedRange.Clear
    template.UsedRange.Copy
    ws.Range("A1").PasteSpecial Paste:=xlPasteAll
    ws.Range("A1").PasteSpecial Paste:=xlPasteColumnWidths
    lastCol = template.UsedRange.Column + template.UsedRange.Columns.count - 1
    lastRow = template.UsedRange.row + template.UsedRange.Rows.count - 1
    For i = 1 To lastCol
        ws.Columns(i).Hidden = template.Columns(i).Hidden
    Next i
    For i = 1 To lastRow
        ws.Rows(i).RowHeight = template.Rows(i).RowHeight
        ws.Rows(i).Hidden = template.Rows(i).Hidden
    Next i
    Application.CutCopyMode = False
    cleared = True
    Comp4Values.RefreshFprice
Done:
    On Error Resume Next
    Application.CutCopyMode = False
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    Application.StatusBar = oldStatus
    On Error GoTo 0
    SheetFocus.SelectA1 ThisWorkbook.Worksheets(sourceName)
    If Len(failure) > 0 Then
        If cleared Then
            Comp4Values.Comp4Message "Лист очищен, но обновить Fprice не удалось: " & failure, _
                vbExclamation, "Очистка данных"
        Else
            Comp4Values.Comp4Message "Не удалось полностью очистить лист: " & failure, _
                vbExclamation, "Очистка данных"
        End If
    End If
    Exit Sub
failed:
    failure = Err.description
    Resume Done
End Sub
