Attribute VB_Name = "ExportFast"
Option Explicit
Private exportBusy As Boolean
Public Sub RunBuild()
    Dim oldStatus As Variant, failure As String, success As Boolean
    If exportBusy Then Exit Sub
    If Not InputGuard.EnsureInputsLoaded() Then Exit Sub
    exportBusy = True
    oldStatus = Application.StatusBar
    On Error GoTo failed
    CatalogProgress.ShowProgress ThisWorkbook.Name, "Формирование прайса"
    CatalogProgress.UpdateProgress 1, "Читаю исходные данные..."
    Comp4Values.BuildFprice
    CatalogProgress.UpdateProgress 7, "Завершаю формирование прайса..."
    ThisWorkbook.Worksheets("Fprice").Activate
    success = True
Done:
    On Error Resume Next
    CatalogProgress.CloseProgress
    Application.StatusBar = oldStatus
    exportBusy = False
    On Error GoTo 0
    If Len(failure) > 0 Then
        Comp4Values.Comp4Message failure, vbExclamation, "Ошибка формирования"
    ElseIf success Then
        main.gotovo
    End If
    Exit Sub
failed:
    failure = "Не удалось сформировать прайс: " & Err.description
    Resume Done
End Sub

Public Sub BuildStage(ByVal step As Long, ByVal description As String)
    If exportBusy Then CatalogProgress.UpdateProgress step, description
End Sub

Public Sub RunExport(ByVal dealer As Boolean)
    Dim src As Worksheet, dst As Worksheet, newBook As Workbook
    Dim last As Long, i As Long, oldCalc As Long
    Dim oldEvents As Boolean, oldScreen As Boolean, oldAlerts As Boolean
    Dim oldStatus As Variant, failure As String, success As Boolean
    If exportBusy Then Exit Sub
    If Not InputGuard.EnsureInputsLoaded() Then Exit Sub
    exportBusy = True
    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating
    oldAlerts = Application.DisplayAlerts
    oldStatus = Application.StatusBar
    On Error GoTo failed
    If dealer Then
        CatalogProgress.ShowProgress ThisWorkbook.Name, "Подготовка прайса для дилеров"
    Else
        CatalogProgress.ShowProgress ThisWorkbook.Name, "Подготовка полного прайса"
    End If
    CatalogProgress.UpdateProgress 1, "Обновляю данные прайса..."
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Comp4Values.RefreshFprice
    Set src = ThisWorkbook.Worksheets("Fprice")
    last = Comp4Values.LastDataRow(src, 1, 51)
    If last < 5 Then last = 5
    CatalogProgress.UpdateProgress 2, "Создаю новую книгу..."
    src.Range("A1:AY" & last).Copy
    Set newBook = Workbooks.Add
    Set dst = newBook.Worksheets(1)
    CatalogProgress.UpdateProgress 3, "Копирую данные и оформление..."
    dst.Range("A1").PasteSpecial Paste:=xlPasteValues
    dst.Range("A1").PasteSpecial Paste:=xlPasteFormats
    dst.Range("A1").PasteSpecial Paste:=xlPasteColumnWidths
    Application.CutCopyMode = False
    dst.Activate
    If dealer Then
        CatalogProgress.UpdateProgress 4, "Готовлю столбцы для дилеров..."
        dst.Range("E:F,J:O,Q:V,Y:AD,AF:AK,AM:AR,AT:AY,BA:BF,BH:BM").Delete Shift:=xlToLeft
        dst.Range("G2:O2").Copy
        dst.Range("G3:O3").PasteSpecial Paste:=xlPasteValues
        dst.Range("E2:O2").ClearContents
        dst.Range("E2:O2").Borders(xlEdgeTop).LineStyle = xlNone
        dst.Range("E2:O2").Borders(xlInsideVertical).LineStyle = xlNone
        dst.Range("E2:F2").UnMerge
        dst.Range("E3").value = "Свободно ЦО"
        dst.Range("F3").value = "Транзит ЦО"
        If last >= 5 Then
            If last > 10000 Then last = 10000
            dst.Range("E5:N" & last).Replace What:="*", Replacement:="*", LookAt:=xlPart, SearchOrder:=xlByRows
        End If
        dst.Range("E4:O4").ClearContents
        i = 6
        Do While dst.Cells(i, 1).value <> ""
            i = i + 1
        Loop
        dst.Rows("5:" & i - 1).Delete Shift:=xlUp
    Else
        CatalogProgress.UpdateProgress 4, "Подготавливаю полный прайс..."
    End If
    dst.Range("A5").Select
    ActiveWindow.FreezePanes = True
    CatalogProgress.UpdateProgress 5, "Настраиваю высоту строк..."
    ColumnLayout.ConstrainColumnC dst, 0, src
    CatalogProgress.UpdateProgress 6, "Удаляю пустые строки..."
    main.clear_row
    CatalogProgress.UpdateProgress 7, "Завершаю обработку..."
    success = True
Done:
    On Error Resume Next
    Application.CutCopyMode = False
    Application.DisplayAlerts = oldAlerts
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    CatalogProgress.CloseProgress
    Application.StatusBar = oldStatus
    exportBusy = False
    On Error GoTo 0
    If Len(failure) > 0 Then
        Comp4Values.Comp4Message failure, vbExclamation, "Ошибка выгрузки"
    ElseIf success Then
        main.gotovo
    End If
    Exit Sub
failed:
    failure = "Не удалось подготовить прайс: " & Err.description
    Resume Done
End Sub

Public Sub CleanupProgress(ByVal remaining As Long, ByVal total As Long)
    If Not exportBusy Then Exit Sub
    If total > 0 Then
        CatalogProgress.UpdateProgress 6, "Удаляю пустые строки: проверено " & CStr((total - remaining) * 100 \ total) & "%."
    End If
End Sub
