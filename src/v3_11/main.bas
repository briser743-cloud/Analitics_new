Attribute VB_Name = "main"
Public first_row As Integer
Public endrow As Long, endrow2 As Long
Public diapozon_CN As String
Sub clear_sheet()
    If question <> "Yes" Then Exit Sub
    On Error GoTo failed
    Comp4Values.ResetFprice
    ThisWorkbook.Worksheets("Fprice").Activate
    Call gotovo
    Exit Sub
failed:
    Comp4Values.Comp4Message Err.description, vbExclamation, "Comp4"
End Sub
Function question() As String
Dim Msg, Style, title, Help, Ctxt, Response, MyString
Msg = "Вы уверены?"    ' Define message.
Style = vbYesNo Or vbCritical Or vbDefaultButton2    ' Define buttons.
title = "Вопрос"    ' Define title.
Ctxt = 1000    ' Define topic context.
        ' Display message.
Response = Comp4Values.Comp4Message(Msg, Style, title, Help, Ctxt)
If Response = vbYes Then    ' User chose Yes.
    question = "Yes"   ' Perform some action.
Else    ' User chose No.
    question = "No"    ' Perform some action.
End If
End Function
''''''''''''''''''''''''''''''''''
' Основная процедура обработки   '
''''''''''''''''''''''''''''''''''
Sub execute()
    If Not InputGuard.EnsureInputsLoaded() Then Exit Sub
    On Error GoTo failed
    Comp4Values.BuildFprice
    ThisWorkbook.Worksheets("Fprice").Activate
    Call gotovo
    Exit Sub
failed:
    Comp4Values.Comp4Message Err.description, vbExclamation, "Comp4"
End Sub
Sub make_sheet()
    If Not InputGuard.EnsureInputsLoaded() Then Exit Sub
Comp4Values.RefreshFprice
ThisWorkbook.Worksheets("Fprice").Activate
Dim name_newbook, name_bookactive, path As String
' создание отдельной книги  ,  копии  Fprice
name_bookactive = ActiveWorkbook.Name
Cells.Copy
Application.ScreenUpdating = False
  Workbooks.Add
  name_newbook = ActiveWorkbook.Name
Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Selection.PasteSpecial Paste:=xlPasteFormats, Operation:=xlNone, _
        SkipBlanks:=False, Transpose:=False
Application.ScreenUpdating = True
Range("A5").Select
    ActiveWindow.FreezePanes = True
ColumnLayout.ConstrainColumnC ActiveSheet, 0, ThisWorkbook.Worksheets("Fprice")
Call clear_row
Call gotovo
End Sub
Sub make_sheet2()
    If Not InputGuard.EnsureInputsLoaded() Then Exit Sub
Comp4Values.RefreshFprice
ThisWorkbook.Worksheets("Fprice").Activate
' формирование листа для дилеров
Dim name_newbook, name_bookactive, path As String
Dim i As Long
Application.ScreenUpdating = False
name_bookactive = ActiveWorkbook.Name
Cells.Copy
  Workbooks.Add
  name_newbook = ActiveWorkbook.Name
Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Selection.PasteSpecial Paste:=xlPasteFormats, Operation:=xlNone, _
        SkipBlanks:=False, Transpose:=False
' удаление лишних  столбцов
   Range("E:F,J:O,Q:V,Y:AD,AF:AK,AM:AR,AT:AY,BA:BF,BH:BM").Delete Shift:=xlToLeft
 ' перенос названия складов
Range("G2:O2").Copy
Range("G3:O3").PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
Range("E2:O2").ClearContents
' удаление лишнего  текста  и бордюров
  Range("E2:O2").Borders(xlEdgeTop).LineStyle = xlNone
  Range("E2:O2").Borders(xlInsideVertical).LineStyle = xlNone
  Range("E2:F2").UnMerge
  Range("E3").FormulaR1C1 = "Свободно ЦО"
  Range("F3").FormulaR1C1 = "Транзит ЦО"
    Range("E5:N10000").Replace What:="*", Replacement:="*", LookAt:=xlPart, SearchOrder:=xlByRows
  '  FormulaVersion:=xlReplaceFormula2
Range("E4:O4").ClearContents
Range("A5").Select
    ActiveWindow.FreezePanes = True
 Range("A6").Select
   i = 6
Do While Cells(i, 1).value <> ""
        i = i + 1
    Loop
' удаление строк Специального  предложения
diapozon_CN = "5:" & i - 1
Rows(diapozon_CN).Delete Shift:=xlUp
Application.ScreenUpdating = True
ColumnLayout.ConstrainColumnC ActiveSheet, 0, ThisWorkbook.Worksheets("Fprice")
Call clear_row
Call gotovo
End Sub
Sub clear_stock()
    StockImport.LoadStock
End Sub
Sub gotovo()
Range("A5").Select
Comp4Values.Comp4Message ("         Готово !!!")
End Sub
Sub status_bar(lr As Long)
' статус-бар  выполнения процедуры. принимает в процентах значения и выводит  их  в виде статус бара с процентами
    Dim lAllCnt As Long 'кол-во итераций
    Const lMaxQuad As Long = 30 'сколько квадратов выводить
    lAllCnt = 100
    Application.StatusBar = "Выполнено: " & Int(100 * lr / lAllCnt) & "%" & String(CLng(lMaxQuad * lr / lAllCnt), ChrW(9632)) & String(lMaxQuad - CLng(lMaxQuad * lr / lAllCnt), ChrW(9633))
        DoEvents
End Sub
' открытие новой версии Excel
Sub Run_New_Excel()
    If Not InputGuard.EnsureInputsLoaded() Then Exit Sub
Dim Newexcel As Object
Dim folderPath As String, filePath As String, filename As String
Application.StatusBar = " Открытие файла"
folderPath = ThisWorkbook.path & "\"
filename = "AxStockForecast.xlsm"
filePath = folderPath & filename
If Not FileExists(filePath) Then
        Comp4Values.Comp4Message "Файл " & filename & "не найден по  пути  " & vbCrLf & folderPath, vbExclamation
        Exit Sub
End If
    If IsFileLocked(filePath) Then
        Comp4Values.Comp4Message "Файл '" & filename & "' уже открыт! ", vbExclamation
        Exit Sub
    Else
Application.StatusBar = " Открытие файла " & filePath
    Set Newexcel = CreateObject("Excel.Application")
    With Newexcel
    .Visible = True  ' Делаем  видимым
        .WindowState = xlMaximized  ' разворачиваем  окно
        ' Открываем файл  в новом экземпляре
        .Workbooks.Open filePath
End With
Application.StatusBar = False
End If
End Sub
 ' импорт данных  из  временного  файла
Sub ImportTempFile(failedImport As Boolean, Optional ByVal selectedPath As String = "")
    Dim destinationSheet As Worksheet, tempWorkbook As Workbook
    Dim filePath As String, oldEvents As Boolean, oldScreen As Boolean, oldAlerts As Boolean
    Dim failure As String, openedHere As Boolean, candidate As Workbook
    Dim fso As Object, sameNameOpen As Boolean, openPath As String, temporaryPath As String, temporaryCreated As Boolean
    failedImport = True
    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating
    oldAlerts = Application.DisplayAlerts
    filePath = selectedPath
    If Len(filePath) = 0 Then filePath = ThisWorkbook.path & Application.PathSeparator & "tempSheet.xlsx"
    On Error GoTo failed
    If Not FileExists(filePath) Then
        Comp4Values.Comp4Message "Не найден файл:" & vbCrLf & filePath & vbCrLf & vbCrLf & _
            "Поместите tempSheet.xlsx в папку этой книги.", vbExclamation, "Импорт остатков"
        Exit Sub
    End If
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Set destinationSheet = ThisWorkbook.Worksheets("AxStockForecast")
    CatalogProgress.UpdateProgress 1, "Открываю tempSheet.xlsx..."
    Set fso = CreateObject("Scripting.FileSystemObject")
    For Each candidate In Application.Workbooks
        If StrComp(candidate.FullName, filePath, vbTextCompare) = 0 Then
            Set tempWorkbook = candidate
            Exit For
        ElseIf StrComp(candidate.Name, fso.GetFileName(filePath), vbTextCompare) = 0 Then
            sameNameOpen = True
        End If
    Next candidate
    If tempWorkbook Is Nothing Then
        openPath = filePath
        If sameNameOpen Then
            temporaryPath = fso.BuildPath(fso.GetSpecialFolder(2), "Comp4_stock_" & fso.GetTempName & ".xlsx")
            fso.CopyFile filePath, temporaryPath, False
            temporaryCreated = True
            openPath = temporaryPath
        End If
        Set tempWorkbook = Workbooks.Open(openPath, UpdateLinks:=0, ReadOnly:=True)
        openedHere = True
    End If
    CatalogProgress.UpdateProgress 2, "Подготавливаю лист AxStockForecast..."
    destinationSheet.Cells.Clear
    CatalogProgress.UpdateProgress 3, "Копирую данные и оформление..."
    tempWorkbook.Worksheets(1).UsedRange.Copy
    destinationSheet.Range("A1").PasteSpecial xlPasteAll
    CatalogProgress.UpdateProgress 4, "Настраиваю отображение столбцов..."
    ColumnLayout.ConstrainColumnC destinationSheet
    Application.CutCopyMode = False
    failedImport = False
Done:
    On Error Resume Next
    If openedHere Then tempWorkbook.Close SaveChanges:=False
    If temporaryCreated Then
        If fso.FileExists(temporaryPath) Then fso.DeleteFile temporaryPath, True
    End If
    Application.CutCopyMode = False
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    Application.DisplayAlerts = oldAlerts
    On Error GoTo 0
    If Len(failure) > 0 Then Err.Raise vbObjectError + 401, "ImportTempFile", failure
    Exit Sub
failed:
    failure = "Не удалось импортировать файл:" & vbCrLf & filePath & vbCrLf & Err.description
    Resume Done
End Sub
Function FileExists(ByVal filePath As String) As Boolean
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    FileExists = fso.FileExists(filePath)
End Function
Sub clear_row()
    Dim last As Long, row As Long, values As Variant
    last = Comp4Values.LastDataRow(ActiveSheet, 1, 66)
    If last < 5 Then Exit Sub
    If ActiveSheet.AutoFilterMode Then ActiveSheet.AutoFilterMode = False
    values = ActiveSheet.Range("B5:C" & last).Value2
    For row = UBound(values, 1) To 1 Step -1
        If Not IsError(values(row, 1)) And Not IsError(values(row, 2)) Then
            If Len(CStr(values(row, 1))) = 0 And Len(CStr(values(row, 2))) = 0 Then
                ActiveSheet.Rows(row + 4).Delete Shift:=xlUp
            End If
        End If
    Next row
End Sub
