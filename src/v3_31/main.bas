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
Sub execute()
    ExportFast.RunBuild
End Sub
Sub make_sheet()
    ExportFast.RunExport False
End Sub
Sub make_sheet2()
    ExportFast.RunExport True
End Sub
Sub clear_stock()
    StockImport.LoadStock
End Sub
Sub gotovo()
Range("A5").Select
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
    Dim ws As Worksheet, last As Long, values As Variant, r As Long
    Dim batch As Range, count As Long
    Set ws = ActiveSheet
    last = Comp4Values.LastDataRow(ws, 1, 66)
    If last < 5 Then Exit Sub
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    values = ws.Range("B5:C" & last).Value2
    For r = UBound(values, 1) To 1 Step -1
        If Not IsError(values(r, 1)) And Not IsError(values(r, 2)) Then
            If Len(CStr(values(r, 1))) = 0 And Len(CStr(values(r, 2))) = 0 Then
                If batch Is Nothing Then
                    Set batch = ws.Rows(r + 4)
                Else
                    Set batch = Application.Union(batch, ws.Rows(r + 4))
                End If
                count = count + 1
                If count = 100 Then
                    batch.Delete Shift:=xlUp
                    Set batch = Nothing
                    count = 0
                End If
            End If
        End If
        If r Mod 1000 = 0 Then ExportFast.CleanupProgress r, UBound(values, 1)
    Next r
    If Not batch Is Nothing Then batch.Delete Shift:=xlUp
End Sub
