Attribute VB_Name = "ComplectPicker"
Option Explicit
Private importBusy As Boolean

Private Const SETTINGS_KEY As String = "HKCU\Software\Comp4\ComplectImport\LastFolder"

Private Function HeaderText(ByVal value As Variant) As String
    If IsError(value) Or IsNull(value) Or IsEmpty(value) Then Exit Function
    HeaderText = LCase$(Trim$(CStr(value)))
End Function

Private Function CatalogSourceSheet(ByVal sourceBook As Workbook) As Worksheet
    Dim candidate As Worksheet, row As Long
    For Each candidate In sourceBook.Worksheets
        For row = 1 To 20
            If HeaderText(candidate.Cells(row, 2).Value2) = "code" And _
               HeaderText(candidate.Cells(row, 3).Value2) = "description" And _
               (HeaderText(candidate.Cells(row, 15).Value2) = "cost" Or _
                (HeaderText(candidate.Cells(row, 4).Value2) = "webprice1" And _
                 HeaderText(candidate.Cells(row, 6).Value2) = "d3")) Then
                Set CatalogSourceSheet = candidate
                Exit Function
            End If
        Next row
    Next candidate
    Err.Raise vbObjectError + 505, "CatalogSourceSheet", _
        "В файле не найден лист каталога с заголовками Code, Description и COST либо WebPrice1/D3:" & vbCrLf & sourceBook.FullName
End Function

Private Function CatalogDataRange(ByVal ws As Worksheet) As Range
    Dim lastRow As Range, lastColumn As Range
    Set lastRow = ws.Cells.Find(What:="*", LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    Set lastColumn = ws.Cells.Find(What:="*", LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    If lastRow Is Nothing Or lastColumn Is Nothing Then Err.Raise vbObjectError + 504, "CatalogDataRange", "Выбранный лист не содержит данных."
    Set CatalogDataRange = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow.row, lastColumn.Column))
End Function

Private Function EncodeFolder(ByVal value As String) As String
    Dim i As Long
    EncodeFolder = "u16:"
    For i = 1 To Len(value)
        EncodeFolder = EncodeFolder & Right$("0000" & Hex$(AscW(Mid$(value, i, 1)) And &HFFFF&), 4)
    Next i
End Function

Private Function DecodeFolder(ByVal value As String) As String
    Dim i As Long
    If Left$(value, 4) <> "u16:" Then
        DecodeFolder = value
        Exit Function
    End If
    If (Len(value) - 4) Mod 4 <> 0 Then Exit Function
    On Error GoTo InvalidValue
    For i = 5 To Len(value) Step 4
        DecodeFolder = DecodeFolder & ChrW$(CLng("&H" & Mid$(value, i, 4)))
    Next i
    Exit Function
InvalidValue:
    DecodeFolder = vbNullString
End Function

Public Function CatalogFolder() As String
    Dim saved As String, fso As Object, shell As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set shell = CreateObject("WScript.Shell")
    On Error Resume Next
    saved = DecodeFolder(CStr(shell.RegRead(SETTINGS_KEY)))
    On Error GoTo 0
    If Len(saved) > 0 Then
        If fso.FolderExists(saved) Then CatalogFolder = saved
    End If
    If Len(CatalogFolder) = 0 Then CatalogFolder = ThisWorkbook.path
    If Len(CatalogFolder) = 0 Then CatalogFolder = Application.DefaultFilePath
    If Right$(CatalogFolder, 1) <> Application.PathSeparator Then CatalogFolder = CatalogFolder & Application.PathSeparator
End Function

Public Sub RememberCatalogFolder(ByVal folderPath As String)
    Dim fso As Object, shell As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then Err.Raise vbObjectError + 510, "RememberCatalogFolder", "Папка не найдена: " & folderPath
    Set shell = CreateObject("WScript.Shell")
    shell.RegWrite SETTINGS_KEY, EncodeFolder(folderPath), "REG_SZ"
End Sub

Public Function CreateCatalogDialog() As Object
    Dim picker As Object
    Set picker = Application.FileDialog(3)
    With picker
        .title = "Выберите Excel-файл каталога для Complect_FERPA"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Книги Excel", "*.xls;*.xlsx;*.xlsm;*.xlsb"
        .FilterIndex = 1
        .InitialFileName = CatalogFolder()
    End With
    Set CreateCatalogDialog = picker
End Function

Public Sub LoadSelectedComplect()
    Dim picker As Object, filePath As String, fso As Object
    On Error GoTo failed
    If importBusy Then Exit Sub
    Set picker = CreateCatalogDialog()
    If picker.Show <> -1 Then Exit Sub
    filePath = CStr(picker.SelectedItems(1))
    Set fso = CreateObject("Scripting.FileSystemObject")
    RememberCatalogFolder fso.GetParentFolderName(filePath)
    filePath = ImportChosenComplect(filePath)
    ThisWorkbook.Worksheets("Complect_FERPA").Activate
    Exit Sub
failed:
    Comp4Values.Comp4Message Err.description, vbExclamation, "Загрузка каталога"
End Sub

Public Function ImportChosenComplect(ByVal filePath As String) As String
    Dim sourceBook As Workbook, candidate As Workbook, extension As String
    Dim target As Worksheet, sourceRange As Range, destination As Range
    Dim data As Variant, row As Long, col As Long, numberFormat As Variant
    Dim openedHere As Boolean, oldEvents As Boolean, oldScreen As Boolean
    Dim oldAlerts As Boolean, oldSecurity As Long
    Dim oldCalculation As Long, oldInteractive As Boolean, oldCursor As Long, oldStatus As Variant
    Dim failureNumber As Long, failureText As String
    Dim fso As Object, sameNameOpen As Boolean, openPath As String, temporaryPath As String, temporaryCreated As Boolean
    If importBusy Then Err.Raise vbObjectError + 520, "ImportChosenComplect", "Загрузка уже выполняется."
    oldCalculation = Application.Calculation
    oldInteractive = Application.Interactive
    oldCursor = Application.Cursor
    oldStatus = Application.StatusBar
    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating
    oldAlerts = Application.DisplayAlerts
    oldSecurity = Application.AutomationSecurity
    On Error GoTo failed
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(filePath) Then Err.Raise vbObjectError + 511, "ImportChosenComplect", "Файл не найден: " & filePath
    If StrComp(filePath, ThisWorkbook.FullName, vbTextCompare) = 0 Then Err.Raise vbObjectError + 512, "ImportChosenComplect", "Выберите файл каталога, а не саму книгу Comp4."
    extension = LCase$(fso.GetExtensionName(filePath))
    If extension <> "xls" And extension <> "xlsx" And extension <> "xlsm" And extension <> "xlsb" Then _
        Err.Raise vbObjectError + 513, "ImportChosenComplect", "Выберите книгу Excel (.xls, .xlsx, .xlsm или .xlsb)."
    importBusy = True
    Application.Interactive = False
    CatalogProgress.ShowProgress filePath
    Application.Cursor = xlWait
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Set fso = CreateObject("Scripting.FileSystemObject")
    CatalogProgress.UpdateProgress 1, "Открываю выбранный файл..."
    For Each candidate In Application.Workbooks
        If StrComp(candidate.FullName, filePath, vbTextCompare) = 0 Then
            Set sourceBook = candidate
            Exit For
        ElseIf StrComp(candidate.Name, fso.GetFileName(filePath), vbTextCompare) = 0 Then
            sameNameOpen = True
        End If
    Next candidate
    If sourceBook Is Nothing Then
        openPath = filePath
        If sameNameOpen Then
            temporaryPath = fso.BuildPath(fso.GetSpecialFolder(2), _
                "Comp4_catalog_" & fso.GetBaseName(fso.GetTempName) & "." & fso.GetExtensionName(filePath))
            fso.CopyFile filePath, temporaryPath, False
            temporaryCreated = True
            openPath = temporaryPath
        End If
        Application.AutomationSecurity = 3
        Set sourceBook = Application.Workbooks.Open(openPath, UpdateLinks:=0, ReadOnly:=True)
        If sourceBook Is Nothing Then Err.Raise vbObjectError + 506, "ImportChosenComplect", _
            "Excel не открыл файл каталога:" & vbCrLf & filePath
        openedHere = True
        Application.AutomationSecurity = oldSecurity
    End If
    CatalogProgress.UpdateProgress 2, "Нахожу лист каталога..."
    If sourceBook.Worksheets.Count = 0 Then Err.Raise vbObjectError + 503, "ImportChosenComplect", "В файле нет листов: " & filePath
    Set sourceRange = CatalogDataRange(CatalogSourceSheet(sourceBook))
    CatalogProgress.UpdateProgress 3, "Читаю " & CStr(sourceRange.Rows.Count) & " строк каталога..."
    If openedHere And oldCalculation <> xlCalculationManual Then sourceRange.Worksheet.Calculate
    data = sourceRange.Value2
    For row = 1 To UBound(data, 1)
        For col = 1 To UBound(data, 2)
            If VarType(data(row, col)) = vbString Then
                If Len(data(row, col)) > 0 Then
                    data(row, col) = "'" & data(row, col)
                Else
                    data(row, col) = Empty
                End If
            End If
        Next col
        If row Mod 1000 = 0 Then CatalogProgress.UpdateProgress 3, "Подготовлено строк: " & CStr(row) & " из " & CStr(UBound(data, 1))
    Next row
    CatalogProgress.UpdateProgress 4, "Подготавливаю лист Complect_FERPA..."
    Set target = ThisWorkbook.Worksheets("Complect_FERPA")
    target.UsedRange.UnMerge
    target.UsedRange.ClearContents
    ColumnLayout.ConstrainColumnC target, sourceRange.row + sourceRange.Rows.Count - 1
    Set destination = target.Cells(sourceRange.row, sourceRange.Column)
    CatalogProgress.UpdateProgress 5, "Записываю данные на лист..."
    destination.Resize(UBound(data, 1), UBound(data, 2)).Value2 = data
    CatalogProgress.UpdateProgress 6, "Настраиваю столбцы..."
    For col = 1 To sourceRange.Columns.Count
        target.Columns(sourceRange.Column + col - 1).ColumnWidth = sourceRange.Columns(col).ColumnWidth
        numberFormat = sourceRange.Columns(col).numberFormat
        If Not IsNull(numberFormat) Then
            destination.Offset(0, col - 1).Resize(sourceRange.Rows.Count, 1).numberFormat = numberFormat
        End If
    Next col
    If openedHere Then
        sourceBook.Close SaveChanges:=False
        openedHere = False
    End If
    CatalogProgress.UpdateProgress 7, "Обновляю показатели Fprice..."
    Comp4Values.RefreshFprice
    ImportChosenComplect = filePath
Done:
    On Error Resume Next
    If openedHere Then sourceBook.Close SaveChanges:=False
    If temporaryCreated Then
        If Not fso Is Nothing Then
            If fso.FileExists(temporaryPath) Then fso.DeleteFile temporaryPath, True
        End If
    End If
    CatalogProgress.UpdateProgress 7, "Завершаю загрузку..."
    Application.Calculation = oldCalculation
    Application.Cursor = oldCursor
    Application.Interactive = oldInteractive
    CatalogProgress.CloseProgress
    Application.StatusBar = oldStatus
    importBusy = False
    Application.CutCopyMode = False
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    Application.DisplayAlerts = oldAlerts
    Application.AutomationSecurity = oldSecurity
    On Error GoTo 0
    If failureNumber <> 0 Then Err.Raise failureNumber, "ComplectPicker.ImportChosenComplect", failureText
    Exit Function
failed:
    failureNumber = Err.Number
    failureText = Err.description
    Resume Done
End Function
