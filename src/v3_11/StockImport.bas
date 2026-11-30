Attribute VB_Name = "StockImport"
Option Explicit
Private busy As Boolean
Private Const SETTINGS_KEY As String = "HKCU\Software\Comp4\StockImport\LastFile"
Public Sub LoadStock()
    Dim failed As Boolean, failure As String, filePath As String
    Dim oldEvents As Boolean, oldScreen As Boolean, oldAlerts As Boolean
    Dim oldCalc As Long, oldInteractive As Boolean, oldCursor As Long, oldStatus As Variant
    If busy Then Exit Sub
    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating
    oldAlerts = Application.DisplayAlerts
    oldCalc = Application.Calculation
    oldInteractive = Application.Interactive
    oldCursor = Application.Cursor
    oldStatus = Application.StatusBar
    On Error GoTo FailedLoad
    failed = True
    busy = True
    filePath = ResolveStockPath()
    If Len(filePath) = 0 Then GoTo Done
    Application.Interactive = False
    CatalogProgress.ShowProgress filePath, "Загрузка остатков"
    Application.Cursor = xlWait
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    main.ImportTempFile failed, filePath
    If failed Then GoTo Done
    CatalogProgress.UpdateProgress 5, "Обрабатываю остатки..."
    Comp4Values.PrepareStock
    CatalogProgress.UpdateProgress 6, "Обновляю показатели Fprice..."
    Comp4Values.RefreshFprice
    RememberStockPath filePath
    CatalogProgress.UpdateProgress 7, "Завершаю загрузку..."
Done:
    On Error Resume Next
    Application.Calculation = oldCalc
    Application.Cursor = oldCursor
    Application.Interactive = oldInteractive
    CatalogProgress.CloseProgress
    Application.StatusBar = oldStatus
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    Application.DisplayAlerts = oldAlerts
    busy = False
    On Error GoTo 0
    If Len(failure) > 0 Then
        Comp4Values.Comp4Message failure, vbExclamation, "Загрузка остатков"
    ElseIf Not failed Then
        ThisWorkbook.Worksheets("AxStockForecast").Activate
    End If
    Exit Sub
FailedLoad:
    failure = Err.description
    Resume Done
End Sub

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


Public Function StockFilePath() As String
    Dim saved As String
    On Error Resume Next
    saved = DecodeFolder(CStr(CreateObject("WScript.Shell").RegRead(SETTINGS_KEY)))
    On Error GoTo 0
    If Len(saved) = 0 Then saved = ThisWorkbook.path & Application.PathSeparator & "tempSheet.xlsx"
    StockFilePath = saved
End Function

Public Sub RememberStockPath(ByVal filePath As String)
    CreateObject("WScript.Shell").RegWrite SETTINGS_KEY, EncodeFolder(filePath), "REG_SZ"
End Sub

Public Function CreateStockDialog(ByVal missingPath As String) As Object
    Dim picker As Object, folder As String, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    folder = fso.GetParentFolderName(missingPath)
    If Not fso.FolderExists(folder) Then folder = ThisWorkbook.path
    If Len(folder) = 0 Then folder = Application.DefaultFilePath
    Set picker = Application.FileDialog(3)
    With picker
        .title = "Файл tempSheet не найден — укажите файл остатков"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Книги Excel (*.xlsx)", "*.xlsx"
        .FilterIndex = 1
        .InitialFileName = folder & Application.PathSeparator & "tempSheet.xlsx"
    End With
    Set CreateStockDialog = picker
End Function

Public Function ResolveStockPath() As String
    Dim path As String, picker As Object, fso As Object
    path = StockFilePath()
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(path) Then
        ResolveStockPath = path
        Exit Function
    End If
    Set picker = CreateStockDialog(path)
    If picker.Show <> -1 Then Exit Function
    path = CStr(picker.SelectedItems(1))
    If Not fso.FileExists(path) Then Err.Raise vbObjectError + 601, "ResolveStockPath", "Файл не найден: " & path
    If LCase$(fso.GetExtensionName(path)) <> "xlsx" Then Err.Raise vbObjectError + 602, "ResolveStockPath", "Выберите файл остатков в формате .xlsx."
    ResolveStockPath = path
End Function
