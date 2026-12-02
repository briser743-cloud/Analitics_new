Attribute VB_Name = "Comp4Values"
Option Explicit

#If VBA7 Then
Private Declare PtrSafe Function NativeMessageBox Lib "user32" Alias "MessageBoxW" ( _
    ByVal owner As LongPtr, ByVal message As LongPtr, ByVal caption As LongPtr, ByVal flags As Long) As Long
#Else
Private Declare Function NativeMessageBox Lib "user32" Alias "MessageBoxW" ( _
    ByVal owner As Long, ByVal message As Long, ByVal caption As Long, ByVal flags As Long) As Long
#End If

Public Comp4Busy As Boolean
Private Const FIRST_DATA_ROW As Long = 5

Public Function Comp4Message(ByVal message As String, Optional ByVal buttons As VbMsgBoxStyle = vbOKOnly, _
    Optional ByVal title As String = "Comp4", Optional ByVal helpFile As Variant, Optional ByVal context As Variant) As VbMsgBoxResult
    Comp4Message = NativeMessageBox(Application.hWnd, StrPtr(message), StrPtr(title), CLng(buttons))
End Function

Public Function LastDataRow(ByVal ws As Worksheet, ByVal firstCol As Long, ByVal lastCol As Long) As Long
    Dim found As Range
    Set found = ws.Range(ws.Cells(1, firstCol), ws.Cells(ws.Rows.count, lastCol)).Find( _
        What:="*", After:=ws.Cells(1, firstCol), LookIn:=xlFormulas, LookAt:=xlPart, _
        SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)
    If Not found Is Nothing Then LastDataRow = found.row
End Function

Private Function KeyOf(ByVal value As Variant) As String
    If IsError(value) Or IsEmpty(value) Or IsNull(value) Then Exit Function
    If VarType(value) = vbString Then
        If Len(value) > 0 Then KeyOf = "T:" & value
    ElseIf IsNumberValue(value) Then
        KeyOf = "N:" & CStr(CDbl(value))
    ElseIf VarType(value) = vbBoolean Then
        KeyOf = "B:" & CStr(value)
    End If
End Function

Private Function IsNumberValue(ByVal value As Variant) As Boolean
    Select Case VarType(value)
        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
            IsNumberValue = True
    End Select
End Function

Private Function MakeIndex(ByRef data As Variant, ByVal keyColumn As Long) As Object
    Dim index As Object, r As Long, key As String
    Set index = CreateObject("Scripting.Dictionary")
    index.CompareMode = vbTextCompare
    For r = 1 To UBound(data, 1)
        key = KeyOf(data(r, keyColumn))
        If Len(key) > 0 Then
            If Not index.Exists(key) Then index.Add key, r
        End If
    Next r
    Set MakeIndex = index
End Function

Private Function SourceData(ByVal ws As Worksheet, ByVal maxCol As Long, ByVal keyCol As Long) As Variant
    Dim last As Long
    last = LastDataRow(ws, keyCol, keyCol)
    If last < 1 Then last = 1
    SourceData = ws.Range(ws.Cells(1, 1), ws.Cells(last, maxCol)).Value2
End Function

Private Function PriceValue(ByVal value As Variant) As Variant
    If IsEmpty(value) Then
        PriceValue = Empty
    ElseIf IsNumberValue(value) Then
        PriceValue = value
    Else
        PriceValue = Empty
    End If
End Function

Private Function NumericOrZero(ByVal value As Variant) As Double
    If IsNumberValue(value) Then NumericOrZero = CDbl(value)
End Function

Private Function RegionalValue(ByVal value As Variant) As Variant
    If IsError(value) Or IsEmpty(value) Or IsNull(value) Then Exit Function
    If IsNumberValue(value) Then
        If value = 0 Then Exit Function
    End If
    RegionalValue = value
End Function
Public Sub RefreshFprice()
    Dim price As Worksheet, stock As Variant, complect As Variant
    Dim stockIndex As Object, priceIndex As Object, keys As Variant, result As Variant
    Dim rules As Collection, rule As Variant, cols As Variant, value As Variant
    Dim idRules As Variant, identities As Variant, identifiers As Variant, groups As Variant, kind As Long, dest As Long
    Dim r As Long, j As Long, c As Long, sr As Long, pr As Long, last As Long
    Dim maxStock As Long, maxCatalog As Long, key As String, total As Double
    Dim oldEvents As Boolean, oldScreen As Boolean, errorNumber As Long, errorText As String
    If Comp4Busy Then Exit Sub
    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating
    On Error GoTo failed
    Set rules = MappingRules.LoadRules(maxStock, maxCatalog)
    idRules = IdentityMapping.LoadIdentityRules(maxStock, maxCatalog)
    Comp4Busy = True
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Set price = ThisWorkbook.Worksheets("Fprice")
    ThisWorkbook.Worksheets("Complect_FERPA").Calculate
    ThisWorkbook.Worksheets("AxStockForecast").Calculate
    stock = SourceData(ThisWorkbook.Worksheets("AxStockForecast"), maxStock, 7)
    complect = SourceData(ThisWorkbook.Worksheets("Complect_FERPA"), maxCatalog, 1)
    Set stockIndex = MakeIndex(stock, 7)
    Set priceIndex = MakeIndex(complect, 1)
    last = LastDataRow(price, 1, 53)
    If last < FIRST_DATA_ROW Then last = FIRST_DATA_ROW
    keys = price.Range("AZ5:AZ" & last).Value2
    identifiers = price.Range("A5:C" & last).Value2
    groups = price.Range("BA5:BA" & last).Value2
    If last = FIRST_DATA_ROW Then
        ReDim keys(1 To 1, 1 To 1)
        keys(1, 1) = price.Range("AZ5").Value2
    End If
    If last = FIRST_DATA_ROW Then
        ReDim groups(1 To 1, 1 To 1)
        groups(1, 1) = price.Range("BA5").Value2
    End If
    result = price.Range("D5:AY" & last).Value2
    For r = 1 To UBound(keys, 1)
        For c = 1 To UBound(result, 2)
            Select Case c + 3
                Case 15, 22, 23, 30, 37, 44, 51
                Case Else: result(r, c) = Empty
            End Select
        Next c
        If Len(KeyOf(keys(r, 1))) = 0 Then keys(r, 1) = identifiers(r, 1)
        key = KeyOf(keys(r, 1))
        sr = 0: pr = 0
        If Len(key) > 0 Then
            If priceIndex.Exists(key) Then pr = CLng(priceIndex(key))
            If stockIndex.Exists(key) Then sr = CLng(stockIndex(key))
            kind = 1
            If groups(r, 1) = "S" Then kind = 2
            If Len(CStr(groups(r, 1))) = 0 And sr > 0 And pr = 0 Then kind = 2
            If sr > 0 Or pr > 0 Then
            For dest = 1 To 3
                rule = idRules(kind, dest)
                If CLng(rule(0)) = 1 And sr > 0 Then
                    identifiers(r, dest) = stock(sr, CLng(rule(1)))
                ElseIf CLng(rule(0)) = 2 And pr > 0 Then
                    identifiers(r, dest) = complect(pr, CLng(rule(1)))
                Else
                    identifiers(r, dest) = Empty
                End If
            Next dest
            End If
            For Each rule In rules
                cols = rule(3)
                If (rule(1) = 1 And sr > 0) Or (rule(1) = 2 And pr > 0) Then
                    If rule(2) = 2 Then
                        total = 0
                        For j = LBound(cols) To UBound(cols)
                            If rule(1) = 1 Then
                                value = stock(sr, CLng(cols(j)))
                            Else
                                value = complect(pr, CLng(cols(j)))
                            End If
                            total = total + NumericOrZero(value)
                        Next j
                        If total <> 0 Then result(r, CLng(rule(0)) - 3) = total
                    Else
                        If rule(1) = 1 Then
                            value = stock(sr, CLng(cols(0)))
                        Else
                            value = complect(pr, CLng(cols(0)))
                        End If
                        Select Case CLng(rule(2))
                            Case 1: result(r, CLng(rule(0)) - 3) = PriceValue(value)
                            Case 3
                                If IsNumberValue(keys(r, 1)) Then _
                                    result(r, CLng(rule(0)) - 3) = RegionalValue(value)
                            Case 4: result(r, CLng(rule(0)) - 3) = value
                        End Select
                    End If
                End If
            Next rule
        End If
    Next r
    For r = 1 To UBound(result, 1)
        For c = 1 To UBound(result, 2)
            If VarType(result(r, c)) = vbString Then
                If Len(result(r, c)) > 0 Then result(r, c) = "'" & result(r, c)
            End If
        Next c
    Next r
    For r = 1 To UBound(identifiers, 1)
        For c = 1 To 3
            If VarType(identifiers(r, c)) = vbString Then
                If Len(identifiers(r, c)) > 0 Then identifiers(r, c) = "'" & identifiers(r, c)
            End If
        Next c
        If VarType(keys(r, 1)) = vbString Then
            If Len(keys(r, 1)) > 0 Then keys(r, 1) = "'" & keys(r, 1)
        End If
    Next r
    price.Range("AZ5:AZ" & last).Value2 = keys
    price.Range("A5:C" & last).Value2 = identifiers
    price.Range("D5:AY" & last).Value2 = result
    price.Range("C1").Value2 = CDbl(Date)
    price.Range("D1").Value2 = "'" & Format$(Now, "hh:mm")
    ColumnLayout.ConstrainColumnC price
Done:
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    Comp4Busy = False
    On Error GoTo 0
    If errorNumber <> 0 Then Err.Raise errorNumber, "Comp4Values.RefreshFprice", errorText
    Exit Sub
failed:
    errorNumber = Err.Number
    errorText = Err.description
    Resume Done
End Sub

Public Sub BuildFprice()
    Dim price As Worksheet, stock As Variant, complect As Variant, priceIndex As Object
    Dim output As Variant, ids As Variant, kinds As Variant, r As Long, j As Long, n As Long, targetRow As Long
    Dim lastSource As Long, lastOutput As Long, key As String
    Dim oldEvents As Boolean, oldScreen As Boolean, errorNumber As Long, errorText As String
    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating
    On Error GoTo failed
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    MappingRules.ValidateRules
    Set price = ThisWorkbook.Worksheets("Fprice")
    stock = SourceData(ThisWorkbook.Worksheets("AxStockForecast"), 104, 7)
    complect = SourceData(ThisWorkbook.Worksheets("Complect_FERPA"), 17, 1)
    ExportFast.BuildStage 2, "Индексирую каталог..."
    Set priceIndex = MakeIndex(complect, 1)
    For r = 10 To UBound(stock, 1)
        key = KeyOf(stock(r, 7))
        If Len(key) > 0 Then
            If Not priceIndex.Exists(key) Then n = n + 1
        End If
    Next r
    lastSource = LastDataRow(ThisWorkbook.Worksheets("Complect_FERPA"), 1, 3)
    If lastSource < 4 Then lastSource = 3
    ReDim output(1 To 1 + n + lastSource - 3, 1 To 3)
    ReDim ids(1 To UBound(output, 1), 1 To 1)
    ReDim kinds(1 To UBound(output, 1), 1 To 1)
    output(1, 2) = "Специальное предложение"
    targetRow = 1
    ExportFast.BuildStage 3, "Анализирую остатки..."
    For r = 10 To UBound(stock, 1)
        key = KeyOf(stock(r, 7))
        If Len(key) > 0 Then
            If Not priceIndex.Exists(key) Then
                targetRow = targetRow + 1
                ids(targetRow, 1) = stock(r, 7)
                kinds(targetRow, 1) = "S"
                output(targetRow, 1) = stock(r, 7)
                output(targetRow, 2) = stock(r, 8)
                output(targetRow, 3) = stock(r, 9)
            End If
        End If
    Next r
    ExportFast.BuildStage 4, "Собираю список товаров..."
    If lastSource >= 4 Then
        complect = ThisWorkbook.Worksheets("Complect_FERPA").Range("A4:C" & lastSource).Value2
        For r = 1 To UBound(complect, 1)
            targetRow = targetRow + 1
            ids(targetRow, 1) = complect(r, 1)
            kinds(targetRow, 1) = "M"
            For j = 1 To 3
                output(targetRow, j) = complect(r, j)
            Next j
        Next r
    End If
    lastOutput = LastDataRow(price, 1, 53)
    If lastOutput < 5 Then lastOutput = 5
    price.Range("A5:BA" & lastOutput).ClearContents
    If UBound(output, 1) > 9996 Then
        ThisWorkbook.Worksheets("Шаблон Fprice").Range("A5:AY5").Copy
        price.Range("A10001:AY" & UBound(output, 1) + 4).PasteSpecial xlPasteFormats
    End If
    For r = 1 To UBound(output, 1)
        For j = 1 To 3
            If VarType(output(r, j)) = vbString Then
                If Len(output(r, j)) > 0 Then output(r, j) = "'" & output(r, j)
            End If
        Next j
    Next r
    ExportFast.BuildStage 5, "Записываю товары и оформление..."
    ColumnLayout.ConstrainColumnC price, UBound(output, 1) + 4
    price.Range("A5").Resize(UBound(output, 1), 3).Value2 = output
    price.Range("AZ5").Resize(UBound(output, 1), 1).Value2 = ids
    price.Range("BA5").Resize(UBound(output, 1), 1).Value2 = kinds
    ExportFast.BuildStage 6, "Обновляю цены и остатки..."
    RefreshFprice
Done:
    Application.CutCopyMode = False
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    On Error GoTo 0
    If errorNumber <> 0 Then Err.Raise errorNumber, "Comp4Values.BuildFprice", errorText
    Exit Sub
failed:
    errorNumber = Err.Number
    errorText = Err.description
    Resume Done
End Sub

Public Sub PrepareStock()
    Dim ws As Worksheet, data As Variant, prices As Variant, index As Object
    Dim r As Long, c As Long, last As Long, key As String, fields As Variant, field As Variant
    Dim removeRow As Boolean, marks As Variant, removeCells As Range
    Dim mapping As Collection, maxStock As Long, maxCatalog As Long
    Dim rule As Variant, mappedCols As Variant, j As Long, mappedValue As Variant
    Set ws = ThisWorkbook.Worksheets("AxStockForecast")
    last = LastDataRow(ws, 7, 7)
    If last < 10 Then Exit Sub
    Set mapping = MappingRules.LoadRules(maxStock, maxCatalog)
    If maxStock < 104 Then maxStock = 104
    data = ws.Range(ws.Cells(1, 1), ws.Cells(last, maxStock)).Value2
    ReDim marks(1 To last - 9, 1 To 1)
    prices = SourceData(ThisWorkbook.Worksheets("Complect_FERPA"), 17, 1)
    Set index = MakeIndex(prices, 1)
    fields = Array(11, 12, 13, 14, 15, 16, 17, 21, 27, 28, 32, 38, 39, 43, 49, 50, 54, 60, 61, 65, 71, 72, 76, 82, 83, 87, 93, 94, 98)
    For r = 10 To last
        key = KeyOf(data(r, 7))
        data(r, 104) = Empty
        removeRow = False
        If Len(key) > 0 Then
            If index.Exists(key) Then
                data(r, 104) = prices(CLng(index(key)), 1)
                marks(r - 9, 1) = data(r, 104)
                If VarType(marks(r - 9, 1)) = vbString Then marks(r - 9, 1) = "'" & marks(r - 9, 1)
            Else
                removeRow = True
                For Each field In fields
                    If IsError(data(r, CLng(field))) Then
                        removeRow = False
                    ElseIf Not IsEmpty(data(r, CLng(field))) Then
                        If Len(CStr(data(r, CLng(field)))) > 0 Then removeRow = False
                    End If
                Next field
            End If
        End If
        If removeRow Then
            For Each rule In mapping
                If CLng(rule(1)) = 1 Then
                    mappedCols = rule(3)
                    For j = LBound(mappedCols) To UBound(mappedCols)
                        mappedValue = data(r, CLng(mappedCols(j)))
                        If IsError(mappedValue) Then
                            removeRow = False
                        ElseIf Not IsEmpty(mappedValue) And Not IsNull(mappedValue) Then
                            If Len(CStr(mappedValue)) > 0 Then removeRow = False
                        End If
                        If Not removeRow Then Exit For
                    Next j
                End If
                If Not removeRow Then Exit For
            Next rule
        End If
        If removeRow Then
            If removeCells Is Nothing Then
                Set removeCells = ws.Range("A" & r & ":CZ" & r)
            Else
                Set removeCells = Application.Union(removeCells, ws.Range("A" & r & ":CZ" & r))
            End If
        End If
    Next r
    ws.Range("CZ10:CZ" & last).Value2 = marks
    If Not removeCells Is Nothing Then removeCells.ClearContents
End Sub

Public Sub ResetFprice()
    Dim ws As Worksheet, template As Worksheet, oldEvents As Boolean
    Dim errorNumber As Long, errorText As String
    oldEvents = Application.EnableEvents
    On Error GoTo failed
    Application.EnableEvents = False
    Set ws = ThisWorkbook.Worksheets("Fprice")
    Set template = ThisWorkbook.Worksheets("Шаблон Fprice")
    ws.UsedRange.ClearContents
    template.UsedRange.Copy
    ws.Range("A1").PasteSpecial xlPasteAll
    RefreshFprice
Done:
    Application.CutCopyMode = False
    Application.EnableEvents = oldEvents
    If errorNumber <> 0 Then Err.Raise errorNumber, "Comp4Values.ResetFprice", errorText
    Exit Sub
failed:
    errorNumber = Err.Number
    errorText = Err.description
    Resume Done
End Sub

