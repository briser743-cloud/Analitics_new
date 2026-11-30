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
    Set found = ws.Range(ws.Cells(1, firstCol), ws.Cells(ws.Rows.Count, lastCol)).Find( _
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
    Dim r As Long, j As Long, c As Long, sr As Long, pr As Long, last As Long
    Dim key As String, total As Double, blockStart As Variant, sourceStart As Variant
    Dim oldEvents As Boolean, oldScreen As Boolean, errorNumber As Long, errorText As String
    If Comp4Busy Then Exit Sub
    Comp4Busy = True
    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating
    On Error GoTo failed
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Set price = ThisWorkbook.Worksheets("Fprice")
    ThisWorkbook.Worksheets("Complect_FERPA").Calculate
    ThisWorkbook.Worksheets("AxStockForecast").Calculate
    stock = SourceData(ThisWorkbook.Worksheets("AxStockForecast"), 104, 7)
    complect = SourceData(ThisWorkbook.Worksheets("Complect_FERPA"), 17, 1)
    Set stockIndex = MakeIndex(stock, 7)
    Set priceIndex = MakeIndex(complect, 1)
    last = LastDataRow(price, 1, 51)
    If last < FIRST_DATA_ROW Then last = FIRST_DATA_ROW
    keys = price.Range("A5:A" & last).Value2
    If last = FIRST_DATA_ROW Then
        ReDim keys(1 To 1, 1 To 1)
        keys(1, 1) = price.Range("A5").Value2
    End If
    result = price.Range("D5:AY" & last).Value2
    blockStart = Array(9, 16, 24, 31, 38, 45)
    sourceStart = Array(60, 71, 16, 27, 38, 49)
    For r = 1 To UBound(keys, 1)
        For c = 1 To 11
            result(r, c) = Empty
        Next c
        For j = 0 To 5
            For c = 0 To 5
                result(r, CLng(blockStart(j)) + c - 3) = Empty
            Next c
        Next j
        key = KeyOf(keys(r, 1))
        If Len(key) > 0 Then
            If priceIndex.Exists(key) Then
                pr = CLng(priceIndex(key))
                result(r, 1) = PriceValue(complect(pr, 6))
                result(r, 2) = PriceValue(complect(pr, 17))
                result(r, 3) = PriceValue(complect(pr, 15))
            End If
            If stockIndex.Exists(key) Then
                sr = CLng(stockIndex(key))
                total = NumericOrZero(stock(sr, 11)) + NumericOrZero(stock(sr, 12))
                If total <> 0 Then result(r, 4) = total
                total = NumericOrZero(stock(sr, 13)) + NumericOrZero(stock(sr, 14)) + NumericOrZero(stock(sr, 15))
                If total <> 0 Then result(r, 5) = total
                If IsNumberValue(keys(r, 1)) Then
                    For j = 0 To 5
                        For c = 0 To 5
                            result(r, CLng(blockStart(j)) + c - 3) = RegionalValue(stock(sr, CLng(sourceStart(j)) + c))
                        Next c
                    Next j
                End If
            End If
        End If
    Next r
    For r = 1 To UBound(result, 1)
        For c = 1 To UBound(result, 2)
            If VarType(result(r, c)) = vbString Then
                If Len(result(r, c)) > 0 Then result(r, c) = "'" & result(r, c)
            End If
        Next c
    Next r
    price.Range("D5:AY" & last).Value2 = result
    price.Range("C1").Value2 = CDbl(Date)
    price.Range("D1").Value2 = "'" & Format$(Now, "hh:mm")
    ColumnLayout.ConstrainColumnC price
Done:
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    Comp4Busy = False
    If errorNumber <> 0 Then Err.Raise errorNumber, "Comp4Values.RefreshFprice", errorText
    Exit Sub
failed:
    errorNumber = Err.Number
    errorText = Err.description
    Resume Done
End Sub

Public Sub BuildFprice()
    Dim price As Worksheet, stock As Variant, complect As Variant, priceIndex As Object
    Dim output As Variant, r As Long, j As Long, n As Long, targetRow As Long
    Dim lastSource As Long, lastOutput As Long, key As String
    Dim oldEvents As Boolean, oldScreen As Boolean, errorNumber As Long, errorText As String
    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating
    On Error GoTo failed
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Set price = ThisWorkbook.Worksheets("Fprice")
    stock = SourceData(ThisWorkbook.Worksheets("AxStockForecast"), 104, 7)
    complect = SourceData(ThisWorkbook.Worksheets("Complect_FERPA"), 17, 1)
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
    output(1, 2) = "Специальное предложение"
    targetRow = 1
    For r = 10 To UBound(stock, 1)
        key = KeyOf(stock(r, 7))
        If Len(key) > 0 Then
            If Not priceIndex.Exists(key) Then
                targetRow = targetRow + 1
                output(targetRow, 1) = stock(r, 7)
                output(targetRow, 2) = stock(r, 8)
                output(targetRow, 3) = stock(r, 9)
            End If
        End If
    Next r
    If lastSource >= 4 Then
        complect = ThisWorkbook.Worksheets("Complect_FERPA").Range("A4:C" & lastSource).Value2
        For r = 1 To UBound(complect, 1)
            targetRow = targetRow + 1
            For j = 1 To 3
                output(targetRow, j) = complect(r, j)
            Next j
        Next r
    End If
    lastOutput = LastDataRow(price, 1, 51)
    If lastOutput < 5 Then lastOutput = 5
    price.Range("A5:AY" & lastOutput).ClearContents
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
    ColumnLayout.ConstrainColumnC price, UBound(output, 1) + 4
    price.Range("A5").Resize(UBound(output, 1), 3).Value2 = output
    RefreshFprice
Done:
    Application.CutCopyMode = False
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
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
    Set ws = ThisWorkbook.Worksheets("AxStockForecast")
    last = LastDataRow(ws, 7, 7)
    If last < 10 Then Exit Sub
    data = ws.Range("A1:CZ" & last).Value2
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
    ws.Cells.ClearContents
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
