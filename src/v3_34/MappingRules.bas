Attribute VB_Name = "MappingRules"
Option Explicit

Private Const FIRST_RULE_ROW As Long = 17
Private Const LAST_DEST_COLUMN As Long = 51

Private Function ColumnNumber(ByVal label As String) As Long
    Dim i As Long, n As Long, ch As Long
    label = UCase$(Trim$(label))
    If Len(label) = 0 Or Len(label) > 3 Then Exit Function
    For i = 1 To Len(label)
        ch = AscW(Mid$(label, i, 1))
        If ch < 65 Or ch > 90 Then Exit Function
        n = n * 26 + ch - 64
    Next i
    If n <= 16384 Then ColumnNumber = n
End Function

Private Function IsManualColumn(ByVal n As Long) As Boolean
    Select Case n
        Case 15, 22, 23, 30, 37, 44, 51
            IsManualColumn = True
    End Select
End Function

Private Sub InvalidRule(ByVal row As Long, ByVal detail As String)
    Err.Raise vbObjectError + 750, "MappingRules", _
        "Настройка столбцов, строка " & CStr(row) & ": " & detail
End Sub

Public Function LoadRules(ByRef maxStock As Long, ByRef maxCatalog As Long) As Collection
    Dim ws As Worksheet, last As Long, r As Long, dest As Long, sourceKind As Long
    Dim label As String, source As String, expression As String, mode As String
    Dim modeCode As Long, parts As Variant, cols As Variant, numbers() As Long
    Dim i As Long, n As Long, used As Object, rules As Collection, v As Variant
    Set ws = ThisWorkbook.Worksheets("Настройка столбцов")
    Set used = CreateObject("Scripting.Dictionary")
    Set rules = New Collection
    maxStock = 7
    maxCatalog = 3
    last = Comp4Values.LastDataRow(ws, 1, 4)
    If last < FIRST_RULE_ROW Then Err.Raise vbObjectError + 751, "MappingRules", _
        "На листе «Настройка столбцов» нет правил. Заполните хотя бы одну строку."
    For r = FIRST_RULE_ROW To last
        If Application.WorksheetFunction.CountA(ws.Range(ws.Cells(r, 1), ws.Cells(r, 4))) > 0 Then
            For i = 1 To 4
                v = ws.Cells(r, i).Value2
                If IsError(v) Or IsNull(v) Then InvalidRule r, "ячейка содержит ошибку."
            Next i
            label = Trim$(CStr(ws.Cells(r, 1).Value2))
            source = Trim$(CStr(ws.Cells(r, 2).Value2))
            expression = Replace$(UCase$(Trim$(CStr(ws.Cells(r, 3).Value2))), " ", "")
            mode = LCase$(Trim$(CStr(ws.Cells(r, 4).Value2)))
            dest = ColumnNumber(label)
            If dest < 4 Or dest > LAST_DEST_COLUMN Then InvalidRule r, _
                "столбец Fprice должен быть указан латинскими буквами от D до AY."
            If IsManualColumn(dest) Then InvalidRule r, _
                "столбец " & label & " предназначен для ручного ввода заказов."
            If used.Exists(CStr(dest)) Then InvalidRule r, "столбец Fprice " & label & " указан повторно."
            used.Add CStr(dest), True
            If StrComp(source, "AxStockForecast", vbTextCompare) = 0 Then
                sourceKind = 1
            ElseIf StrComp(source, "Complect_FERPA", vbTextCompare) = 0 Then
                sourceKind = 2
            Else
                InvalidRule r, "источник: AxStockForecast или Complect_FERPA."
            End If
            Select Case mode
                Case "цена": modeCode = 1
                Case "сумма": modeCode = 2
                Case "показатель": modeCode = 3
                Case "значение": modeCode = 4
                Case Else: InvalidRule r, "тип: Цена, Сумма, Показатель или Значение."
            End Select
            parts = Split(expression, "+")
            If UBound(parts) > 0 And modeCode <> 2 Then InvalidRule r, _
                "несколько столбцов через + допускаются только для типа Сумма."
            ReDim numbers(0 To UBound(parts))
            For i = 0 To UBound(parts)
                n = ColumnNumber(CStr(parts(i)))
                If n = 0 Then InvalidRule r, _
                    "укажите столбец источника латинскими буквами, например K или K+L."
                If sourceKind = 1 And n = 104 Then InvalidRule r, "CZ — служебный столбец AxStockForecast; выберите другой."
                numbers(i) = n
                If sourceKind = 1 And n > maxStock Then maxStock = n
                If sourceKind = 2 And n > maxCatalog Then maxCatalog = n
            Next i
            cols = numbers
            rules.Add Array(dest, sourceKind, modeCode, cols)
        End If
    Next r
    If rules.count = 0 Then Err.Raise vbObjectError + 752, "MappingRules", "В шаблоне нет правил."
    Set LoadRules = rules
End Function

Public Sub ValidateRules()
    Dim rules As Collection, a As Long, b As Long
    Set rules = LoadRules(a, b)
End Sub

Public Sub ApplyMapping()
    On Error GoTo failed
    Comp4Values.RefreshFprice
    Application.StatusBar = "Настройки столбцов применены к Fprice."
    Exit Sub
failed:
    Comp4Values.Comp4Message Err.description, vbExclamation, "Настройка столбцов"
End Sub




