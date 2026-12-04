Attribute VB_Name = "CurrencyDisplay"
Option Explicit

Public Function CurrencyCode(ByVal value As Variant) As String
    Dim s As String
    If IsError(value) Or IsNull(value) Or IsEmpty(value) Then Exit Function
    s = UCase$(Trim$(CStr(value)))
    s = Replace$(s, Chr$(34), "")
    s = Replace$(s, "\", "")
    If Len(s) > 12 Then s = Left$(s, 12)
    CurrencyCode = s
End Function

Private Function Prefix(ByVal code As String) As String
    Select Case code
        Case "USD", "US$", "$": Prefix = "$"
        Case "EUR", ChrW$(8364): Prefix = ChrW$(8364)
        Case "RUB", "RUR", ChrW$(8381): Prefix = ChrW$(8381)
        Case "GBP", ChrW$(163): Prefix = ChrW$(163)
        Case "CNY", "RMB", "JPY", ChrW$(165): Prefix = ChrW$(165)
        Case Else: If Len(code) > 0 Then Prefix = code & " "
    End Select
End Function

Private Function BaseFormat(ByVal template As Worksheet, ByVal col As Long) As String
    Dim fmt As String, re As Object
    fmt = CStr(template.Cells(5, col).numberFormat)
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "\[\$[^\]]*\]"
    fmt = re.Replace(fmt, "")
    fmt = Replace$(fmt, "$", "")
    If Len(fmt) = 0 Then fmt = "0.00"
    BaseFormat = fmt
End Function

Private Function CurrencyFormat(ByVal base As String, ByVal code As String) As String
    Dim p As String
    If code = "USD" Or code = "US$" Or code = "$" Then
        CurrencyFormat = "[$$-409]" & base
        Exit Function
    End If
    p = Prefix(code)
    If Len(p) = 0 Then
        CurrencyFormat = base
    Else
        CurrencyFormat = Chr$(34) & p & Chr$(34) & base
    End If
End Function

Private Sub AddRun(ByVal ws As Worksheet, ByVal col As Long, ByVal firstRow As Long, ByVal lastRow As Long, _
                   ByVal code As String, ByVal ranges As Object, ByVal counts As Object, ByVal base As String)
    Dim area As Range, combined As Range
    Set area = ws.Range(ws.Cells(firstRow, col), ws.Cells(lastRow, col))
    If ranges.Exists(code) Then
        Set combined = Application.Union(ranges.Item(code), area)
        Set ranges.Item(code) = combined
        counts.Item(code) = CLng(counts.Item(code)) + 1
    Else
        ranges.Add code, area
        counts.Add code, 1
    End If
    If CLng(counts.Item(code)) >= 100 Then
        ranges.Item(code).numberFormat = CurrencyFormat(base, code)
        ranges.Remove code
        counts.Remove code
    End If
End Sub

Public Sub ApplyPriceFormats(ByVal ws As Worksheet, ByVal rules As Collection, ByRef currencies() As String)
    Dim rule As Variant, template As Worksheet, base As String, col As Long
    Dim ranges As Object, counts As Object, key As Variant, previous As String, current As String
    Dim r As Long, runStart As Long, countRows As Long
    Set template = ThisWorkbook.Worksheets("Шаблон Fprice")
    countRows = UBound(currencies)
    base = BaseFormat(template, 6)
    ws.Range(ws.Cells(5, 6), ws.Cells(countRows + 4, 6)).numberFormat = CurrencyFormat(base, "USD")
    ws.Cells(4, 6).Value2 = "$"
    For Each rule In rules
        col = CLng(rule(0))
        If col = 6 Then
            base = BaseFormat(template, col)
            ws.Range(ws.Cells(5, col), ws.Cells(countRows + 4, col)).numberFormat = CurrencyFormat(base, "USD")
            ws.Cells(4, col).Value2 = "$"
        ElseIf CLng(rule(2)) = 1 Then
            base = BaseFormat(template, col)
            ws.Range(ws.Cells(5, col), ws.Cells(countRows + 4, col)).numberFormat = base
            If Trim$(CStr(ws.Cells(4, col).Value2)) = "$" Then ws.Cells(4, col).Value2 = "вал."
            Set ranges = CreateObject("Scripting.Dictionary")
            Set counts = CreateObject("Scripting.Dictionary")
            previous = currencies(1): runStart = 1
            For r = 2 To countRows + 1
                current = vbNullString
                If r <= countRows Then current = currencies(r)
                If r > countRows Or current <> previous Then
                    If Len(previous) > 0 Then AddRun ws, col, runStart + 4, r + 3, previous, ranges, counts, base
                    previous = current: runStart = r
                End If
            Next r
            For Each key In ranges.keys
                ranges.Item(key).numberFormat = CurrencyFormat(base, CStr(key))
            Next key
        End If
    Next rule
End Sub


