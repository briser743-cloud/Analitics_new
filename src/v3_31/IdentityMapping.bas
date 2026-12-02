Attribute VB_Name = "IdentityMapping"
Option Explicit
Public Function LoadIdentityRules(ByRef maxStock As Long, ByRef maxCatalog As Long) As Variant
    Dim ws As Worksheet, a(1 To 2, 1 To 3) As Variant, r As Long, k As Long, d As Long
    Dim s As String, label As String, n As Long, i As Long, ch As Long
    Set ws = ThisWorkbook.Worksheets("Настройка столбцов")
    For r = 10 To 16
        If r = 13 Then GoTo nextRule
        If r < 13 Then
            k = 2: d = r - 9
        Else
            k = 1: d = r - 13
        End If
        If LCase$(Trim$(CStr(ws.Cells(r, 4).Value2))) <> "значение" Then GoTo invalid
        s = Trim$(CStr(ws.Cells(r, 2).Value2))
        label = UCase$(Trim$(CStr(ws.Cells(r, 3).Value2)))
        n = 0
        If Len(label) < 1 Or Len(label) > 3 Then GoTo invalid
        For i = 1 To Len(label)
            ch = AscW(Mid$(label, i, 1))
            If ch < 65 Or ch > 90 Then GoTo invalid
            n = n * 26 + ch - 64
        Next i
        If n > 16384 Then GoTo invalid
        If StrComp(s, "AxStockForecast", vbTextCompare) = 0 Then
            If n = 104 Then GoTo invalid
            a(k, d) = Array(1, n)
            If n > maxStock Then maxStock = n
        ElseIf StrComp(s, "Complect_FERPA", vbTextCompare) = 0 Then
            a(k, d) = Array(2, n)
            If n > maxCatalog Then maxCatalog = n
        Else
            GoTo invalid
        End If
nextRule:
    Next r
    LoadIdentityRules = a
    Exit Function
invalid:
    Err.Raise vbObjectError + 780, "IdentityMapping", "Настройка A–C, строка " & r & ": проверьте источник, латинскую букву столбца и тип «Значение»."
End Function
