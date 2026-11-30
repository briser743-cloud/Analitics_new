Attribute VB_Name = "InputGuard"
Option Explicit

Private Function IsProductCode(ByVal value As Variant) As Boolean
    If IsError(value) Or IsEmpty(value) Or IsNull(value) Then Exit Function
    If VarType(value) = vbBoolean Then Exit Function
    IsProductCode = Len(Trim$(CStr(value))) > 0
End Function

Private Function HasProductData(ByVal sheetName As String, ByVal codeColumn As Long, ByVal firstRow As Long) As Boolean
    Dim ws As Worksheet, last As Long, data As Variant, row As Long
    On Error GoTo NoData
    Set ws = ThisWorkbook.Worksheets(sheetName)
    last = Comp4Values.LastDataRow(ws, codeColumn, codeColumn)
    If last < firstRow Then Exit Function
    data = ws.Range(ws.Cells(firstRow, codeColumn), ws.Cells(last, codeColumn)).Value2
    If last = firstRow Then
        HasProductData = IsProductCode(data)
        Exit Function
    End If
    For row = 1 To UBound(data, 1)
        If IsProductCode(data(row, 1)) Then
            HasProductData = True
            Exit Function
        End If
    Next row
NoData:
End Function

Public Function MissingInputsMessage() As String
    Dim missing As String
    If Not HasProductData("AxStockForecast", 7, 10) Then missing = missing & "- AxStockForecast" & vbCrLf
    If Not HasProductData("Complect_FERPA", 1, 8) Then missing = missing & "- Complect_FERPA" & vbCrLf
    If Len(missing) = 0 Then Exit Function
    MissingInputsMessage = "Обработка не запущена. Не загружены исходные данные:" & vbCrLf & vbCrLf & _
        missing & vbCrLf & "Нажмите кнопку «Загрузить» на каждом указанном листе и повторите запуск."
End Function

Public Function EnsureInputsLoaded() As Boolean
    Dim warning As String
    warning = MissingInputsMessage()
    If Len(warning) > 0 Then
        Comp4Values.Comp4Message warning, vbExclamation, "Comp4 — загрузите данные"
        Exit Function
    End If
    EnsureInputsLoaded = True
End Function
