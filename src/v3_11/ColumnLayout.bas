Attribute VB_Name = "ColumnLayout"
Option Explicit

Public Sub ConstrainColumnC(ByVal ws As Worksheet, Optional ByVal lastRowHint As Long = 0, Optional ByVal heightSource As Worksheet = Nothing)
    Dim last As Long, row As Long, start As Long, firstDataRow As Long, height As Double
    Dim heights() As Double, hiddenRows() As Boolean, state As Variant
    Dim blockFirst As Long, blockLast As Long, heightRange As Range, bulkHeight As Variant, bulkHidden As Variant
    Dim oldScreen As Boolean, errorNumber As Long, errorText As String
    state = ws.Columns(3).WrapText
    If Not IsNull(state) And lastRowHint = 0 And heightSource Is Nothing Then
        If state = True Then Exit Sub
    End If
    last = ws.UsedRange.row + ws.UsedRange.Rows.Count - 1
    If last < lastRowHint Then last = lastRowHint
    If ws.Name = "Fprice" Or ws.Name = "Шаблон Fprice" Then
        If last < 10019 Then last = 10019
    End If
    If last < 20 Then last = 20
    ReDim heights(1 To last)
    ReDim hiddenRows(1 To last)
    oldScreen = Application.ScreenUpdating
    On Error GoTo failed
    Application.ScreenUpdating = False
    For blockFirst = 1 To last Step 128
        blockLast = blockFirst + 127
        If blockLast > last Then blockLast = last
        Set heightRange = ws.Rows(CStr(blockFirst) & ":" & CStr(blockLast))
        bulkHidden = heightRange.Hidden
        If heightSource Is Nothing Then
            bulkHeight = heightRange.RowHeight
        Else
            bulkHeight = heightSource.Rows(CStr(blockFirst) & ":" & CStr(blockLast)).RowHeight
        End If
        If Not IsNull(bulkHeight) And Not IsNull(bulkHidden) Then
            If bulkHeight > 0 And bulkHidden = False Then
                For row = blockFirst To blockLast
                    heights(row) = bulkHeight
                    hiddenRows(row) = False
                Next row
                GoTo NextBlock
            End If
        End If
        For row = blockFirst To blockLast
            hiddenRows(row) = ws.Rows(row).Hidden
            height = ws.Rows(row).RowHeight
            If Not heightSource Is Nothing Then
                If heightSource.Rows(row).RowHeight > 0 Then height = heightSource.Rows(row).RowHeight
            End If
            heights(row) = height
        Next row
NextBlock:
    Next blockFirst
    ws.Columns(3).WrapText = True
    ws.Columns(3).ShrinkToFit = False
    firstDataRow = 5
    If ws.Name = "AxStockForecast" Then firstDataRow = 10
    If ws.Name = "Complect_FERPA" Then firstDataRow = 8
    ws.Range(ws.Cells(firstDataRow, 3), ws.Cells(last, 3)).VerticalAlignment = xlTop
    row = 1
    Do While row <= last
        If hiddenRows(row) Then
            ws.Rows(row).Hidden = True
            row = row + 1
        Else
            start = row
            height = heights(row)
            row = row + 1
            Do While row <= last
                If hiddenRows(row) Then Exit Do
                If heights(row) <> height Then Exit Do
                row = row + 1
            Loop
            ws.Rows(CStr(start) & ":" & CStr(row - 1)).RowHeight = height
        End If
    Loop
Done:
    Application.ScreenUpdating = oldScreen
    If errorNumber <> 0 Then Err.Raise errorNumber, "ColumnLayout.ConstrainColumnC", errorText
    Exit Sub
failed:
    errorNumber = Err.Number
    errorText = Err.description
    Resume Done
End Sub
