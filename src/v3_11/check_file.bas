Attribute VB_Name = "check_file"
#If VBA7 Then
    Private Declare PtrSafe Function CreateFile Lib "kernel32" Alias "CreateFileW" ( _
        ByVal lpFileName As LongPtr, _
        ByVal dwDesiredAccess As Long, _
        ByVal dwShareMode As Long, _
        ByVal lpSecurityAttributes As LongPtr, _
        ByVal dwCreationDisposition As Long, _
        ByVal dwFlagsAndAttributes As Long, _
        ByVal hTemplateFile As LongPtr) As LongPtr
    Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
    Private Const INVALID_HANDLE_VALUE As LongPtr = -1
#Else
    Private Declare Function CreateFile Lib "kernel32" Alias "CreateFileW" ( _
        ByVal lpFileName As Long, _
        ByVal dwDesiredAccess As Long, _
        ByVal dwShareMode As Long, _
        ByVal lpSecurityAttributes As Long, _
        ByVal dwCreationDisposition As Long, _
        ByVal dwFlagsAndAttributes As Long, _
        ByVal hTemplateFile As Long) As Long
    Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
    Private Const INVALID_HANDLE_VALUE As Long = -1
#End If
' Constants
Private Const GENERIC_READ As Long = &H80000000
Private Const GENERIC_WRITE As Long = &H40000000
Private Const OPEN_EXISTING As Long = 3
Private Const FILE_ATTRIBUTE_NORMAL As Long = &H80
' Функция проверяет заблокирован ли  файл , т.е окрыт ли другим процессом
Public Function IsFileLocked(ByVal fullpath As String) As Boolean
    Dim h As LongPtr
    On Error GoTo ErrHandler
    ' Пытаемся октрыть с правами  чтения и  записи без  возможности  совместного доступа
    h = CreateFile(StrPtr(fullpath), GENERIC_READ Or GENERIC_WRITE, 0, 0, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0)
    If h = INVALID_HANDLE_VALUE Then
        IsFileLocked = True
    Else
        ' Успешно.  т.е. файл  не заблокирован
        CloseHandle h
        IsFileLocked = False
    End If
    Exit Function
ErrHandler:
    ' На случай неожиданной ошибки.  Считаем  что  файл  заблокирован
    IsFileLocked = True
End Function
