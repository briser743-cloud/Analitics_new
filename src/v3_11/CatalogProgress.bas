Attribute VB_Name = "CatalogProgress"
Option Explicit
Private shown As Boolean
Private started As Double
Public LastStage As String
Public StageNumber As Long

Public Sub ShowProgress(ByVal filePath As String, Optional ByVal heading As String = "Загрузка каталога")
    started = Timer
    Load frmCatalogProgress
    frmCatalogProgress.Controls("lblHeading").caption = heading
    frmCatalogProgress.Controls("lblFile").caption = CreateObject("Scripting.FileSystemObject").GetFileName(filePath)
    frmCatalogProgress.Show 0
    shown = True
    UpdateProgress 0, "Подготовка загрузки..."
End Sub

Public Sub UpdateProgress(ByVal step As Long, ByVal description As String)
    Dim elapsed As Double
    StageNumber = step
    LastStage = description
    Application.StatusBar = "Comp4: " & description
    If shown Then
        elapsed = Timer - started
        If elapsed < 0 Then elapsed = elapsed + 86400#
        With frmCatalogProgress
            .Controls("lblStage").caption = CStr(step) & " / 7. " & description
            .Controls("lblElapsed").caption = "Прошло: " & Format$(elapsed, "0.0") & " с"
            .Controls("barFill").Visible = step > 0
            .Controls("barFill").Width = .Controls("barTrack").Width * step / 7
            .Repaint
        End With
    End If
    DoEvents
End Sub

Public Sub CloseProgress()
    On Error Resume Next
    If shown Then Unload frmCatalogProgress
    shown = False
    On Error GoTo 0
End Sub
