VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmCatalogProgress 
   Caption         =   "Comp4"
   ClientHeight    =   3240
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   7980
   OleObjectBlob   =   "frmCatalogProgress.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmCatalogProgress"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub UserForm_Initialize()
Dim control As Object
For Each control In Me.Controls
control.Font.Name = "Segoe UI"
control.Font.Size = 10
Next control
Me.Controls("lblStage").Font.Size = 11
Me.Controls("lblHeading").caption = "Загрузка каталога"
Me.Controls("lblHeading").Font.Size = 12
Me.Controls("lblHeading").Font.Bold = True
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
If CloseMode = 0 Then Cancel = True
End Sub
