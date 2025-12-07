VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmDeleteConfirm 
   Caption         =   "Kontroller og egenskaber"
   ClientHeight    =   3300
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   4260
   OleObjectBlob   =   "frmDeleteConfirm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmDeleteConfirm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Proceed As Boolean
Public comment As String

Private Sub UserForm_Initialize()
    Me.txtKommentar.Value = ""
    Proceed = False
    comment = ""
End Sub

Private Sub cmdAfbryd_Click()
    Proceed = False
    Me.Hide        ' <— ændret (var Unload Me)
End Sub

Private Sub cmdOK_Click()
    If Len(Trim$(Me.txtKommentar.Value)) = 0 Then
        MsgBox "Kommentar er påkrævet ved sletning.", vbExclamation
        Exit Sub
    End If
    comment = Me.txtKommentar.Value
    Proceed = True
    Me.Hide        ' <— ændret (var Unload Me)
End Sub


