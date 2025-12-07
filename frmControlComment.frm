VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmControlComment 
   Caption         =   "UserForm1"
   ClientHeight    =   3324
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   4260
   OleObjectBlob   =   "frmControlComment.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmControlComment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Proceed As Boolean
Public comment As String

Public Sub Configure(Optional ByVal prompt As String = "Tilføj en kommentar (valgfri):", _
                     Optional ByVal caption As String = "Kommentar")
    Me.caption = caption
    On Error Resume Next
    Me.lblPrompt.caption = prompt
    On Error GoTo 0
End Sub

Private Sub UserForm_Initialize()
    Proceed = False
    comment = ""
    On Error Resume Next
    If Len(Me.caption) = 0 Then Me.caption = "Kommentar"
    If Len(Me.lblPrompt.caption) = 0 Then Me.lblPrompt.caption = "Tilføj en kommentar (valgfri):"
    Me.txtKommentar.Value = ""
    On Error GoTo 0
End Sub

Private Sub cmdAfbryd_Click()
    Proceed = False
    Me.Hide     ' bevar værdier, så kalder kan læse dem
End Sub

Private Sub cmdOK_Click()
    comment = Trim$(Me.txtKommentar.Value)
    Proceed = True
    Me.Hide
End Sub


Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then   ' bruger lukker via [X]
        Proceed = False
    End If
End Sub

