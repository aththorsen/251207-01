VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmDeleteWarn 
   Caption         =   "UserForm1"
   ClientHeight    =   2304
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   4944
   OleObjectBlob   =   "frmDeleteWarn.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmDeleteWarn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Proceed As Boolean

' Forudsætter disse kontroller på formen:
' - lblText As Label
' - cmdCancel As CommandButton
' - cmdProceed As CommandButton

Public Sub Configure(ByVal message As String, _
                     Optional ByVal caption As String = "Bekræft", _
                     Optional ByVal cancelText As String = "Afbryd", _
                     Optional ByVal proceedText As String = "OK")
    Me.caption = caption
    On Error Resume Next
    Me.lblText.caption = message
    Me.cmdCancel.caption = cancelText
    Me.cmdProceed.caption = proceedText
    On Error GoTo 0
End Sub

Private Sub UserForm_Initialize()
    ' Neutrale defaults (ikke “slet”-specifikke)
    Proceed = False
    If Len(Me.caption) = 0 Then Me.caption = "Bekræft"
    On Error Resume Next
    If Len(Me.lblText.caption) = 0 Then Me.lblText.caption = "Vil du fortsætte?"
    If Len(Me.cmdCancel.caption) = 0 Then Me.cmdCancel.caption = "Afbryd"
    If Len(Me.cmdProceed.caption) = 0 Then Me.cmdProceed.caption = "OK"
    On Error GoTo 0
End Sub

Private Sub cmdCancel_Click()
    Proceed = False
    Unload Me
End Sub

Private Sub cmdProceed_Click()
    Proceed = True
    Unload Me
End Sub


