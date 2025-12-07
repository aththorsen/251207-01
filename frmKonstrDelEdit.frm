VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmKonstrDelEdit 
   Caption         =   "Rediger konstruktionsdel"
   ClientHeight    =   6972
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   5772
   OleObjectBlob   =   "frmKonstrDelEdit.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmKonstrDelEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mKey As String
Private mBound As Boolean   ' sikrer vi kun binder én gang

Public Sub InitForKey(ByVal keyName As String)
    mKey = keyName
End Sub


Private Sub UserForm_Initialize()
    With Me.cboLasttype
        .Clear
        .AddItem "Rumvægt [kN/m³]"
        .AddItem "Fladevægt [kN/m²]"
        .ListIndex = 0            ' vælg første som default (valgfrit)
        .Style = fmStyleDropDownList  ' lås til listevalg (valgfrit, men anbefalet)
    End With
    UpdateEnheder               ' sæt labels ved start
End Sub

' Reagér på ændring i lasttype-comboboxen
Private Sub cboLasttype_Change()
    UpdateEnheder
End Sub

' sæt enheder på labels ud for egenlast-felterne
Private Sub UpdateEnheder()
    Dim s As String, p1 As Long, p2 As Long, enhed As String

    s = Trim$(Me.cboLasttype.Value)
    p1 = InStr(1, s, "[")
    p2 = InStrRev(s, "]")

    If p1 > 0 And p2 > p1 Then
        enhed = Mid$(s, p1 + 1, p2 - p1 - 1)   ' fx "[kN/m³]" eller "[kN/m²]"
    Else
        enhed = ""                          ' fallback hvis intet fundet
    End If

    Me.lblEnhed1.caption = enhed
    Me.lblEnhed2.caption = enhed
End Sub

Private Sub UserForm_Activate()
    If mBound Then Exit Sub
    mBound = True
    LoadFromRow
End Sub

Private Sub LoadFromRow()
    Dim ws As Worksheet: Set ws = GetOrCreateSheet(SHEET_LASTBIBLIOTEK)
    Dim lo As ListObject: Set lo = ws.ListObjects(TABLE_LASTBIBLIOTEK)
    Dim lr As ListRow: Set lr = FindRowByKey(lo, "Konstruktionsdel", mKey)
    If lr Is Nothing Then
        MsgBox "Rækken findes ikke (" & mKey & ").", vbCritical
        Unload Me
        Exit Sub
    End If

    ' Forudfyld felter
    Me.cboLasttype.Value = NzCell(lr, "Lasttype")
    Me.txtGinf.Value = NzCell(lr, "Vægt, ginf")
    Me.txtGsup.Value = NzCell(lr, "Vægt, gsup")
    Me.txtKilde.Value = NzCell(lr, "Kilde")
    Me.txtTags.Value = NzCell(lr, "Tags")

    ' (Valgfrit: vis navnet i en label, så man kan se hvad man redigerer)
    Me.lblKonstruktionsdel.Font.Size = 10
    Me.lblKonstruktionsdel.caption = "Redigerer: " & mKey
End Sub


Private Sub cmdAnnuller_Click()
    Unload Me
End Sub

Private Sub cmdAnvend_Click()
    On Error GoTo EH

    Dim lt As String: lt = Me.cboLasttype.Value
    If Not IsValidLasttype(lt) Then
        MsgBox "Vælg en gyldig 'Lasttype'.", vbExclamation
        Me.cboLasttype.SetFocus
        Exit Sub
    End If

    Dim dGinf As Double, dGsup As Double
    If Not TryParseLocalDouble(Me.txtGinf.Value, dGinf) Then
        MsgBox "Ugyldig værdi i 'Vægt, ginf'.", vbExclamation
        Me.txtGinf.SetFocus: Exit Sub
    End If
    If Not TryParseLocalDouble(Me.txtGsup.Value, dGsup) Then
        MsgBox "Ugyldig værdi i 'Vægt, gsup'.", vbExclamation
        Me.txtGsup.SetFocus: Exit Sub
    End If
    If dGsup < dGinf Then
        MsgBox "'Vægt, gsup' skal være større (eller lig med) 'Vægt, ginf'.", vbExclamation
        Me.txtGsup.SetFocus: Exit Sub
    End If

    ApplyRowEdits mKey, lt, dGinf, dGsup, Me.txtKilde.Value, Me.txtTags.Value, Me.txtKommentar.Value
    Unload Me
    Exit Sub
EH:
    MsgBox "Kunne ikke anvende ændringer: " & Err.Description, vbCritical
End Sub

