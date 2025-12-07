VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmKonstrDel 
   Caption         =   "Opret ny konstruktionsdel"
   ClientHeight    =   5292
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   5772
   OleObjectBlob   =   "frmKonstrDel.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmKonstrDel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Sub UserForm_Initialize()
    ' Fyld dropdown med lovlige valg
    With Me.cboLasttype
        .Clear
        .AddItem "Rumvægt [kN/m³]"
        .AddItem "Fladevægt [kN/m²]"
        .ListIndex = 0            ' vælg første som default (valgfrit)
        .Style = fmStyleDropDownList  ' lås til listevalg (valgfrit, men anbefalet)
    End With
    
    UpdateEnheder               ' sæt labels ved start

    ' Nulstil felter
    Me.txtKonstruktionsdel.Value = ""
    Me.txtGinf.Value = ""
    Me.txtGsup.Value = ""
    Me.txtKilde.Value = ""
    Me.txtTags.Value = ""

    ' Fokus på første felt
    Me.txtKonstruktionsdel.SetFocus
End Sub

' Reagér på ændring i comboboxen for lasttype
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



Private Sub cmdAnnuller_Click()
    Unload Me
End Sub

Private Sub cmdOpret_Click()
    On Error GoTo EH

    ' 1) Hent og valider tekstfelter
    Dim r As TKonstrRow
    r.Konstruktionsdel = Trim$(Me.txtKonstruktionsdel.Value)
    r.Kilde = Trim$(Me.txtKilde.Value)
    r.Tags = Trim$(Me.txtTags.Value)

    If Len(r.Konstruktionsdel) = 0 Then
        MsgBox "Angiv venligst 'Konstruktionsdel'.", vbExclamation
        Me.txtKonstruktionsdel.SetFocus
        Exit Sub
    End If

    ' Dublet-tjek på 'Konstruktionsdel'
    Dim dupRow As Long
    dupRow = FindFirstRowForKonstruktionsdel(r.Konstruktionsdel)
    If dupRow > 0 Then
        MsgBox "Konstruktionsdelen findes allerede!" & vbCrLf & vbCrLf & _
               "Der blev fundet en konstruktionsdel med samme navn i række " & dupRow & ".", _
               vbExclamation, "Dublet fundet"
        Exit Sub
    End If

    ' 2) Lasttype
    Dim lt As String
    lt = ""
    If Me.cboLasttype.ListIndex >= 0 Then
        lt = Me.cboLasttype.List(Me.cboLasttype.ListIndex)
    End If
    If Not IsValidLasttype(lt) Then
        MsgBox "Vælg en gyldig 'Lasttype'.", vbExclamation
        Me.cboLasttype.SetFocus
        Exit Sub
    End If
    r.Lasttype = lt

    ' 3) Tal: ginf / gsup
    Dim dGinf As Double, dGsup As Double
    If Not TryParseLocalDouble(Me.txtGinf.Value, dGinf) Then
        MsgBox "Ugyldig værdi i 'Vægt, ginf'. Brug tal (fx 5,25).", vbExclamation
        Me.txtGinf.SetFocus
        Exit Sub
    End If
    If Not TryParseLocalDouble(Me.txtGsup.Value, dGsup) Then
        MsgBox "Ugyldig værdi i 'Vægt, gsup'. Brug tal (fx 24,00).", vbExclamation
        Me.txtGsup.SetFocus
        Exit Sub
    End If
    If dGsup < dGinf Then
        MsgBox "'Vægt, gsup' skal være større (eller lig med) 'Vægt, ginf'.", vbExclamation
        Me.txtGsup.SetFocus
        Exit Sub
    End If
    r.ginf = dGinf
    r.gsup = dGsup

    ' 4) Indsæt i tabellen
    InsertKonstruktionsdelRow r

    ' 5) Luk eller tøm til næste input (her lukker vi – sig til hvis du vil blive i formularen)
    Unload Me
    Exit Sub

EH:
    MsgBox "Der skete en fejl ved oprettelse: " & Err.Description, vbCritical
End Sub

