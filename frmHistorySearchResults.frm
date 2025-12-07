VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmHistorySearchResults 
   Caption         =   "UserForm1"
   ClientHeight    =   3264
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   4584
   OleObjectBlob   =   "frmHistorySearchResults.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmHistorySearchResults"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Offentlige resultater
Public SelectedKey As String
Public Proceed As Boolean

' Intern state
Private mItems As Variant      ' 1D-array af alle nøgler (fra GetHistoryUniqueKeysArray)
Private mResults As Variant    ' 2D-array: (Index, Score, Original)
Private mMaxShow As Long
Private mTerm As String

' -----------------------------------------------------------------------------
'  Init: den ENESTE metode der må antage, at der findes results/items.
'  Kaldes FØR .Show.
' -----------------------------------------------------------------------------
Public Sub Init(ByVal results As Variant, ByVal items As Variant, _
                ByVal term As String, Optional ByVal maxShow As Long = 30)

    ' Gem input-data
    mResults = results
    mItems = items
    mTerm = term

    Dim n As Long
    n = UBound(mResults, 1)

    If maxShow <= 0 Or maxShow > n Then
        mMaxShow = n
    Else
        mMaxShow = maxShow
    End If

    ' Nulstil output
    Proceed = False
    SelectedKey = ""

    ' Byg UI-tekst og ListBox – her VED vi, at mResults/mItems er gyldige.
    Me.caption = "Vælg konstruktionsdel"

    Me.lblPrompt.caption = _
        "Der blev fundet " & n & " match for """ & mTerm & """." & vbCrLf & _
        "Dobbeltklik på en konstruktionsdel for at vælge, eller markér og tryk OK."

    With Me.lstResults
        .Clear
        .ColumnCount = 1
        .ColumnHeads = False
        .BoundColumn = 0        ' kolonne 0: konstruktionsdel (det er den, vi vil have ud)
        .TextColumn = 0
        .MultiSelect = fmMultiSelectSingle
    End With
    
    ' Sæt knaptekster eksplicit
    Me.cmdOK.caption = "OK"
    Me.cmdCancel.caption = "Afbryd"

    PopulateList
End Sub

' -----------------------------------------------------------------------------
'  Initialize: KUN generelle defaults. Ingen adgang til mResults/mItems her.
' -----------------------------------------------------------------------------
Private Sub UserForm_Initialize()
    Proceed = False
    SelectedKey = ""

    ' Neutral, ikke-data-afhængig default.
    Me.caption = "Vælg konstruktionsdel"
    Me.lblPrompt.caption = "Vælg en konstruktionsdel."
    Me.lstResults.Clear
End Sub

' -----------------------------------------------------------------------------
'  Fylder ListBox ud fra mResults/mItems.
'  Forudsætter, at Init allerede har sat mResults/mItems/mMaxShow.
' -----------------------------------------------------------------------------
Private Sub PopulateList()
    Dim n As Long
    n = UBound(mResults, 1)

    Dim shown As Long
    shown = 0

    Dim i As Long
    For i = 1 To n
        If shown >= mMaxShow Then Exit For

        Dim idx As Long
        Dim score As Long
        Dim txt As String
        Dim keyName As String

        idx = CLng(mResults(i, 1))   ' index i items-array
        score = CLng(mResults(i, 2))
        txt = CStr(mResults(i, 3))
        keyName = CStr(mItems(idx))

        ' kolonne 0 i listen: konstruktionsdel (den brugeren vælger),
        Me.lstResults.AddItem keyName

        shown = shown + 1
    Next i

    If Me.lstResults.ListCount > 0 Then
        Me.lstResults.ListIndex = 0
    End If
End Sub

' -----------------------------------------------------------------------------
'  Valg-håndtering
' -----------------------------------------------------------------------------
Private Sub CommitSelection()
    Dim ix As Long
    ix = Me.lstResults.ListIndex
    If ix < 0 Then Exit Sub

    SelectedKey = CStr(Me.lstResults.List(ix, 0))  ' kolonne 0: konstruktionsdel
    Proceed = True
    Me.Hide
End Sub

Private Sub lstResults_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    CommitSelection
End Sub

Private Sub cmdOK_Click()
    CommitSelection
End Sub

Private Sub cmdCancel_Click()
    Proceed = False
    SelectedKey = ""
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Proceed = False
        SelectedKey = ""
    End If
End Sub

