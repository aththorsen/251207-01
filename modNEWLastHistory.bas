Attribute VB_Name = "modNEWLastHistory"
Option Explicit

'===========================================================
' modLastHistory
' Håndtering af rækkehistorik:
'   - Vis historik for en given konstruktionsdel
'   - Avanceret søgning i historik
'   - Simpel substring-søgning
'   - Bruger-vælg dialog (InputBox) når flere match
'
' Bruger:
'   - EnsureHistoryTable, HistorikHeaders
'   - StyleRaekkehistorikSheet
'   - modSearch (Search_InitOptionalSettings, SearchList, osv.)
'   - Konstanter: SHEET_RAEKKEHISTORIK, TABLE_RAEKKEHISTORIK,
'                 COL_H_TID, COL_H_INITIALER, COL_H_HANDLING,
'                 COL_H_KOMMENTAR, COL_KONSTRUKTIONSDEL, COL_LASTTYPE,
'                 COL_VAEGT_GINF, COL_VAEGT_GSUP, COL_KILDE, COL_TAGS,
'                 FMT_DATOSTAMP
'===========================================================

Public Sub ShowRowHistoryForKey(ByVal keyName As String)
    On Error GoTo EH
    Application.ScreenUpdating = False

    Dim loHist As ListObject
    Set loHist = EnsureHistoryTable()

    Dim wsDest As Worksheet
    Set wsDest = GetOrCreateSheet(SHEET_RAEKKEHISTORIK) ' REFACTORED

    On Error Resume Next
    Do While wsDest.ListObjects.Count > 0
        wsDest.ListObjects(1).Unlist
    Loop
    On Error GoTo 0

    wsDest.Cells.Clear
    wsDest.Range("A2").Value = "Rækkehistorik – " & keyName

    If loHist Is Nothing Or loHist.DataBodyRange Is Nothing Then
        wsDest.Range("A6").Value = "Ingen historik fundet."
        wsDest.Activate: wsDest.Range("A7").Select
        With ActiveWindow
            .FreezePanes = False
            .SplitRow = 6
            .SplitColumn = 0
            .FreezePanes = True
        End With
        wsDest.Range("A1").Select
        GoTo CleanExit
    End If

    ' REFACTORED: historik headers via HistorikHeaders (kun hvis du vil – her forbliver manual)
    Dim ixTid As Long, ixInit As Long, ixHandling As Long, ixKommentar As Long
    Dim ixKey As Long, ixLT As Long, ixGinf As Long, ixGsup As Long, ixKilde As Long, ixTags As Long

    ixTid = loHist.ListColumns(COL_H_TID).Index
    ixInit = loHist.ListColumns(COL_H_INITIALER).Index
    ixHandling = loHist.ListColumns(COL_H_HANDLING).Index
    ixKommentar = loHist.ListColumns(COL_H_KOMMENTAR).Index
    ixKey = loHist.ListColumns(COL_KONSTRUKTIONSDEL).Index
    ixLT = loHist.ListColumns(COL_LASTTYPE).Index
    ixGinf = loHist.ListColumns(COL_VAEGT_GINF).Index
    ixGsup = loHist.ListColumns(COL_VAEGT_GSUP).Index
    ixKilde = loHist.ListColumns(COL_KILDE).Index
    ixTags = loHist.ListColumns(COL_TAGS).Index

    Dim histRows As Collection
    Set histRows = New Collection

    Dim lr As ListRow
    For Each lr In loHist.ListRows
        If StrComp(CStr(lr.Range.Cells(1, ixKey).Value), keyName, vbBinaryCompare) = 0 Then
            histRows.Add lr
        End If
    Next lr

    If histRows.Count = 0 Then
        wsDest.Range("A6").Value = "(Ingen hændelser for denne konstruktionsdel.)"
        wsDest.Activate: wsDest.Range("A7").Select
        With ActiveWindow
            .FreezePanes = False
            .SplitRow = 6
            .SplitColumn = 0
            .FreezePanes = True
        End With
        wsDest.Range("A1").Select
        GoTo CleanExit
    End If

    Dim headers As Variant
    headers = HistorikHeaders() ' REFACTORED

    wsDest.Range("A6").Resize(1, UBound(headers) + 1).Value = headers

    Dim data() As Variant
    ReDim data(1 To histRows.Count, 1 To 10)

    Dim rIx As Long
    For rIx = 1 To histRows.Count
        Set lr = histRows(rIx)
        data(rIx, 1) = lr.Range.Cells(1, ixTid).Value
        data(rIx, 2) = lr.Range.Cells(1, ixInit).Value
        data(rIx, 3) = lr.Range.Cells(1, ixHandling).Value
        data(rIx, 4) = lr.Range.Cells(1, ixKommentar).Value
        data(rIx, 5) = lr.Range.Cells(1, ixKey).Value
        data(rIx, 6) = lr.Range.Cells(1, ixLT).Value
        data(rIx, 7) = lr.Range.Cells(1, ixGinf).Value
        data(rIx, 8) = lr.Range.Cells(1, ixGsup).Value
        data(rIx, 9) = lr.Range.Cells(1, ixKilde).Value
        data(rIx, 10) = lr.Range.Cells(1, ixTags).Value
    Next rIx

    wsDest.Range("A7").Resize(histRows.Count, 10).Value = data

    Dim loDest As ListObject
    Dim lastRow As Long: lastRow = 6 + histRows.Count
    Dim rng As Range: Set rng = wsDest.Range("A6:J" & lastRow)

    On Error Resume Next
    Do While wsDest.ListObjects.Count > 0
        wsDest.ListObjects(1).Unlist
    Loop
    On Error GoTo 0

    Set loDest = wsDest.ListObjects.Add(xlSrcRange, rng, , xlYes)
    loDest.name = TABLE_RAEKKEHISTORIK ' REFACTORED

    On Error Resume Next
    loDest.TableStyle = "TableStyleLight1"
    On Error GoTo 0

    With loDest.Sort
        .SortFields.Clear
        .SortFields.Add key:=loDest.ListColumns(1).Range, _
                        SortOn:=xlSortOnValues, Order:=xlDescending, DataOption:=xlSortNormal
        .header = xlYes
        .Apply
    End With

    wsDest.Columns("A").NumberFormat = FMT_DATOSTAMP ' REFACTORED

    StyleRaekkehistorikSheet wsDest, loDest, "Rækkehistorik – " & keyName

    wsDest.Activate
    wsDest.Range("A1").Select

CleanExit:
    Application.ScreenUpdating = True
    Exit Sub

EH:
    Application.ScreenUpdating = True
    MsgBox "ShowRowHistoryForKey mislykkedes: " & Err.Description, vbExclamation
End Sub



Public Sub ShowHistorySearchAdvanced()
    On Error GoTo EH

    Dim loHist As ListObject
    Set loHist = EnsureHistoryTable()
    If loHist Is Nothing Or loHist.DataBodyRange Is Nothing Then
        MsgBox "Der er ingen historik at søge i.", vbInformation
        Exit Sub
    End If

    Dim items As Variant
    items = GetHistoryUniqueKeysArray()
    If IsEmpty(items) Then
        MsgBox "Ingen 'Konstruktionsdel' fundet i historikken.", vbInformation
        Exit Sub
    End If

    Dim term As String
    term = InputBox("Skriv søgetekst (fx dele af navnet, fejl-tolerance tilladt):", _
                    "Avanceret søgning i historik")
    If Len(term) = 0 Then Exit Sub

    modSearch.Search_InitOptionalSettings
    modSearch.Search_EnableInfix = True
    modSearch.Search_PrefixMinLen = 2
    modSearch.Search_MinTokenLenForFuzzy = 4
    modSearch.Search_MaxFuzzyPerToken = 2
    modSearch.Search_InfixMinLen = 3

    Dim results As Variant
    results = modSearch.SearchList(term, items)
    If IsEmpty(results) Then
        MsgBox "Ingen match fundet for: " & Chr(34) & term & Chr(34), vbInformation
        Exit Sub
    End If

    Dim cnt As Long
    cnt = UBound(results, 1)

    If cnt = 1 Then
        Dim ix As Long
        ix = CLng(results(1, 1))
        ShowRowHistoryForKey CStr(items(ix))
        Exit Sub
    End If

    Dim chosen As String
    chosen = PromptUserToChooseKeyScored(results, items, 30, term)
    If Len(chosen) = 0 Then Exit Sub

    ShowRowHistoryForKey chosen
    Exit Sub

EH:
    MsgBox "Avanceret søgning mislykkedes: " & Err.Description, vbCritical
End Sub



Private Function FindMatchingKeysInHistory(ByVal term As String) As Collection
    Dim loHist As ListObject
    Set loHist = EnsureHistoryTable()

    Dim ixKey As Long
    ixKey = loHist.ListColumns(COL_KONSTRUKTIONSDEL).Index ' REFACTORED

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1

    Dim lr As ListRow, keyVal As String
    Dim needle As String: needle = LCase$(Trim$(term))

    For Each lr In loHist.ListRows
        keyVal = CStr(lr.Range.Cells(1, ixKey).Value)
        If Len(Trim$(keyVal)) > 0 Then
            If InStr(1, LCase$(keyVal), needle, vbTextCompare) > 0 Then
                If Not dict.Exists(keyVal) Then dict.Add keyVal, True
            End If
        End If
    Next lr

    Dim c As New Collection
    Dim k As Variant
    For Each k In dict.keyS
        c.Add CStr(k)
    Next k

    Set FindMatchingKeysInHistory = c
End Function



Private Function PromptUserToChooseKeyScored(ByVal results As Variant, _
                                             ByVal items As Variant, _
                                             ByVal maxShow As Long, _
                                             ByVal term As String) As String
    Dim f As frmHistorySearchResults
    Set f = New frmHistorySearchResults

    ' Her sikrer vi rækkefølgen eksplicit: først Init, så Show.
    f.Init results, items, term, maxShow
    f.Show

    If f.Proceed Then
        PromptUserToChooseKeyScored = f.SelectedKey
    Else
        PromptUserToChooseKeyScored = ""
    End If

    Unload f
End Function


