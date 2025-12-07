Attribute VB_Name = "modNEWLastWorkflow"
Option Explicit

'===========================================================
' modLastWorkflow
' Workflow-logik for Lastbibliotek:
'   - Soft delete (anmodning om sletning af række)
'   - Undo soft delete (gendannelse fra slette-cache)
'   - Endelig sletning (ved godkendt anmodning)
'   - Kontrol-toggling (check/afcheck)
'   - Slette-cache (EnsureDeleteCache, CacheRowForDeletion,
'     CacheFindRow, PurgeCacheFor)
'   - Bruger-dialoger for kontrol/slet (ConfirmControl,
'     GetControlComment)
'
' Bruger helpers fra:
'   - modLastCommon: NzCell, SetCell, FindRowByKey, GetSymbol
'   - modLastRows: ApplyGHFormatForRow (ved undo)
'   - modConstants: STATUS_*, HIST_ACT_*, COL_*, SHEET_SLET_CACHE
'   - Diverse: GetOrCreateSheet, TryParseLocalDouble,
'             FormatStamp, GetInitials, ParseInitialsFromStamp,
'             LogHistoryEvent, LogHistorySimple
'===========================================================

Public Sub SoftDeleteRow(ByVal keyName As String, ByVal comment As String)
    Dim ws As Worksheet: Set ws = GetOrCreateSheet(SHEET_LASTBIBLIOTEK)
    Dim lo As ListObject: Set lo = ws.ListObjects(TABLE_LASTBIBLIOTEK)
    If lo Is Nothing Then Exit Sub

    Dim lr As ListRow: Set lr = FindRowByKey(lo, COL_KONSTRUKTIONSDEL, keyName)
    If lr Is Nothing Then
        MsgBox "Rækken kunne ikke findes til sletning.", vbCritical
        Exit Sub
    End If
    
    If StrComp(NzCell(lr, COL_STATUS), STATUS_DELETE_REQUESTED, vbTextCompare) = 0 Then
        MsgBox "Rækken er allerede anmodet slettet.", vbInformation
        Exit Sub
    End If

    CacheRowForDeletion lr

    Dim oLasttype$, oKilde$, oTags$
    Dim oGinf As Variant, oGsup As Variant
    oLasttype = NzCell(lr, COL_LASTTYPE)
    oKilde = NzCell(lr, COL_KILDE)
    oTags = NzCell(lr, COL_TAGS)
    oGinf = NzCell(lr, COL_VAEGT_GINF)
    oGsup = NzCell(lr, COL_VAEGT_GSUP)
    
    SetCell lr, COL_LASTTYPE, ""
    SetCell lr, COL_VAEGT_GINF, ""
    SetCell lr, COL_VAEGT_GSUP, ""
    SetCell lr, COL_KILDE, ""
    SetCell lr, COL_TAGS, ""

    SetCell lr, COL_KONTROL, GetSymbol(SYM_UNCHECK_CODE)
    SetCell lr, COL_KONTROLLERET, ""
    SetCell lr, COL_STATUS, STATUS_DELETE_REQUESTED
    SetCell lr, COL_SENEST_AENDRET, FormatStamp(Now)

    LogHistoryEvent HIST_ACT_SLETTET_ANMOD, keyName, Trim$(comment), _
                oLasttype, oGinf, oGsup, oKilde, oTags, _
                "", "", "", "", ""
End Sub

Public Sub UndoSoftDeleteRow(ByVal keyName As String, Optional ByVal comment As String = "")
    EnsureDeleteCache
    Dim wsC As Worksheet: Set wsC = ThisWorkbook.Worksheets(SHEET_SLET_CACHE)
    Dim anchor As Range: Set anchor = CacheFindRow(keyName)
    If anchor Is Nothing Then
        MsgBox "Kan ikke fortryde sletning – ingen gemt tilstand fundet for: " & keyName, vbExclamation
        Exit Sub
    End If

    Dim newLasttype$, newKilde$, newTags$
    Dim newGinf As Variant, newGsup As Variant
    Dim d As Double, s As String

    newLasttype = CStr(wsC.Cells(anchor.Row, "B").Value)

    s = CStr(wsC.Cells(anchor.Row, "C").Value)
    If TryParseLocalDouble(s, d) Then
        newGinf = d
    Else
        newGinf = ""            ' bevar “tom”
    End If

    s = CStr(wsC.Cells(anchor.Row, "D").Value)
    If TryParseLocalDouble(s, d) Then
        newGsup = d
    Else
        newGsup = ""            ' bevar “tom”
    End If

    newKilde = CStr(wsC.Cells(anchor.Row, "E").Value)
    newTags = CStr(wsC.Cells(anchor.Row, "F").Value)

    Dim ws As Worksheet: Set ws = GetOrCreateSheet(SHEET_LASTBIBLIOTEK)
    Dim lo As ListObject: Set lo = ws.ListObjects(TABLE_LASTBIBLIOTEK)
    Dim lr As ListRow: Set lr = FindRowByKey(lo, COL_KONSTRUKTIONSDEL, keyName)
    If lr Is Nothing Then
        MsgBox "Rækken findes ikke længere i tabellen.", vbCritical
        Exit Sub
    End If

    Dim oldLasttype$, oldKilde$, oldTags$
    Dim oldGinf As Variant, oldGsup As Variant
    oldLasttype = NzCell(lr, COL_LASTTYPE)
    oldGinf = NzCell(lr, COL_VAEGT_GINF)
    oldGsup = NzCell(lr, COL_VAEGT_GSUP)
    oldKilde = NzCell(lr, COL_KILDE)
    oldTags = NzCell(lr, COL_TAGS)

    SetCell lr, COL_LASTTYPE, newLasttype
    SetCell lr, COL_VAEGT_GINF, newGinf
    SetCell lr, COL_VAEGT_GSUP, newGsup
    SetCell lr, COL_KILDE, newKilde
    SetCell lr, COL_TAGS, newTags

    ApplyGHFormatForRow lr

    SetCell lr, COL_KONTROL, GetSymbol(SYM_UNCHECK_CODE)
    SetCell lr, COL_KONTROLLERET, ""
    SetCell lr, COL_STATUS, STATUS_MISSING
    SetCell lr, COL_SENEST_AENDRET, FormatStamp(Now)

    If Len(comment) = 0 Then comment = "Sletning afvist"
    LogHistoryEvent HIST_ACT_SLET_AFVIST, keyName, comment, _
                    oldLasttype, oldGinf, oldGsup, oldKilde, oldTags, _
                    newLasttype, newGinf, newGsup, newKilde, newTags

    wsC.rows(anchor.Row).Delete
End Sub

Public Sub ToggleControl(ByVal target As Range)
    Dim ws As Worksheet: Set ws = GetOrCreateSheet(SHEET_LASTBIBLIOTEK)
    Dim lo As ListObject: Set lo = ws.ListObjects(TABLE_LASTBIBLIOTEK)
    If lo Is Nothing Then Exit Sub
    If Intersect(target, lo.DataBodyRange) Is Nothing Then Exit Sub

    Dim lr As ListRow: Set lr = RowFromTarget(lo, target)
    If lr Is Nothing Then Exit Sub

    Dim keyName As String: keyName = NzCell(lr, COL_KONSTRUKTIONSDEL)
    If Len(keyName) = 0 Then keyName = "(uden navn)"

    Dim cur As String: cur = NzCell(lr, COL_KONTROL)
    Dim status As String: status = NzCell(lr, COL_STATUS)

    Dim userInit As String
    userInit = GetInitials()

    If cur = GetSymbol(SYM_CHECK_CODE) Then
        Dim okRemove As Boolean
        okRemove = ConfirmControl( _
            "Du er ved at fjerne en kontrol." & vbCrLf & vbCrLf & _
            "Ønsker du at fortsætte?", _
            "Fjern kontrol", _
            "Nej, bevar kontrol", _
            "Ja, fjern kontrol" _
        )
        If Not okRemove Then Exit Sub

        Dim remComment As String
        If Not GetControlComment(remComment, _
            "Tilføj evt. en kommentar til fjernelse af kontrol:", _
            "Kommentar (valgfri)") Then
            Exit Sub
        End If

        SetCell lr, COL_KONTROL, GetSymbol(SYM_UNCHECK_CODE)
        SetCell lr, COL_KONTROLLERET, ""
        If status = STATUS_OK Then SetCell lr, COL_STATUS, STATUS_MISSING
        SetCell lr, COL_SENEST_AENDRET, FormatStamp(Now)

        LogHistorySimple HIST_ACT_KONTROL_FJERNET, keyName, remComment
        Exit Sub
    End If

    If status = STATUS_DELETE_REQUESTED Then
        Dim deleterInitials As String
        deleterInitials = ParseInitialsFromStamp(NzCell(lr, COL_SENEST_AENDRET))

        If Len(deleterInitials) > 0 And StrComp(deleterInitials, userInit, vbTextCompare) = 0 Then
            MsgBox "Du kan ikke kontrollere en sletning, du selv har anmodet om.", vbCritical
            Exit Sub
        End If

        Dim w As frmDeleteWarn
        Set w = New frmDeleteWarn
        w.Configure _
            "Du er ved at godkende en sletning af rækken." & vbCrLf & vbCrLf & _
            "Hvis du fortsætter, slettes rækken fra tabellen." & vbCrLf & _
            "Vil du fortsætte?", _
            "Godkend sletning", _
            "Afbryd", _
            "Ja, slet rækken"
        w.Show
        If Not w.Proceed Then Exit Sub

        LogHistorySimple HIST_ACT_SLETTET_GODK, keyName
        PurgeCacheFor keyName
        lr.Delete
        Exit Sub
    End If

    If status = STATUS_MISSING Then
        Dim creatorInitials As String
        creatorInitials = ParseInitialsFromStamp(NzCell(lr, COL_OPRETTET))

        Dim mustWarn As Boolean
        mustWarn = (Len(creatorInitials) > 0 And StrComp(creatorInitials, userInit, vbTextCompare) = 0)

        Dim okControl As Boolean
        If mustWarn Then
            okControl = ConfirmControl( _
                "Rækken bør ikke kontrolleres af samme bruger, som har oprettet den." & vbCrLf & _
                "Ønsker du at fortsætte?", _
                "Advarsel", _
                "Afbryd", _
                "Ja, fortsæt kontrol" _
            )
            If Not okControl Then Exit Sub
        Else
            okControl = ConfirmControl( _
                "Du er ved at kontrollere rækken." & vbCrLf & vbCrLf & _
                "Ønsker du at fortsætte?", _
                "Bekræft kontrol", _
                "Afbryd", _
                "Ja, fortsæt kontrol" _
            )
            If Not okControl Then Exit Sub
        End If

        Dim ctlComment As String
        If Not GetControlComment(ctlComment, _
            "Tilføj evt. en kommentar til kontrollen:", _
            "Kommentar (valgfri)") Then
            Exit Sub
        End If

        SetCell lr, COL_KONTROL, GetSymbol(SYM_CHECK_CODE)
        SetCell lr, COL_KONTROLLERET, FormatStamp(Now)
        SetCell lr, COL_STATUS, STATUS_OK

        LogHistorySimple HIST_ACT_KONTROLLERET, keyName, ctlComment
        Exit Sub
    End If
End Sub

'--- Slette-cache -----------------------------------------------------

Private Sub EnsureDeleteCache()
    Dim ws As Worksheet
    Set ws = GetOrCreateSheet(SHEET_SLET_CACHE) ' REFACTORED: cDeleteCacheSheet -> SHEET_SLET_CACHE
    If ws.Cells(1, 1).Value = "" Then
        ws.Range("A1:H1").Value = Array( _
            COL_KONSTRUKTIONSDEL, COL_LASTTYPE, COL_VAEGT_GINF, COL_VAEGT_GSUP, COL_KILDE, COL_TAGS, _
            COL_CACHE_DELETED_AT, COL_CACHE_DELETED_BY _
        )
    End If
    On Error Resume Next
    ws.Visible = xlSheetVeryHidden
    On Error GoTo 0
End Sub

Private Function CacheFindRow(ByVal keyName As String) As Range
    Dim ws As Worksheet, lastRow As Long, r As Long
    Set ws = GetOrCreateSheet(SHEET_SLET_CACHE)
    lastRow = ws.Cells(ws.rows.Count, "A").End(xlUp).Row
    For r = 2 To lastRow
        If StrComp(CStr(ws.Cells(r, "A").Value), keyName, vbBinaryCompare) = 0 Then
            Set CacheFindRow = ws.Cells(r, "A")
            Exit Function
        End If
    Next r
End Function

Private Sub CacheRowForDeletion(lr As ListRow)
    EnsureDeleteCache
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets(SHEET_SLET_CACHE)

    Dim keyName As String: keyName = NzCell(lr, COL_KONSTRUKTIONSDEL)
    Dim anchor As Range: Set anchor = CacheFindRow(keyName)
    Dim rowIx As Long
    If anchor Is Nothing Then
        rowIx = ws.Cells(ws.rows.Count, "A").End(xlUp).Row + 1
    Else
        rowIx = anchor.Row
    End If

    ws.Cells(rowIx, "A").Value = keyName
    ws.Cells(rowIx, "B").Value = NzCell(lr, COL_LASTTYPE)
    ws.Cells(rowIx, "E").Value = NzCell(lr, COL_KILDE)
    ws.Cells(rowIx, "F").Value = NzCell(lr, COL_TAGS)
    ws.Cells(rowIx, "G").Value = Now
    ws.Cells(rowIx, "H").Value = GetInitials()
    
    Dim d As Double, s As String
    s = NzCell(lr, COL_VAEGT_GINF)
    If TryParseLocalDouble(s, d) Then
        ws.Cells(rowIx, "C").Value = d
    Else
        ws.Cells(rowIx, "C").Value = ""
    End If

    s = NzCell(lr, COL_VAEGT_GSUP)
    If TryParseLocalDouble(s, d) Then
        ws.Cells(rowIx, "D").Value = d
    Else
        ws.Cells(rowIx, "D").Value = ""
    End If
End Sub

Public Sub PurgeCacheFor(ByVal keyName As String)
    Dim ws As Worksheet, anchor As Range
    Set ws = GetOrCreateSheet(SHEET_SLET_CACHE)
    Set anchor = CacheFindRow(keyName)
    If Not anchor Is Nothing Then
        ws.rows(anchor.Row).Delete
    End If
End Sub

'--- Kontrol-dialoger -----------------------------------------------

Private Function ConfirmControl(ByVal message As String, _
                                ByVal caption As String, _
                                ByVal cancelText As String, _
                                ByVal proceedText As String) As Boolean
    Dim d As frmControlWarn
    Set d = New frmControlWarn
    d.Configure message, caption, cancelText, proceedText
    d.Show
    ConfirmControl = d.Proceed
    Unload d
End Function


Private Function GetControlComment(ByRef outComment As String, _
                                   ByVal prompt As String, _
                                   ByVal caption As String) As Boolean
    Dim c As frmControlComment
    Set c = New frmControlComment
    c.Configure prompt, caption
    c.Show

    If c.Proceed Then
        outComment = c.comment
        GetControlComment = True
    Else
        outComment = ""
        GetControlComment = False
    End If

    Unload c
End Function


