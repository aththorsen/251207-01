Attribute VB_Name = "modNEWLastRows"
Option Explicit

'===========================================================
' modLastRows
' Række-baseret logik for Lastbibliotek:
'   - Opret ny konstruktionsdel
'   - Rediger eksisterende
'   - Opslag på konstruktionsdelsnavn
'   - Formatering af ginf/gsup (ApplyGHFormatForRow)
'   - Find/tilføj skrivbar række (GetWritableRow)
'
' Bemærk:
'   - Bruger TKonstrRow, NzCell, SetCell, FindRowByKey
'     fra modLastCommon.
'   - Bruger kolonne- og formatkonstanter fra modConstants.
'   - Bruger LogHistoryEvent / FormatStamp osv.
'===========================================================

Public Sub InsertKonstruktionsdelRow(ByRef r As TKonstrRow)
    On Error GoTo EH

    Dim ws As Worksheet: Set ws = GetOrCreateSheet(SHEET_LASTBIBLIOTEK)
    Dim lo As ListObject: Set lo = ws.ListObjects(TABLE_LASTBIBLIOTEK)

    Dim newRow As ListRow
    Set newRow = GetWritableRow(lo)

    With newRow.Range
        ' REFACTORED: header-strenge -> kolonnekonstanter
        .Cells(1, GetColIndex(lo, COL_KONTROL)).Value = GetSymbol(SYM_UNCHECK_CODE)    ' TODO senere: SymbolUnchecked()
        .Cells(1, GetColIndex(lo, COL_SLET)).Value = GetSymbol(SYM_DELETE_CODE)        ' TODO: SymbolDelete()
        .Cells(1, GetColIndex(lo, COL_REDIGER)).Value = GetSymbol(SYM_EDIT_CODE)       ' TODO: SymbolEdit()
        .Cells(1, GetColIndex(lo, COL_HISTORIK)).Value = GetSymbol(SYM_HISTORY_CODE)   ' TODO: SymbolHistory()

        .Cells(1, GetColIndex(lo, COL_KONSTRUKTIONSDEL)).Value = r.Konstruktionsdel
        .Cells(1, GetColIndex(lo, COL_LASTTYPE)).Value = r.Lasttype
        .Cells(1, GetColIndex(lo, COL_VAEGT_GINF)).Value = r.ginf
        .Cells(1, GetColIndex(lo, COL_VAEGT_GSUP)).Value = r.gsup
        .Cells(1, GetColIndex(lo, COL_KILDE)).Value = r.Kilde
        .Cells(1, GetColIndex(lo, COL_TAGS)).Value = r.Tags

        .Cells(1, GetColIndex(lo, COL_OPRETTET)).Value = FormatStamp(Now)
        .Cells(1, GetColIndex(lo, COL_KONTROLLERET)).Value = ""
        .Cells(1, GetColIndex(lo, COL_STATUS)).Value = STATUS_MISSING ' REFACTORED: statuskonstant (samme navn, men fremover fra modConstants)
        .Cells(1, GetColIndex(lo, COL_SENEST_AENDRET)).Value = ""
    End With
    
    ApplyGHFormatForRow newRow

    LogHistoryEvent HIST_ACT_OPRETTET, r.Konstruktionsdel, "", _
                    "", "", "", "", "", _
                    r.Lasttype, r.ginf, r.gsup, r.Kilde, r.Tags   ' REFACTORED: "Oprettet" -> HIST_ACT_OPRETTET

    Exit Sub
EH:
    MsgBox "Kunne ikke indsætte række: " & Err.Description, vbCritical
End Sub

Public Sub ApplyRowEdits(ByVal keyName As String, ByVal newLasttype As String, _
                         ByVal newGinf As Double, ByVal newGsup As Double, _
                         ByVal newKilde As String, ByVal newTags As String, _
                         ByVal comment As String)
    Dim ws As Worksheet: Set ws = GetOrCreateSheet(SHEET_LASTBIBLIOTEK)
    Dim lo As ListObject: Set lo = ws.ListObjects(TABLE_LASTBIBLIOTEK)
    If lo Is Nothing Then Exit Sub

    Dim lr As ListRow: Set lr = FindRowByKey(lo, COL_KONSTRUKTIONSDEL, keyName) ' REFACTORED
    If lr Is Nothing Then
        MsgBox "Rækken kunne ikke findes til redigering.", vbCritical
        Exit Sub
    End If

    Dim vLasttype$, vKilde$, vTags$
    Dim vGinf#, vGsup#
    vLasttype = NzCell(lr, COL_LASTTYPE)
    vGinf = ReadCellAsDouble(lr, COL_VAEGT_GINF)
    vGsup = ReadCellAsDouble(lr, COL_VAEGT_GSUP)
    vKilde = NzCell(lr, COL_KILDE)
    vTags = NzCell(lr, COL_TAGS)

    SetCell lr, COL_LASTTYPE, newLasttype
    SetCell lr, COL_VAEGT_GINF, newGinf
    SetCell lr, COL_VAEGT_GSUP, newGsup
    SetCell lr, COL_KILDE, newKilde
    SetCell lr, COL_TAGS, newTags

    LogHistoryEvent HIST_ACT_REDIGERET, keyName, comment, _
                    vLasttype, vGinf, vGsup, vKilde, vTags, _
                    newLasttype, newGinf, newGsup, newKilde, newTags

    SetCell lr, COL_KONTROL, GetSymbol(SYM_UNCHECK_CODE)
    SetCell lr, COL_KONTROLLERET, ""
    SetCell lr, COL_STATUS, STATUS_MISSING
    SetCell lr, COL_SENEST_AENDRET, FormatStamp(Now)
End Sub

Public Function FindFirstRowForKonstruktionsdel(ByVal name As String) As Long
    Dim ws As Worksheet: Set ws = GetOrCreateSheet(SHEET_LASTBIBLIOTEK)
    Dim lo As ListObject: Set lo = ws.ListObjects(TABLE_LASTBIBLIOTEK)
    If lo Is Nothing Then Exit Function

    Dim target As String: target = NormalizeKey(name)
    Dim lr As ListRow, cur As String

    For Each lr In lo.ListRows
        cur = NormalizeKey(NzCell(lr, COL_KONSTRUKTIONSDEL))
        If Len(cur) > 0 Then
            If cur = target Then
                FindFirstRowForKonstruktionsdel = lr.Range.Row
                Exit Function
            End If
        End If
    Next lr
End Function

Public Sub ApplyGHFormatForRow(ByVal lr As ListRow)
    Dim lo As ListObject: Set lo = lr.Parent
    Dim ixF&, ixGinf&, ixGsup&
    ixF = GetColIndex(lo, COL_LASTTYPE)
    ixGinf = GetColIndex(lo, COL_VAEGT_GINF)
    ixGsup = GetColIndex(lo, COL_VAEGT_GSUP)
    If ixF = 0 Or ixGinf = 0 Or ixGsup = 0 Then Exit Sub

    Dim fVal As String
    fVal = CStr(lr.Range.Cells(1, ixF).Value)

    Select Case fVal
        Case LASTTYPE_RUMVAEGT
            lr.Range.Cells(1, ixGinf).NumberFormatLocal = FMT_DECIMAL_GINF
            lr.Range.Cells(1, ixGsup).NumberFormatLocal = FMT_DECIMAL_GINF
        Case LASTTYPE_FLADEVAEGT
            lr.Range.Cells(1, ixGinf).NumberFormatLocal = FMT_DECIMAL_GSUP
            lr.Range.Cells(1, ixGsup).NumberFormatLocal = FMT_DECIMAL_GSUP
        Case Else
            lr.Range.Cells(1, ixGinf).NumberFormatLocal = FMT_DECIMAL_DEFAULT
            lr.Range.Cells(1, ixGsup).NumberFormatLocal = FMT_DECIMAL_DEFAULT
    End Select
End Sub

Public Function GetWritableRow(ByVal lo As ListObject) As ListRow
    If Not lo.DataBodyRange Is Nothing Then
        If Application.WorksheetFunction.CountA(lo.DataBodyRange.rows(1)) = 0 Then
            Set GetWritableRow = lo.ListRows(1)
            Exit Function
        End If
    End If
    Set GetWritableRow = lo.ListRows.Add
End Function


