Attribute VB_Name = "modUtils"
Option Explicit

'=============================  modUtils  =============================
' Hjælpefunktioner for ark/tabel, parsing, stempler, historik og validering

Public Function GetOrCreateSheet(ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.name = sheetName
    End If
    Set GetOrCreateSheet = ws
End Function

Public Function RowFromTarget(lo As ListObject, target As Range) As ListRow
    Dim lr As ListRow
    For Each lr In lo.ListRows
        If Not Intersect(target.EntireRow, lr.Range.EntireRow) Is Nothing Then
            Set RowFromTarget = lr
            Exit Function
        End If
    Next
End Function


Public Function CreateOrGetTable(ByVal ws As Worksheet, _
                                 ByVal tableName As String, _
                                 ByVal headerRange As Range) As ListObject
    Dim lo As ListObject
    On Error Resume Next
    Set lo = ws.ListObjects(tableName)
    On Error GoTo 0

    If lo Is Nothing Then
        Dim tblRange As Range
        ' Mindst én tom datarække (drives af headerRange bredde)
        Set tblRange = ws.Range(headerRange.Cells(1, 1), headerRange.Cells(1, headerRange.Columns.Count)).Resize(2)
        headerRange.Offset(1).EntireRow.ClearContents
        Set lo = ws.ListObjects.Add(xlSrcRange, tblRange, , xlYes)
        lo.name = tableName
    End If
    Set CreateOrGetTable = lo
End Function

'--- Navne-baseret kolonneopslag -------------------------------------
Public Function GetListColumnByHeader(lo As ListObject, ByVal header As String) As ListColumn
    Dim lc As ListColumn
    For Each lc In lo.ListColumns
        If StrComp(Trim$(lc.name), Trim$(header), vbTextCompare) = 0 Then
            Set GetListColumnByHeader = lc
            Exit Function
        End If
    Next
End Function

Public Function GetColIndex(lo As ListObject, ByVal header As String) As Long
    Dim lc As ListColumn: Set lc = GetListColumnByHeader(lo, header)
    If lc Is Nothing Then
        GetColIndex = 0
    Else
        GetColIndex = lc.Index
    End If
End Function

'--- Robust parsing af tal efter brugerens locale ---------------------
Public Function TryParseLocalDouble(ByVal s As String, ByRef outVal As Double) As Boolean
    Dim t As String, decSep As String, otherSep As String
    t = Trim$(s)
    If Len(t) = 0 Then Exit Function

    decSep = Application.International(xlDecimalSeparator)
    otherSep = IIf(decSep = ",", ".", ",")

    t = Replace$(t, " ", "")
    t = Replace$(t, otherSep, decSep)

    On Error GoTo EH
    outVal = CDbl(t)
    TryParseLocalDouble = True
    Exit Function
EH:
    TryParseLocalDouble = False
End Function

'--- Valider lasttype --------------------------------------------------
Public Function IsValidLasttype(ByVal s As String) As Boolean
    Dim v As String
    v = Trim$(s)
    IsValidLasttype = (StrComp(v, LASTTYPE_RUMVAEGT, vbTextCompare) = 0) _
                   Or (StrComp(v, LASTTYPE_FLADEVAEGT, vbTextCompare) = 0)
End Function

'--- Initialer & tidsstempler -----------------------------------------
Public Function GetInitials() As String
    Dim nm As String: nm = Trim$(Application.UserName)
    Dim u As String: u = Trim$(Environ$("Username"))
    Dim parts() As String, i As Long, s As String

    If Len(nm) > 0 Then
        parts = Split(nm, " ")
        For i = LBound(parts) To UBound(parts)
            If Len(parts(i)) > 0 Then s = s & UCase$(Left$(parts(i), 1))
        Next
        If Len(s) > 0 Then
            GetInitials = s
            Exit Function
        End If
    End If

    If Len(u) > 0 Then
        GetInitials = UCase$(Left$(u, 3))
    Else
        GetInitials = "USR"
    End If
End Function

Public Function FormatStamp(ByVal dt As Date) As String
    ' yyyy-mm-dd HH:mm/INIT
    FormatStamp = Format(dt, "yyyy-mm-dd hh:nn") & "/" & GetInitials()
End Function

Public Function ParseInitialsFromStamp(ByVal stamp As String) As String
    Dim p As Long: p = InStr(1, stamp, "/", vbTextCompare)
    If p > 0 Then ParseInitialsFromStamp = Mid$(stamp, p + 1)
End Function

'=============================  Historik (ark + tabel)  =============================
Public Sub EnsureHistorySheet()
    Dim ws As Worksheet
    Set ws = GetOrCreateSheet(SHEET_HISTORIK)

    ' Top-sektion (ryddes og styles – påvirker ikke tabellen under række 6)
    With ws.Range("A1:N5")
        .ClearContents
        .ClearFormats
    End With

    ' Grundtypografi
    With ws
        .Cells.Font.name = "Arial Narrow"
        .Cells.WrapText = False

        ' Rækkehøjder 1–5
        .rows(1).RowHeight = 9.6
        .rows(2).RowHeight = 24
        .rows(3).RowHeight = 9.6
        .rows(4).RowHeight = 24
        .rows(5).RowHeight = 24

        ' Titel i A2
        With .Range("A2")
            .Value = SHEET_HISTORIK
            .Font.name = "Arial"
            .Font.Size = 20
            .Font.Bold = True
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .IndentLevel = 1
        End With
    End With
End Sub

Public Function EnsureHistoryTable() As ListObject
    ' [Konstanter] Ark, tabelnavn, headers og datoformat
    Dim ws As Worksheet: Set ws = GetOrCreateSheet(SHEET_HISTORIK)

    Dim headers As Variant
    headers = HistorikHeaders()  ' central header-kilde
    
    Dim hdrAddr As String
    hdrAddr = "A" & HEADER_ROW

    Dim lo As ListObject
    On Error Resume Next
    Set lo = ws.ListObjects(TABLE_HISTORIK)
    On Error GoTo 0

    If lo Is Nothing Then
        ' Opret ny tabel med header i række 6
        ws.Range(hdrAddr).Resize(1, UBound(headers) + 1).Value = headers
        Dim rng As Range
        ' Dynamisk opbygning: header + 1 tom datarække
        Set rng = ws.Range(hdrAddr).Resize(2, UBound(headers) + 1)
        Set lo = ws.ListObjects.Add(xlSrcRange, rng, , xlYes)
      lo.name = TABLE_HISTORIK
    Else
        ' Migrér eksisterende tabel til række HEADER_ROW
        modUIStyle.EnsureHeaderAtRow lo, HEADER_ROW

        ' Sæt headertekster ensartet (bevarer data)
        ws.Range(hdrAddr).Resize(1, UBound(headers) + 1).Value = headers
    End If

    ' Datoformat konsekvent (kolonne A)
    ws.Columns("A").NumberFormat = FMT_DATOSTAMP

    Set EnsureHistoryTable = lo
End Function



Public Function FormatLocalNumber(v As Variant) As String
    If IsEmpty(v) Or IsNull(v) Or Len(Trim$(CStr(v))) = 0 Then Exit Function
    Dim s As String, decSep As String
    decSep = Application.International(xlDecimalSeparator)
    s = Format$(CDbl(v), "0.00")                  ' altid . i VBA-format
    FormatLocalNumber = Replace$(s, ".", decSep)  ' lokalt komma/punktum
End Function

' Tekst-præsentation af sort nedad-pil: U+2B07 + U+FE0E
Public Function DownArrow() As String
    DownArrow = ChrW(&H2B07) & ChrW(&HFE0E)   ' "??"
End Function

Private Function BuildChangeCell(ByVal oldVal As String, ByVal newVal As String) As String
    ' Hvis begge er ens eller begge tomme -> tom
    If StrComp(Trim$(oldVal), Trim$(newVal), vbBinaryCompare) = 0 Then Exit Function
    If Len(Trim$(oldVal)) = 0 And Len(Trim$(newVal)) = 0 Then Exit Function

    Dim A$: A = DownArrow()

    If Len(oldVal) = 0 Then
        BuildChangeCell = vbLf & A & vbLf & newVal          ' "" -> ny
    ElseIf Len(newVal) = 0 Then
        BuildChangeCell = oldVal & vbLf & A & vbLf          ' gammel -> ""
    Else
        BuildChangeCell = oldVal & vbLf & A & vbLf & newVal  ' gammel -> ny
    End If
End Function

Public Sub LogHistoryEvent(action As String, keyName As String, comment As String, _
                           oldLasttype As String, oldGinf As Variant, oldGsup As Variant, oldKilde As String, oldTags As String, _
                           newLasttype As String, newGinf As Variant, newGsup As Variant, newKilde As String, newTags As String)

    EnsureHistorySheet
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets(SHEET_HISTORIK)  ' [Konstant]
    Dim loH As ListObject: Set loH = EnsureHistoryTable()

    ' Tal -> tekst i lokal formattering
    Dim oldGinfTxt$, oldGsupTxt$, newGinfTxt$, newGsupTxt$
    oldGinfTxt = FormatLocalNumber(oldGinf)
    oldGsupTxt = FormatLocalNumber(oldGsup)
    newGinfTxt = FormatLocalNumber(newGinf)
    newGsupTxt = FormatLocalNumber(newGsup)

    ' Ændringsceller
    Dim fLasttype$, fGinf$, fGsup$, fKilde$, fTags$
    fLasttype = BuildChangeCell(oldLasttype, newLasttype)
    fGinf = BuildChangeCell(oldGinfTxt, newGinfTxt)
    fGsup = BuildChangeCell(oldGsupTxt, newGsupTxt)
    fKilde = BuildChangeCell(oldKilde, newKilde)
    fTags = BuildChangeCell(oldTags, newTags)

    ' Ny tabelrække
    Dim r As ListRow: Set r = loH.ListRows.Add

    ' Kolonneindeks efter navn (robust hvis rækkefølge ændres)
    Dim cTid&, cInit&, cHandling&, cKommentar&, cKey&, cLT&, cGinf&, cGsup&, cKilde&, cTags&
    cTid = HistColIx(loH, COL_H_TID):          cInit = HistColIx(loH, COL_H_INITIALER)
    cHandling = HistColIx(loH, COL_H_HANDLING): cKommentar = HistColIx(loH, COL_H_KOMMENTAR)
    cKey = HistColIx(loH, COL_KONSTRUKTIONSDEL)
    cLT = HistColIx(loH, COL_LASTTYPE):        cGinf = HistColIx(loH, COL_VAEGT_GINF)
    cGsup = HistColIx(loH, COL_VAEGT_GSUP):    cKilde = HistColIx(loH, COL_KILDE)
    cTags = HistColIx(loH, COL_TAGS)

    ' Skriv celler i den nyoprettede tabelrække
    With r.Range
        .Cells(1, cTid).Value = Now
        .Cells(1, cInit).Value = GetInitials()
        .Cells(1, cHandling).Value = action
        .Cells(1, cKommentar).Value = comment
        .Cells(1, cKey).Value = keyName
        .Cells(1, cLT).Value = fLasttype
        .Cells(1, cGinf).Value = fGinf
        .Cells(1, cGsup).Value = fGsup
        .Cells(1, cKilde).Value = fKilde
        .Cells(1, cTags).Value = fTags
    End With

    ' Formater KUN den indsatte række (uændret visuel logik)
    With r.Range.rows(1)
        .Font.name = "Arial Narrow": .Font.Size = 11: .VerticalAlignment = xlCenter

    ' A, B centreres som før
    .Columns(cTid).HorizontalAlignment = xlCenter
    .Columns(cInit).HorizontalAlignment = xlCenter

    ' Ønsket venstre + indrykning 2
    .Columns(cHandling).HorizontalAlignment = xlLeft
    .Columns(cHandling).IndentLevel = 2


    .Columns(cKommentar).HorizontalAlignment = xlLeft
    .Columns(cKommentar).IndentLevel = 2
    .Columns(cKommentar).WrapText = True

    ' Konstruktionsdel venstre + indrykning 2
    .Columns(cKey).HorizontalAlignment = xlLeft
    .Columns(cKey).IndentLevel = 2

    ' Lasttype (ændringspil) må gerne ombrydes
    .Columns(cLT).HorizontalAlignment = xlCenter
    .Columns(cLT).WrapText = True

    ' Vægt-kolonner: centrér + wrap (så multi-line vises)
    .Columns(cGinf).HorizontalAlignment = xlCenter
    .Columns(cGinf).WrapText = True

    .Columns(cGsup).HorizontalAlignment = xlCenter
    .Columns(cGsup).WrapText = True

    ' Kilde/Tags centreret som i eksisterende kode (kommentar sagde venstre)
    .Columns(cKilde).HorizontalAlignment = xlCenter
    .Columns(cKilde).WrapText = True
    .Columns(cTags).HorizontalAlignment = xlCenter
    .Columns(cTags).WrapText = True
    End With

End Sub


Public Sub LogHistorySimple(action As String, keyName As String, Optional comment As String = "")
    EnsureHistorySheet
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets(SHEET_HISTORIK)  ' [Konstant]
    Dim loH As ListObject: Set loH = EnsureHistoryTable()

    Dim r As ListRow: Set r = loH.ListRows.Add

    Dim cTid&, cInit&, cHandling&, cKommentar&, cKey&
    cTid = HistColIx(loH, COL_H_TID)
    cInit = HistColIx(loH, COL_H_INITIALER)
    cHandling = HistColIx(loH, COL_H_HANDLING)
    cKommentar = HistColIx(loH, COL_H_KOMMENTAR)
    cKey = HistColIx(loH, COL_KONSTRUKTIONSDEL)

    With r.Range
        .Cells(1, cTid).Value = Now
        .Cells(1, cInit).Value = GetInitials()
        .Cells(1, cHandling).Value = action
        .Cells(1, cKommentar).Value = comment
        .Cells(1, cKey).Value = keyName
    End With

With r.Range.rows(1)
    .Font.name = "Arial Narrow": .Font.Size = 11: .VerticalAlignment = xlCenter
    .Columns(cTid).HorizontalAlignment = xlCenter
    .Columns(cInit).HorizontalAlignment = xlCenter
    ' Handling venstre + indrykning 2
    .Columns(cHandling).HorizontalAlignment = xlLeft
    .Columns(cHandling).IndentLevel = 2
    ' Kommentar wrap + indrykning 2
    .Columns(cKommentar).HorizontalAlignment = xlLeft
    .Columns(cKommentar).IndentLevel = 2
    .Columns(cKommentar).WrapText = True
    ' Konstruktionsdel venstre + indrykning 2
    .Columns(cKey).HorizontalAlignment = xlLeft
    .Columns(cKey).IndentLevel = 2
End With

End Sub


' Læs et talfelt som Double fra en ListRow baseret på kolonneheader.
' - Returnerer 0 hvis tomt eller ikke-tal (kan udvides hvis du vil skelne Empty).
Public Function ReadCellAsDouble(lr As ListRow, ByVal header As String) As Double
    Dim lo As ListObject: Set lo = lr.Parent
    Dim ix As Long: ix = GetColIndex(lo, header)
    If ix = 0 Then Exit Function

    Dim v As Variant
    v = lr.Range.Cells(1, ix).Value

    If IsNumeric(v) Then
        ReadCellAsDouble = CDbl(v)             ' direkte numerisk værdi fra cellen
    Else
        Dim d As Double
        If TryParseLocalDouble(CStr(v), d) Then
            ReadCellAsDouble = d                ' locale-robust fallback på tekst
        Else
            ReadCellAsDouble = 0                ' eller håndter anderledes, hvis du vil
        End If
    End If
End Function

Private Function HistColIx(lo As ListObject, ByVal header As String) As Long
    On Error GoTo EH
    HistColIx = lo.ListColumns(header).Index
    Exit Function
EH:
    ' Hvis kolonnenavnet ikke findes, kast en klar fejl
    ' [Konstant] tabelnavn i fejlbesked
    Err.Raise vbObjectError + 513, "HistColIx", "Kolonnen '" & header & "' blev ikke fundet i " & TABLE_HISTORIK & "."
End Function

'=== modUtils ===
Private Sub EnsureLasttypeLookupRange()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SHEET_OPSLAG_LAST)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
        ws.name = SHEET_OPSLAG_LAST
        ws.Visible = xlSheetVeryHidden
        ws.Range("A1").Value = LASTTYPE_RUMVAEGT
        ws.Range("A2").Value = LASTTYPE_FLADEVAEGT
    End If
End Sub

'--- Datavalidering for Lasttype (navne-baseret) ----------------------
Public Sub EnsureValidationLasttype(ByVal lo As ListObject)
    EnsureLasttypeLookupRange
    Dim lc As ListColumn
    On Error Resume Next
    Set lc = lo.ListColumns(COL_LASTTYPE)  ' [Konstant]
    On Error GoTo 0
    If lc Is Nothing Then Exit Sub

    Dim ws As Worksheet: Set ws = lo.Parent
    Dim firstDataRow As Long: firstDataRow = lo.HeaderRowRange.Row + 1
    Dim lastRow As Long:      lastRow = ws.rows.Count

    Dim rngCol As Range
    Set rngCol = ws.Range(lc.Range.Cells(1, 1).Offset(1, 0), ws.Cells(lastRow, lc.Range.Column)) ' hele kolonnen under header

    With rngCol
        .Validation.Delete
        .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
            Operator:=xlBetween, Formula1:=VALID_LASTTYPE_RANGE  ' [Konstant]
        .Validation.IgnoreBlank = False
        .Validation.InCellDropdown = True
        .Validation.ErrorTitle = "Ugyldig lasttype"
        .Validation.ErrorMessage = "Vælg enten '" & LASTTYPE_RUMVAEGT & "' eller '" & LASTTYPE_FLADEVAEGT & "'."
    End With
End Sub

' Returnerer et 1-d array (1..N) af unikke 'Konstruktionsdel' fra tblHistorik
Public Function GetHistoryUniqueKeysArray() As Variant
    Dim loH As ListObject
    Set loH = EnsureHistoryTable()
    If loH Is Nothing Or loH.DataBodyRange Is Nothing Then Exit Function

    Dim ixKey As Long
    ixKey = loH.ListColumns(COL_KONSTRUKTIONSDEL).Index  ' [Konstant]

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1  ' TextCompare

    Dim lr As ListRow, s As String
    For Each lr In loH.ListRows
        s = Trim$(CStr(lr.Range.Cells(1, ixKey).Value))
        If Len(s) > 0 Then
            If Not dict.Exists(s) Then dict.Add s, True
        End If
    Next lr

    If dict.Count = 0 Then Exit Function

    Dim arr() As Variant, i As Long
    ReDim arr(1 To dict.Count)
    i = 1
    Dim k As Variant
    For Each k In dict.keyS
        arr(i) = CStr(k)
        i = i + 1
    Next k

    GetHistoryUniqueKeysArray = arr
End Function



