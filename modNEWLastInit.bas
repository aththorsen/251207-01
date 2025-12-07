Attribute VB_Name = "modNEWLastInit"
Option Explicit

'===========================================================
' modLastInit
' Opsætning / re-opsætning af Lastbibliotek-arket:
'   - SetupLastbibliotek
'   - Knapperne på arket
'   - Sikring af tabelstruktur og kolonne-rækkefølge
'   - Bevaring/genskabelse af filtre
'===========================================================

Public Sub SetupLastbibliotek()
    On Error GoTo EH
    Application.ScreenUpdating = False

    ' REFACTORED: cSheetName -> SHEET_LASTBIBLIOTEK
    Dim ws As Worksheet
    Set ws = GetOrCreateSheet(SHEET_LASTBIBLIOTEK)

    ' REFACTORED: Lokal headers-array erstattet af LastbibliotekHeaders() fra modConstants
    Dim headers As Variant
    headers = LastbibliotekHeaders()   ' tidligere hardcoded array

    ' REFACTORED: cTableName -> TABLE_LASTBIBLIOTEK
    Dim lo As ListObject
    On Error Resume Next
    Set lo = ws.ListObjects(TABLE_LASTBIBLIOTEK)
    On Error GoTo 0

    If lo Is Nothing Then
        ws.Range("A6").Resize(1, UBound(headers) + 1).Value = headers
        ' tidligere: CreateOrGetTable(ws, cTableName, ...)
        Set lo = CreateOrGetTable(ws, TABLE_LASTBIBLIOTEK, ws.Range("A6:N6"))
    Else
        ' REFACTORED: bruger stadig expectedHeaders (headers)
        EnsureTableColumnsAndHeaders lo, headers
    End If

    ' Kolonnebredder & alignment – ingen konstanter endnu (lav prioritet)
    With ws
        .Columns("A").ColumnWidth = 6     ' COL_KONTROL
        .Columns("B").ColumnWidth = 6     ' COL_SLET
        .Columns("C").ColumnWidth = 6     ' COL_REDIGER
        .Columns("D").ColumnWidth = 6     ' COL_HISTORIK
        .Columns("E").ColumnWidth = 35    ' COL_KONSTRUKTIONSDEL
        .Columns("F").ColumnWidth = 20    ' COL_LASTTYPE
        .Columns("G").ColumnWidth = 12    ' COL_VAEGT_GINF
        .Columns("H").ColumnWidth = 12    ' COL_VAEGT_GSUP
        .Columns("I").ColumnWidth = 45    ' COL_KILDE
        .Columns("J").ColumnWidth = 35    ' COL_TAGS
        .Columns("K").ColumnWidth = 20    ' COL_OPRETTET
        .Columns("L").ColumnWidth = 20    ' COL_KONTROLLERET
        .Columns("M").ColumnWidth = 22    ' COL_STATUS
        .Columns("N").ColumnWidth = 20    ' COL_SENEST_AENDRET
    End With

    ws.Columns("G:H").NumberFormatLocal = FMT_DECIMAL_DEFAULT   ' REFACTORED: "0,00" -> FMT_DECIMAL_DEFAULT

    ' Basisjustering
    ws.Columns("A").HorizontalAlignment = xlCenter
    ws.Columns("B").HorizontalAlignment = xlCenter
    ws.Columns("C").HorizontalAlignment = xlCenter
    ws.Columns("D").HorizontalAlignment = xlCenter
    ws.Columns("E").HorizontalAlignment = xlLeft
    ws.Columns("F").HorizontalAlignment = xlCenter
    ws.Columns("G").HorizontalAlignment = xlCenter
    ws.Columns("H").HorizontalAlignment = xlCenter
    ws.Columns("I").HorizontalAlignment = xlLeft
    ws.Columns("J").HorizontalAlignment = xlLeft
    ws.Columns("K").HorizontalAlignment = xlCenter
    ws.Columns("L").HorizontalAlignment = xlCenter
    ws.Columns("M").HorizontalAlignment = xlCenter
    ws.Columns("I:J").WrapText = True

    EnsureValidationLasttype lo

    With ws.Range("A1:N5")
        .ClearContents
        .Interior.Color = xlNone
        .ClearFormats
    End With
    
    AddOrUpdateSheetButton ws
    AddOrUpdateSearchButton ws

    ' REFACTORED: header-strenge -> kolonnekonstanter (array)
    modUIStyle.HideDropDownsByHeaders lo, Array( _
        COL_KONTROL, COL_SLET, COL_REDIGER, COL_HISTORIK, _
        COL_LASTTYPE, COL_VAEGT_GINF, COL_VAEGT_GSUP, COL_KILDE, COL_TAGS _
    )

    StyleLastbibliotekSheet ws, lo

    Application.ScreenUpdating = True
    Exit Sub

EH:
    Application.ScreenUpdating = True
    MsgBox "SetupLastbibliotek (ikke-destruktiv) fejlede:" & vbCrLf & Err.Description, vbCritical
End Sub

Public Sub ShowOpretKonstruktionsdel()
    On Error GoTo EH

    Dim ws As Worksheet: Set ws = GetOrCreateSheet(SHEET_LASTBIBLIOTEK) ' REFACTORED
    Dim lo As ListObject
    On Error Resume Next
    Set lo = ws.ListObjects(TABLE_LASTBIBLIOTEK)
    On Error GoTo EH
    If lo Is Nothing Then SetupLastbibliotek

    frmKonstrDel.Show
    Exit Sub
EH:
    MsgBox "Kan ikke vise dialogen: " & Err.Description, vbCritical
End Sub

Private Sub AddOrUpdateSheetButton(ByVal ws As Worksheet)
    ' REFACTORED: BTN_NAME lokal -> BTN_OPRET (konstant)
    Const BTN_NAME As String = BTN_OPRET

    On Error Resume Next
    ws.Shapes(BTN_NAME).Delete
    On Error GoTo 0

    Dim leftPos As Double, topPos As Double, w As Double, h As Double
    leftPos = ws.Cells(1, 15).Left
    topPos = ws.Cells(2, 1).Top
    w = 180: h = 28

    Dim shp As Shape
    Set shp = ws.Shapes.AddFormControl(Type:=xlButtonControl, _
                                       Left:=leftPos, Top:=topPos, width:=w, Height:=h)
    shp.name = BTN_NAME
    shp.TextFrame.Characters.Text = "Ny konstruktionsdel…"  ' UI-tekst (kan centraliseres senere)
    shp.OnAction = "'" & ThisWorkbook.name & "'!ShowOpretKonstruktionsdel"
End Sub



Public Sub EnsureTableColumnsAndHeaders(ByVal lo As ListObject, ByVal expectedHeaders As Variant)
    Dim i As Long, nameExists As Boolean
    For i = LBound(expectedHeaders) To UBound(expectedHeaders)
        nameExists = False
        Dim lc As ListColumn
        For Each lc In lo.ListColumns
            If StrComp(Trim$(lc.name), Trim$(CStr(expectedHeaders(i))), vbTextCompare) = 0 Then
                nameExists = True
                Exit For
            End If
        Next lc
        If Not nameExists Then
            lo.ListColumns.Add
            lo.ListColumns(lo.ListColumns.Count).name = CStr(expectedHeaders(i))
        End If
    Next i

    For i = 1 To lo.ListColumns.Count
        Dim targetName As String
        targetName = CStr(lo.ListColumns(i).name)
        Dim j As Long
        For j = LBound(expectedHeaders) To UBound(expectedHeaders)
            If StrComp(Trim$(targetName), Trim$(CStr(expectedHeaders(j))), vbTextCompare) = 0 Then
                lo.HeaderRowRange.Cells(1, i).Value = CStr(expectedHeaders(j))
                Exit For
            End If
        Next j
    Next i

    Dim filt() As Variant, hadFilters As Boolean
    If Not lo.AutoFilter Is Nothing Then
        hadFilters = True
        Filters_Save lo, filt
        On Error Resume Next
        If lo.Parent.FilterMode Then lo.Parent.ShowAllData
        On Error GoTo 0
    End If
    
    Dim curPos As Long, wantPos As Long
    For wantPos = LBound(expectedHeaders) + 1 To UBound(expectedHeaders) + 1
        curPos = FindColumnIndexCaseInsensitive(lo, CStr(expectedHeaders(wantPos - 1)))
        If curPos > 0 And curPos <> wantPos Then
            lo.ListColumns(curPos).Range.Cut
            lo.ListColumns(wantPos).Range.Insert Shift:=xlToRight
        End If
    Next wantPos
    
    If hadFilters Then Filters_Restore lo, filt
End Sub



Public Function FindColumnIndexCaseInsensitive(ByVal lo As ListObject, ByVal headerName As String) As Long
    Dim k As Long
    For k = 1 To lo.ListColumns.Count
        If StrComp(Trim$(lo.ListColumns(k).name), Trim$(headerName), vbTextCompare) = 0 Then
            FindColumnIndexCaseInsensitive = k
            Exit Function
        End If
    Next k
End Function


Public Sub AddOrUpdateSearchButton(ByVal ws As Worksheet)
    Const BTN_NAME As String = BTN_FREMSOG_HIST   ' REFACTORED

    On Error Resume Next
    ws.Shapes(BTN_NAME).Delete
    On Error GoTo 0

    Dim leftPos As Double, topPos As Double, w As Double, h As Double
    leftPos = ws.Cells(1, 15).Left
    topPos = ws.Cells(3, 1).Top
    w = 180: h = 28

    Dim shp As Shape
    Set shp = ws.Shapes.AddFormControl(Type:=xlButtonControl, _
                                       Left:=leftPos, Top:=topPos, width:=w, Height:=h)
    shp.name = BTN_NAME
    shp.TextFrame.Characters.Text = "Fremsøg rækkehistorik" ' UI-tekst
    shp.OnAction = "'" & ThisWorkbook.name & "'!ShowHistorySearchAdvanced"
End Sub

Public Sub Filters_Save(ByVal lo As ListObject, ByRef filtArr() As Variant)
    Dim i As Long, f As Filter
    ReDim filtArr(1 To lo.ListColumns.Count, 1 To 4)
    If lo.AutoFilter Is Nothing Then Exit Sub
    For i = 1 To lo.ListColumns.Count
        Set f = lo.AutoFilter.Filters(i)
        If Not f Is Nothing Then
            filtArr(i, 1) = f.On
            If f.On Then
                filtArr(i, 2) = f.Criteria1
                filtArr(i, 3) = f.Operator
                On Error Resume Next
                filtArr(i, 4) = f.Criteria2
                On Error GoTo 0
            End If
        End If
    Next i
End Sub

Public Sub Filters_Restore(ByVal lo As ListObject, ByRef filtArr() As Variant)
    Dim i As Long, op As Long, c1 As Variant, c2 As Variant
    If (Not lo.AutoFilter Is Nothing) And Not IsEmpty(filtArr) Then
        On Error Resume Next
        If lo.Parent.FilterMode Then lo.Parent.ShowAllData
        On Error GoTo 0

        For i = 1 To lo.ListColumns.Count
            If filtArr(i, 1) = True Then
                c1 = filtArr(i, 2)
                op = 0: If Not IsEmpty(filtArr(i, 3)) Then op = CLng(filtArr(i, 3))
                c2 = filtArr(i, 4)

                If op = 0 Or IsEmpty(c2) Then
                    lo.Range.AutoFilter Field:=i, Criteria1:=c1, Operator:=xlAnd
                Else
                    lo.Range.AutoFilter Field:=i, Criteria1:=c1, Operator:=op, Criteria2:=c2
                End If
            End If
        Next i
    End If
End Sub


