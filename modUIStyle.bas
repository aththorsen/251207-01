Attribute VB_Name = "modUIStyle"
Option Explicit

' ------------------------------------------------------------------------------------------------
'
' OBS:
' Det ønskes, at kolonnebredder også sættes i dette modul, f.eks.:
'
'    ' Kolonnebredder (efter navn)
'    modUIStyle.SetColumnWidthByHeader lo, COL_H_TID, 16              ' Tid
'    modUIStyle.SetColumnWidthByHeader lo, COL_H_INITIALER, 10        ' Initialer
'    modUIStyle.SetColumnWidthByHeader lo, COL_H_HANDLING, 18         ' Handling
'    modUIStyle.SetColumnWidthByHeader lo, COL_H_KOMMENTAR, 45        ' Kommentar
'    modUIStyle.SetColumnWidthByHeader lo, COL_KONSTRUKTIONSDEL, 40   ' Konstruktionsdel
'    modUIStyle.SetColumnWidthByHeader lo, COL_LASTTYPE, 16           ' Lasttype
'    modUIStyle.SetColumnWidthByHeader lo, COL_VAEGT_GINF, 14         ' Vægt, ginf
'    modUIStyle.SetColumnWidthByHeader lo, COL_VAEGT_GSUP, 14         ' Vægt, gsup
'    modUIStyle.SetColumnWidthByHeader lo, COL_KILDE, 52              ' Kilde
'    modUIStyle.SetColumnWidthByHeader lo, COL_TAGS, 52               ' Tags
'
' ------------------------------------------------------------------------------------------------
'
'
'KODEN BEGYNDER HERUNDER:

' Minimal helperpakke til trinvis centralisering (Skridt 1-4)
' Afhænger af modConstants (farver) og modUtils.GetColIndex (kun i de senere skridt)

Public Sub SetHeaderSubscript(ByVal lo As ListObject, ByVal headerName As String, ByVal needle As String)
    On Error Resume Next
    Dim lc As ListColumn: Set lc = lo.ListColumns(headerName)
    On Error GoTo 0
    If lc Is Nothing Then Exit Sub

    Dim hdr As Range: Set hdr = lc.Range.Cells(1, 1)
    Dim txt As String: txt = CStr(hdr.Value2)
    If Len(txt) = 0 Then Exit Sub

    Dim p As Long: p = InStr(1, txt, needle, vbTextCompare)
    If p > 0 Then hdr.Characters(Start:=p, Length:=Len(needle)).Font.Subscript = True
End Sub

Public Sub SetHeaderWrapFor(ByVal lo As ListObject, ByVal headers As Variant, ByVal wrap As Boolean)
    If IsEmpty(headers) Then Exit Sub
    Dim i As Long, h As String
    For i = LBound(headers) To UBound(headers)
        h = CStr(headers(i))
        On Error Resume Next
        Dim lc As ListColumn: Set lc = lo.ListColumns(h)
        On Error GoTo 0
        If Not lc Is Nothing Then lc.Range.Cells(1, 1).WrapText = wrap
    Next i
End Sub

Public Sub ApplyTableBorders(ByVal lo As ListObject, ByVal borderColor As Long)
    If lo Is Nothing Then Exit Sub

    On Error Resume Next
    lo.ShowTableStyleColumnStripes = False
    lo.ShowTableStyleRowStripes = False
    lo.TableStyle = ""
    If Err.Number <> 0 Then
        Err.Clear
        lo.TableStyle = "TableStyleLight1"
    End If
    On Error GoTo 0

    lo.Range.Borders.LineStyle = xlNone

    With lo.Range.Borders(xlEdgeLeft):   .LineStyle = xlContinuous: .Color = borderColor: .Weight = xlThin: End With
    With lo.Range.Borders(xlEdgeRight):  .LineStyle = xlContinuous: .Color = borderColor: .Weight = xlThin: End With
    With lo.Range.Borders(xlEdgeTop):    .LineStyle = xlContinuous: .Color = borderColor: .Weight = xlThin: End With
    With lo.Range.Borders(xlEdgeBottom): .LineStyle = xlContinuous: .Color = borderColor: .Weight = xlThin: End With

    If Not lo.HeaderRowRange Is Nothing Then
        With lo.HeaderRowRange.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous: .Color = borderColor: .Weight = xlThin
        End With
    End If

    If Not lo.DataBodyRange Is Nothing Then
        With lo.DataBodyRange.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous: .Color = borderColor: .Weight = xlThin
        End With
    End If
End Sub

Public Sub FreezeBelowHeader(ByVal ws As Worksheet, ByVal headerRow As Long)
    If ws Is Nothing Then Exit Sub
    ws.Activate
    ws.Cells(headerRow + 1, 1).Select
    With ActiveWindow
        .FreezePanes = False
        .SplitRow = headerRow
        .SplitColumn = 0
        .FreezePanes = True
    End With
End Sub
    
Public Sub HideDropDownsByHeaders(ByVal lo As ListObject, ByVal headers As Variant)
    If lo Is Nothing Then Exit Sub
    If IsEmpty(headers) Then Exit Sub
    
    ' kræv en gyldig header-række for at kunne vise/skjule dropdowns
    If lo.HeaderRowRange Is Nothing Then Exit Sub
    
    'slå AutoFilter til “fail-soft”
    On Error Resume Next
    If lo.ShowAutoFilter = False Then lo.ShowAutoFilter = True
    On Error GoTo 0
    
    ' Vis alle håndtag først
    Dim i As Long
    For i = 1 To lo.ListColumns.Count
        On Error Resume Next
        lo.Range.AutoFilter Field:=i, VisibleDropDown:=True
        On Error GoTo 0
    Next i
    
    ' Skjul håndtag for udvalgte
    Dim h As String, ix As Long
    For i = LBound(headers) To UBound(headers)
        h = CStr(headers(i))
        On Error Resume Next
        ix = lo.ListColumns(h).Index
        On Error GoTo 0
        If ix > 0 Then
            On Error Resume Next
            lo.Range.AutoFilter Field:=ix, VisibleDropDown:=False
            On Error GoTo 0
        End If
    Next i
End Sub



' ------------------ Nye helpers (Skridt 7 – baggrund + titel + header-format) ------------------

Public Sub PaintSheet(ByVal ws As Worksheet, ByVal lo As ListObject, ByVal sheetBgColor As Long)
    If ws Is Nothing Then Exit Sub
    ws.Cells.Interior.Pattern = xlSolid
    ws.Cells.Interior.Color = sheetBgColor

    If Not lo Is Nothing Then
        On Error Resume Next
        If Not lo.HeaderRowRange Is Nothing Then lo.HeaderRowRange.Interior.Color = CLR_TBL_HDR
        If Not lo.DataBodyRange Is Nothing Then lo.DataBodyRange.Interior.Color = CLR_WHITE
        On Error GoTo 0
    End If
End Sub

Public Sub SetTitleArea(ByVal ws As Worksheet, ByVal titleText As String, _
                        ByVal headerRow As Long, Optional ByVal headerColCount As Long = -1)
    If ws Is Nothing Then Exit Sub

    Dim lastCol As Long
    If headerColCount > 0 Then
        lastCol = headerColCount
    Else
        ' fallback (N = 14) – kan justeres hvis flere kolonner
        lastCol = 14
    End If

    ' Ryd og farvelæg området over header
    With ws.Range(ws.Cells(1, 1), ws.Cells(headerRow - 1, lastCol))
        .ClearFormats
        .ClearContents
        .Interior.Color = CLR_SHEET_BG
    End With

    ' Typografi + rækkehøjder (matcher eksisterende mønster)
    ws.Cells.Font.name = "Arial Narrow"
    ws.Cells.WrapText = False

    ' Sæt individuelle højder kun hvis de rækker findes
    On Error Resume Next
    ws.rows(1).RowHeight = 9.6
    ws.rows(2).RowHeight = 24
    ws.rows(3).RowHeight = 9.6
    ws.rows(4).RowHeight = 24
    ws.rows(5).RowHeight = 24
    On Error GoTo 0

    ' Titel i A2
    With ws.Cells(2, 1)
        .Value = titleText
        .Font.name = "Arial"
        .Font.Size = 20
        .Font.Bold = True
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
End Sub

Public Sub StyleHeader(ByVal lo As ListObject)
    If lo Is Nothing Then Exit Sub
    If lo.HeaderRowRange Is Nothing Then Exit Sub

    With lo.HeaderRowRange
        .Interior.Color = CLR_TBL_HDR
        .Font.Color = CLR_TBL_HDR_FONT
        .Font.Bold = True
        .Font.Size = 11
        .Font.name = "Arial Narrow"
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
End Sub

Public Sub EnsureHeaderAtRow(ByVal lo As ListObject, ByVal headerRow As Long)
    If lo Is Nothing Then Exit Sub
    If lo.HeaderRowRange Is Nothing Then Exit Sub

    Dim curRow As Long
    curRow = lo.HeaderRowRange.Row

    If curRow < headerRow Then
        lo.Parent.rows(curRow).Resize(headerRow - curRow).Insert
    ElseIf curRow > headerRow Then
        lo.Parent.rows(headerRow).Resize(curRow - headerRow).Delete    ' <--- HOV!!!! - det er faktisk ikke så godt, at den tilpasser ved at slette rækker. Så går der potentielt data tabt. Det bør vi finde en løsning på på et eller andet tidspunkt....
    End If
End Sub

' Apply number formats in Ginf/Gsup based on Lasttype, without adjacency assumptions.
Public Sub ApplyNumberFormatsByLasttype(ByVal lo As ListObject, _
                                        ByVal colLasttypeHeader As String, _
                                        ByVal colGinfHeader As String, _
                                        ByVal colGsupHeader As String)
    If lo Is Nothing Then Exit Sub
    If lo.ListRows.Count = 0 Then Exit Sub

    Dim ixF As Long, ixGinf As Long, ixGsup As Long
    ixF = GetColIndex(lo, colLasttypeHeader)
    ixGinf = GetColIndex(lo, colGinfHeader)
    ixGsup = GetColIndex(lo, colGsupHeader)
    If ixF = 0 Or ixGinf = 0 Or ixGsup = 0 Then Exit Sub

    Dim r As ListRow, fVal As String
    For Each r In lo.ListRows
        fVal = CStr(r.Range.Cells(1, ixF).Value)
        Select Case fVal
            Case LASTTYPE_RUMVAEGT
                r.Range.Cells(1, ixGinf).NumberFormatLocal = FMT_DECIMAL_GINF
                r.Range.Cells(1, ixGsup).NumberFormatLocal = FMT_DECIMAL_GINF
            Case LASTTYPE_FLADEVAEGT
                r.Range.Cells(1, ixGinf).NumberFormatLocal = FMT_DECIMAL_GSUP
                r.Range.Cells(1, ixGsup).NumberFormatLocal = FMT_DECIMAL_GSUP
            Case Else
                r.Range.Cells(1, ixGinf).NumberFormatLocal = FMT_DECIMAL_DEFAULT
                r.Range.Cells(1, ixGsup).NumberFormatLocal = FMT_DECIMAL_DEFAULT
        End Select
    Next r
End Sub


Public Sub EnsureBodyRowsMinHeight(ByVal lo As ListObject, ByVal minHeight As Double)
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub

    ' Lad Excel selv tilpasse rækkehøjden, så wrap vises korrekt
    lo.DataBodyRange.EntireRow.AutoFit

    ' Tving en minimumshøjde igennem
    Dim rw As Range
    For Each rw In lo.DataBodyRange.rows
        If rw.RowHeight < minHeight Then rw.RowHeight = minHeight
    Next rw
End Sub



' Set column width by header (robust against reordering).
Public Sub SetColumnWidthByHeader(ByVal lo As ListObject, ByVal headerName As String, ByVal width As Double)
    If lo Is Nothing Then Exit Sub
    On Error Resume Next
    Dim lc As ListColumn: Set lc = lo.ListColumns(headerName)
    On Error GoTo 0
    If lc Is Nothing Then Exit Sub
    lc.Range.EntireColumn.ColumnWidth = width
End Sub

' Style a body column by header: alignment, indent, wrap, optional bold.
Public Sub ApplyBodyColumnStyle(ByVal lo As ListObject, ByVal headerName As String, _
                                ByVal horizAlign As XlHAlign, ByVal indent As Long, _
                                ByVal doWrap As Boolean, Optional ByVal makeBold As Boolean = False)
    If lo Is Nothing Then Exit Sub
    On Error Resume Next
    Dim lc As ListColumn: Set lc = lo.ListColumns(headerName)
    On Error GoTo 0
    If lc Is Nothing Then Exit Sub
    If lc.DataBodyRange Is Nothing Then Exit Sub

    With lc.DataBodyRange
        .HorizontalAlignment = horizAlign
        If indent > 0 Then .IndentLevel = indent
        .VerticalAlignment = xlCenter
        .Font.Bold = makeBold
        .WrapText = doWrap
        .Interior.Color = CLR_WHITE
    End With
End Sub

