Attribute VB_Name = "modLastUI"
Option Explicit

'=============================  modLastUI  =============================
' Kosmetisk styling for arket "Lastbibliotek"
' - Ændrer ikke data, kolonnenavne eller funktionalitet.
' - Forventer at ListObject tblLastbibliotek allerede er oprettet.
' - Beholder eksisterende knapnavne og makro-tilknytning.
' - Opretter IKKE knapper; den styler/positionerer kun eksisterende.

' ======= Farver =======
' Farver defineres i modConstants

' ======= Mål =======
Private Const PX_TO_PT As Double = 0.75
Private Const CM_TO_PT As Double = 28.3464566929
Private Const BTN_W_CM As Double = 6.4
Private Const BTN_H_CM As Double = 1.25

Public Sub StyleLastbibliotekSheet(ByVal ws As Worksheet, ByVal lo As ListObject)
    On Error GoTo EH
    Application.ScreenUpdating = False

    If ws Is Nothing Then GoTo CleanExit
    If lo Is Nothing Then GoTo CleanExit
        If StrComp(lo.name, TABLE_LASTBIBLIOTEK, vbTextCompare) <> 0 Then GoTo CleanExit

    ' 1) Global stil + Rækkehøjder & titel
    modUIStyle.PaintSheet ws, lo, CLR_SHEET_BG
    modUIStyle.SetTitleArea ws, SHEET_LASTBIBLIOTEK, HEADER_ROW, lo.HeaderRowRange.Columns.Count
    modUIStyle.StyleHeader lo

    ' 3) Kolonnebredder (navne-baseret)
    modUIStyle.SetColumnWidthByHeader lo, COL_KONTROL, 6.7
    modUIStyle.SetColumnWidthByHeader lo, COL_SLET, 6.7
    modUIStyle.SetColumnWidthByHeader lo, COL_REDIGER, 6.7
    modUIStyle.SetColumnWidthByHeader lo, COL_HISTORIK, 6.7

    modUIStyle.SetColumnWidthByHeader lo, COL_KONSTRUKTIONSDEL, 47

    modUIStyle.SetColumnWidthByHeader lo, COL_LASTTYPE, 14
    modUIStyle.SetColumnWidthByHeader lo, COL_VAEGT_GINF, 14
    modUIStyle.SetColumnWidthByHeader lo, COL_VAEGT_GSUP, 14

    modUIStyle.SetColumnWidthByHeader lo, COL_KILDE, 39
    modUIStyle.SetColumnWidthByHeader lo, COL_TAGS, 39

    modUIStyle.SetColumnWidthByHeader lo, COL_OPRETTET, 21
    modUIStyle.SetColumnWidthByHeader lo, COL_KONTROLLERET, 21
    modUIStyle.SetColumnWidthByHeader lo, COL_STATUS, 21
    modUIStyle.SetColumnWidthByHeader lo, COL_SENEST_AENDRET, 21

    
    ' sæt subscript for g_[inf] og g_[sup]
    modUIStyle.SetHeaderSubscript lo, COL_VAEGT_GINF, "inf"
    modUIStyle.SetHeaderSubscript lo, COL_VAEGT_GSUP, "sup"
    
    ' Slå wrap til for ginf og gsup
    modUIStyle.SetHeaderWrapFor lo, Array(COL_VAEGT_GINF, COL_VAEGT_GSUP), True

    ' 5) Dataformat (kun visuel)
    If Not lo.DataBodyRange Is Nothing Then
        ' vertikel centrering af alt indhold som standard:
        lo.DataBodyRange.VerticalAlignment = xlCenter
        ' Generelt: via kolonnehelpers: lad DataBodyRange være hvid og ikke-fed:
        modUIStyle.ApplyBodyColumnStyle lo, COL_KONSTRUKTIONSDEL, xlLeft, 2, False, True   ' Bold=True for KD
        modUIStyle.ApplyBodyColumnStyle lo, COL_KILDE, xlLeft, 2, True
        modUIStyle.ApplyBodyColumnStyle lo, COL_TAGS, xlLeft, 2, True
        
       ' Standardtal i G:H – navnebaseret + centralt format
        Dim lcG As ListColumn, lcH As ListColumn
        On Error Resume Next
        Set lcG = lo.ListColumns(COL_VAEGT_GINF)
        Set lcH = lo.ListColumns(COL_VAEGT_GSUP)
        On Error GoTo 0
        If Not lcG Is Nothing Then
            If Not lcG.DataBodyRange Is Nothing Then lcG.DataBodyRange.NumberFormatLocal = FMT_DECIMAL_DEFAULT
        End If
        If Not lcH Is Nothing Then
            If Not lcH.DataBodyRange Is Nothing Then lcH.DataBodyRange.NumberFormatLocal = FMT_DECIMAL_DEFAULT
        End If
    End If
    
    ' 6) Knapper – style/positionér kun, opret ikke
    StyleAndPositionButtons ws

    ' 7) Kanter – neutraliser tabelstil og læg egne
    modUIStyle.ApplyTableBorders lo, CLR_TBL_BORDER

    ' 8) Freeze panes under header
    modUIStyle.FreezeBelowHeader ws, HEADER_ROW

    ' 9) Betingede talformater G:H baseret på F
    modUIStyle.ApplyNumberFormatsByLasttype lo, COL_LASTTYPE, COL_VAEGT_GINF, COL_VAEGT_GSUP

    ' 10) Skjul filter-håndtag for udvalgte kolonner (central helper herunder)
    modUIStyle.HideDropDownsByHeaders lo, Array( _
        COL_KONTROL, COL_SLET, COL_REDIGER, COL_HISTORIK, _
        COL_LASTTYPE, COL_VAEGT_GINF, COL_VAEGT_GSUP, COL_KILDE, COL_TAGS _
    )

CleanExit:
    Application.ScreenUpdating = True
    Exit Sub
EH:
    Application.ScreenUpdating = True
    MsgBox "Styling af Lastbibliotek mislykkedes: " & Err.Description, vbExclamation
End Sub

' Style/positionér eksisterende knapper. Opretter ikke nye.
Private Sub StyleAndPositionButtons(ByVal ws As Worksheet)
    Dim btnW As Double: btnW = BTN_W_CM * CM_TO_PT
    Dim btnH As Double: btnH = BTN_H_CM * CM_TO_PT
    Dim gapPx As Double: gapPx = 25
    Dim gapPt As Double: gapPt = gapPx * PX_TO_PT

    Dim topR4 As Double: topR4 = ws.rows(4).Top
    Dim leftColA As Double: leftColA = ws.Columns("A").Left

    Dim btn1Left As Double: btn1Left = leftColA + gapPt
    Dim btn2Left As Double: btn2Left = btn1Left + btnW + gapPt

    ' Knap 1 (navn fra konstanter; tekst er UI-tekst)
    StyleOneButton ws, _
        "btnOpretKonstruktionsdel", _
        "Ny konstruktionsdel...", _
        btn1Left, topR4, btnW, btnH

    ' Knap 2
    StyleOneButton ws, _
        "btnFremsogHistorik", _
        "Fremsøg rækkehistorik", _
        btn2Left, topR4, btnW, btnH
End Sub

    ' Forsøger først som Shape (AddFormControl laver Shapes), derefter som Button-objekt
    Private Sub StyleOneButton(ByVal ws As Worksheet, ByVal name As String, ByVal caption As String, _
                           ByVal leftPos As Double, ByVal topPos As Double, _
                           ByVal widthPts As Double, ByVal heightPts As Double)
    On Error Resume Next
    Dim sh As Shape
    Set sh = ws.Shapes(name)
    On Error GoTo 0

    If Not sh Is Nothing Then
        With sh
            .Left = leftPos
            .Top = topPos
            .width = widthPts
            .Height = heightPts
            ' Tekst + font (for form-controls via Shapes)
            On Error Resume Next
            .TextFrame.Characters.Text = caption
            With .TextFrame.Characters.Font
                .name = "Arial Narrow"
                .Size = 14
                .Bold = True
            End With
            On Error GoTo 0
        End With
        Exit Sub
    End If

    ' Alternativt: som Button-objekt
    Dim b As Button
    On Error Resume Next
    Set b = ws.Buttons(name)
    On Error GoTo 0
    If Not b Is Nothing Then
        With b
            .Left = leftPos
            .Top = topPos
            .width = widthPts
            .Height = heightPts
            .Characters.Text = caption
            With .Font
                .name = "Arial Narrow"
                .Size = 14
                .Bold = True
            End With
            On Error Resume Next
            .HorizontalAlignment = xlCenter
            On Error GoTo 0
        End With
    End If
End Sub
