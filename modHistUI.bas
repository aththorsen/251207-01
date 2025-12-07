Attribute VB_Name = "modHistUI"
Option Explicit

' Farver fastholdes her; denne fil migrerer hårdkodede navne til modConstants.

Public Sub SetupHistorikDesign()

    Dim ws As Worksheet: Set ws = GetOrCreateSheet(SHEET_HISTORIK)    ' [Konstant] brug SHEET_HISTORIK i stedet for "Historik"
    Dim lo As ListObject: Set lo = EnsureHistoryTable()
    EnsureHistorySheet
    StyleHistorikSheet ws, lo
End Sub

Public Sub StyleHistorikSheet(ByVal ws As Worksheet, ByVal lo As ListObject)
    On Error GoTo EH
    Application.ScreenUpdating = False
    If ws Is Nothing Or lo Is Nothing Then GoTo CleanExit
    
    ' Baggrund + titelområde centraliseret
    modUIStyle.PaintSheet ws, lo, CLR_SHEET_BG
    modUIStyle.SetTitleArea ws, SHEET_HISTORIK, HEADER_ROW, lo.HeaderRowRange.Columns.Count

    ' 3) Headerformat
    modUIStyle.StyleHeader lo
    
    ' (1) Slå wrap fra for hele headeren
    lo.HeaderRowRange.WrapText = False
    
    ' sæt subscript for g_[inf] og g_[sup]
    modUIStyle.SetHeaderSubscript lo, COL_VAEGT_GINF, "inf"
    modUIStyle.SetHeaderSubscript lo, COL_VAEGT_GSUP, "sup"
    
    ' Slå wrap til for ginf og gsup
    modUIStyle.SetHeaderWrapFor lo, Array(COL_VAEGT_GINF, COL_VAEGT_GSUP), True

    ' (3) Fastlås header-rækkehøjden EFTER subscript mv.
    lo.HeaderRowRange.EntireRow.RowHeight = 24   ' (~40 px i din opsætning)

    ' 4) Kolonnebredder (efter navn)
    modUIStyle.SetColumnWidthByHeader lo, COL_H_TID, 16              ' Tid
    modUIStyle.SetColumnWidthByHeader lo, COL_H_INITIALER, 10        ' Initialer
    modUIStyle.SetColumnWidthByHeader lo, COL_H_HANDLING, 18         ' Handling
    modUIStyle.SetColumnWidthByHeader lo, COL_H_KOMMENTAR, 45        ' Kommentar
    modUIStyle.SetColumnWidthByHeader lo, COL_KONSTRUKTIONSDEL, 40   ' Konstruktionsdel
    modUIStyle.SetColumnWidthByHeader lo, COL_LASTTYPE, 16           ' Lasttype
    modUIStyle.SetColumnWidthByHeader lo, COL_VAEGT_GINF, 14         ' Vægt, ginf
    modUIStyle.SetColumnWidthByHeader lo, COL_VAEGT_GSUP, 14         ' Vægt, gsup
    modUIStyle.SetColumnWidthByHeader lo, COL_KILDE, 52              ' Kilde
    modUIStyle.SetColumnWidthByHeader lo, COL_TAGS, 52               ' Tags

    ' 5) Dataformat (kolonne-scope) – venstre/indrykning, wrap mv.
    modUIStyle.ApplyBodyColumnStyle lo, COL_H_HANDLING, xlLeft, 2, True
    modUIStyle.ApplyBodyColumnStyle lo, COL_H_KOMMENTAR, xlLeft, 2, True
    modUIStyle.ApplyBodyColumnStyle lo, COL_KONSTRUKTIONSDEL, xlLeft, 2, False
    modUIStyle.ApplyBodyColumnStyle lo, COL_LASTTYPE, xlCenter, 0, True
    modUIStyle.ApplyBodyColumnStyle lo, COL_VAEGT_GINF, xlCenter, 0, True
    modUIStyle.ApplyBodyColumnStyle lo, COL_VAEGT_GSUP, xlCenter, 0, True
    modUIStyle.ApplyBodyColumnStyle lo, COL_KILDE, xlLeft, 2, True
    modUIStyle.ApplyBodyColumnStyle lo, COL_TAGS, xlLeft, 2, True

    ' 6) Kanter – neutraliser tabelstil og læg egne
    modUIStyle.ApplyTableBorders lo, CLR_TBL_BORDER

    ' Skjul filter-håndtag for udvalgte kolonner med konstanter (central helper)
    modUIStyle.HideDropDownsByHeaders lo, Array( _
        COL_H_KOMMENTAR, COL_LASTTYPE, COL_VAEGT_GINF, COL_VAEGT_GSUP, COL_KILDE, COL_TAGS _
    )

    ' 7) Freeze panes under header
    modUIStyle.FreezeBelowHeader ws, HEADER_ROW

    ' 8) Datarækker: lad Excel selv tilpasse højden (men med minimumshøjde), så wrap vises korrekt
    modUIStyle.EnsureBodyRowsMinHeight lo, 24


CleanExit:
    Application.ScreenUpdating = True
    Exit Sub
EH:
    Application.ScreenUpdating = True
    MsgBox "Styling af Historik mislykkedes: " & Err.Description, vbExclamation
End Sub

