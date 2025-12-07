Attribute VB_Name = "modRowHistUI"
Option Explicit

'=============================  modRowHistUI  =============================
' Kosmetisk styling for arket "Rækkehistorik"
' - Ændrer ikke data eller funktionalitet.
' - Forventer at et ListObject er tilknyttet området (oprettes andetsteds).
'
' NOTE:
'  - Farver er centraliseret i modConstants (CLR_*).
'  - Kolonnenavne er migreret til COL_* konstanter for robusthed.

' Offentlig entry – style "Rækkehistorik"
Public Sub StyleRaekkehistorikSheet(ByVal ws As Worksheet, ByVal lo As ListObject, Optional ByVal titleText As String = "")
    On Error GoTo EH
    If ws Is Nothing Or lo Is Nothing Then Exit Sub
    Application.ScreenUpdating = False
    
    ' Baggrund + titelområde (titleText kan indeholde "Rækkehistorik – <key>")
    modUIStyle.PaintSheet ws, lo, CLR_SHEET_BG
    modUIStyle.SetTitleArea ws, titleText, HEADER_ROW, lo.HeaderRowRange.Columns.Count
    modUIStyle.StyleHeader lo

    ' 3) Sørg for at header ligger i rækken HEADER_ROW
    modUIStyle.EnsureHeaderAtRow lo, HEADER_ROW

    ' 4) Header-styling
    modUIStyle.StyleHeader lo
    
    ' sæt subscript for g_[inf] og g_[sup]
    modUIStyle.SetHeaderSubscript lo, COL_VAEGT_GINF, "inf"
    modUIStyle.SetHeaderSubscript lo, COL_VAEGT_GSUP, "sup"
    
    ' (1) Slå wrap fra for hele headeren
    lo.HeaderRowRange.WrapText = False
    
    ' Slå wrap til for ginf og gsup
    modUIStyle.SetHeaderWrapFor lo, Array(COL_VAEGT_GINF, COL_VAEGT_GSUP), True

    ' Lås header-højde efter subscript/wrap
    lo.HeaderRowRange.EntireRow.RowHeight = 24

    ' 5) Kolonnebredder (navne-baseret; som Historik)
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

    ' 6) Dataformat – venstre/indrykning, wrap mv. (som Historik)
    modUIStyle.ApplyBodyColumnStyle lo, COL_H_HANDLING, xlLeft, 2, True
    modUIStyle.ApplyBodyColumnStyle lo, COL_H_KOMMENTAR, xlLeft, 2, True
    modUIStyle.ApplyBodyColumnStyle lo, COL_KONSTRUKTIONSDEL, xlLeft, 2, False
    modUIStyle.ApplyBodyColumnStyle lo, COL_LASTTYPE, xlCenter, 0, True
    modUIStyle.ApplyBodyColumnStyle lo, COL_VAEGT_GINF, xlCenter, 0, True
    modUIStyle.ApplyBodyColumnStyle lo, COL_VAEGT_GSUP, xlCenter, 0, True
    
    modUIStyle.ApplyBodyColumnStyle lo, COL_KILDE, xlCenter, 0, True
    modUIStyle.ApplyBodyColumnStyle lo, COL_TAGS, xlCenter, 0, True
    
    modUIStyle.ApplyBodyColumnStyle lo, COL_H_TID, xlCenter, 0, False
    modUIStyle.ApplyBodyColumnStyle lo, COL_H_INITIALER, xlCenter, 0, False


    ' 7) Kanter – neutraliser tabelstil og læg egne
    modUIStyle.ApplyTableBorders lo, CLR_TBL_BORDER


    ' 8) Skjul filter-håndtag for bestemte kolonner
    modUIStyle.HideDropDownsByHeaders lo, Array( _
        COL_H_KOMMENTAR, COL_LASTTYPE, COL_VAEGT_GINF, COL_VAEGT_GSUP, COL_KILDE, COL_TAGS _
    )   ' [Konstant]


    ' 9) Freeze panes efter header (A7)
    modUIStyle.FreezeBelowHeader ws, HEADER_ROW

    ' 10) Datarækker: lad Excel selv tilpasse højden (men med minimumshøjde), så wrap vises korrekt
    modUIStyle.EnsureBodyRowsMinHeight lo, 24

CleanExit:
    Application.ScreenUpdating = True
    Exit Sub
EH:
    Application.ScreenUpdating = True
    MsgBox "Styling af Rækkehistorik mislykkedes: " & Err.Description, vbExclamation
End Sub

' ---------- Lokale helpers ----------



