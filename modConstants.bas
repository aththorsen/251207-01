Attribute VB_Name = "modConstants"
Option Explicit

' ============================================================================
'  modConstants
'  Centraliseret samling af konstanter for hele projektet.
'  FORMÅL:
'    - Én sandhedskilde for navne (ark, tabeller, kolonner, status, symboler)
'    - Reducerer "stringly-typed" spredning og fejl ved ændringer.
'    - Understøtter senere lagdeling (Domæne / Data / UI).
'  STRUKTUR:
'    Sektioner: Ark & tabeller, Kolonneoverskrifter, Statusværdier, Symboler,
'               Knapnavne, Validering, Formater, Handlingstyper (historik).
'  BEMÆRK:
'    Bevar gamle konstanter midlertidigt i deres oprindelige modul med NOTE,
'    indtil alle referencer er migreret. Fjern først derefter for at undgå
'    brud undervejs.
' ============================================================================

' --- Ark (worksheet) navne ---
Public Const SHEET_LASTBIBLIOTEK     As String = "Lastbibliotek"
Public Const SHEET_HISTORIK          As String = "Historik"
Public Const SHEET_RAEKKEHISTORIK    As String = "Rækkehistorik"
Public Const SHEET_SLET_CACHE        As String = "SletCache"
Public Const SHEET_OPSLAG_LAST       As String = "Opslag_Last"

' --- Tabel (ListObject) navne ---
Public Const TABLE_LASTBIBLIOTEK     As String = "tblLastbibliotek"
Public Const TABLE_HISTORIK          As String = "tblHistorik"
Public Const TABLE_RAEKKEHISTORIK    As String = "tblRaekkehistorik" ' (oprettes dynamisk)

' --- Lasttype-visningstekster (bruges i validering, lookup og formatering) ---
Public Const LASTTYPE_RUMVAEGT   As String = "Rumvægt [kN/m³]"
Public Const LASTTYPE_FLADEVAEGT As String = "Fladevægt [kN/m²]"

' --- Række med kolonneoverskrifter ---
Public Const HEADER_ROW As Long = 6   ' overskrift-rækken for tabeller placeres i række 6 i deres respektive ark

' --- Kolonneoverskrifter: Lastbibliotek ---
Public Const COL_KONTROL             As String = "Kontrol"
Public Const COL_SLET                As String = "Slet"
Public Const COL_REDIGER             As String = "Rediger"
Public Const COL_HISTORIK            As String = "Historik"
Public Const COL_KONSTRUKTIONSDEL    As String = "Konstruktionsdel"
Public Const COL_LASTTYPE            As String = "Lasttype"
Public Const COL_VAEGT_GINF          As String = "Vægt, ginf"
Public Const COL_VAEGT_GSUP          As String = "Vægt, gsup"
Public Const COL_KILDE               As String = "Kilde"
Public Const COL_TAGS                As String = "Tags"
Public Const COL_OPRETTET            As String = "Oprettet"
Public Const COL_KONTROLLERET        As String = "Kontrolleret"
Public Const COL_STATUS              As String = "Status"
Public Const COL_SENEST_AENDRET      As String = "Senest ændret"

' --- Kolonneoverskrifter: Historik ---
Public Const COL_H_TID               As String = "Tid"
Public Const COL_H_INITIALER         As String = "Initialer"
Public Const COL_H_HANDLING          As String = "Handling"
Public Const COL_H_KOMMENTAR         As String = "Kommentar"
' (Konstruktionsdel, Lasttype, Vægt, ginf, Vægt, gsup, Kilde, Tags genbruges)

' --- Kolonneoverskrifter: SletCache (skjult ark) ---
' NOTE: Vi genbruger de allerede-definerede Lastbibliotek-kolonnekonstanter og definerer derfor kun to nye her
Public Const COL_CACHE_DELETED_AT As String = "DeletedAt"
Public Const COL_CACHE_DELETED_BY As String = "DeletedBy"

' --- Statusværdier ---
Public Const STATUS_MISSING          As String = "Mangler kontrol"
Public Const STATUS_OK               As String = "Kontrolleret"
Public Const STATUS_DELETE_REQUESTED As String = "ANMODES SLETTET"

' --- Historik handlingstyper (kan udvides) ---
Public Const HIST_ACT_OPRETTET       As String = "Oprettet"
Public Const HIST_ACT_REDIGERET      As String = "Redigeret"
Public Const HIST_ACT_SLETTET_ANMOD  As String = "Slettet (anmodet)"
Public Const HIST_ACT_SLETTET_GODK   As String = "Slettet (godkendt)"
Public Const HIST_ACT_SLET_AFVIST    As String = "Sletning afvist"
Public Const HIST_ACT_KONTROLLERET   As String = "Kontrolleret"
Public Const HIST_ACT_KONTROL_FJERNET As String = "Kontrol fjernet"

' --- Symbol (Unicode) koder ---
Public Const SYM_UNCHECK_CODE        As Long = &H2610   ' tick-boks  (    uden flueben     )
Public Const SYM_CHECK_CODE          As Long = &H2611   ' tick-boks  (    med  flueben     )
Public Const SYM_DELETE_CODE         As Long = &H2A09   ' kryds      (  sletningssymbol    )
Public Const SYM_EDIT_CODE           As Long = &H270E   ' blyant     (  redigeringssymbol  )
Public Const SYM_HISTORY_CODE        As Long = &H23F3   ' åben bog   ( rækkehistoriksymbol )

' --- Knapnavne ---
Public Const BTN_OPRET                As String = "btnOpretKonstruktionsdel"
Public Const BTN_FREMSOG_HIST         As String = "btnFremsogHistorik"

' --- Validering (Datavalidering range for Lasttype) ---
Public Const VALID_LASTTYPE_RANGE     As String = "=Opslag_Last!$A$1:$A$2"

' --- Tal- / datoformater (kan centraliseres hvis ens) ---
Public Const FMT_DATOSTAMP            As String = "yyyy-mm-dd hh:mm"
Public Const FMT_DECIMAL_DEFAULT      As String = "0,00"
Public Const FMT_DECIMAL_GINF         As String = "0,00"" kN/m³"""
Public Const FMT_DECIMAL_GSUP         As String = "0,00"" kN/m²"""

' --- Farver (UI/Styling) ---
' Bemærk: Disse var tidligere Private Const i UI-modulerne.
' Vi centraliserer dem som Public Const for at undgå duplikation og sikre ensartethed.
Public Const CLR_SHEET_BG     As Long = &HF2F2F2 ' #F2F2F2 – Arkets baggrund
Public Const CLR_TBL_HDR      As Long = &H808080 ' #808080 – Tabelheader baggrund
Public Const CLR_TBL_HDR_FONT As Long = &HFFFFFF ' #FFFFFF – Tabelheader fontfarve
Public Const CLR_TBL_BORDER   As Long = &HA6A6A6 ' #A6A6A6 – Kantefarve
Public Const CLR_WHITE        As Long = &HFFFFFF ' #FFFFFF – Hvid (dataceller m.m.)

' --- Hjælp: Header-arrays (returneres som Variant for nem .Value tildeling) ---
Public Function LastbibliotekHeaders() As Variant
    LastbibliotekHeaders = Array( _
        COL_KONTROL, COL_SLET, COL_REDIGER, COL_HISTORIK, _
        COL_KONSTRUKTIONSDEL, COL_LASTTYPE, COL_VAEGT_GINF, COL_VAEGT_GSUP, _
        COL_KILDE, COL_TAGS, COL_OPRETTET, COL_KONTROLLERET, COL_STATUS, COL_SENEST_AENDRET _
    )
End Function

Public Function HistorikHeaders() As Variant
    HistorikHeaders = Array( _
        COL_H_TID, COL_H_INITIALER, COL_H_HANDLING, COL_H_KOMMENTAR, _
        COL_KONSTRUKTIONSDEL, COL_LASTTYPE, COL_VAEGT_GINF, COL_VAEGT_GSUP, COL_KILDE, COL_TAGS _
    )
End Function

' --- Hjælp: Symboltekst (indkapsler ChrW) ---
Public Function SymbolUnchecked() As String: SymbolUnchecked = ChrW(SYM_UNCHECK_CODE): End Function
Public Function SymbolChecked() As String: SymbolChecked = ChrW(SYM_CHECK_CODE): End Function
Public Function SymbolDelete() As String: SymbolDelete = ChrW(SYM_DELETE_CODE): End Function
Public Function SymbolEdit() As String: SymbolEdit = ChrW(SYM_EDIT_CODE): End Function
Public Function SymbolHistory() As String: SymbolHistory = ChrW(SYM_HISTORY_CODE): End Function

' Fremtidig udvidelse:
'  - Enum for Status (men status bruges som visningstekst i celler -> behold streng)
'  - Central “Action -> visningstekst” mapping hvis der bliver behov for lokalisering.

