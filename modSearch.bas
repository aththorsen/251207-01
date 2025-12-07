Attribute VB_Name = "modSearch"
Option Explicit

' =====================  modSearch  =====================
' Normalisering, tokenisering, match og søgning med scoring.
' - Case-insensitiv
' - Diakritik-foldning (æ->ae, ø->oe, å->aa + almindelige accenter)
' - Ensret punktuation/whitespace
' - Slå bogstav+tal-klumper sammen (fx "C 18", "C-18" -> "C18")
' - Ord-rækkefølge uafhængig (AND pr. token)
' - Prefix + (valgfrit) infix
' - Fuzzy (Levenshtein) inkl. lille transponerings-heuristik

' ---------- Modul-lokale konstanter (samler "magiske" værdier) ----------
Private Const SEARCH_SEPARATORS As String = "-_/\,.;:()[]{}"      ' tegn der normaliseres til mellemrum
Private Const REGEX_JOIN_LETTER_NUMBER As String = "([A-Za-z])\s*[-_ ]?\s*(\d+)"  ' "C 18" / "C-18" -> "C18"

' Scoringsvægte (uændret adfærd, blot centraliseret)
Private Const SCORE_EXACT As Long = 100           ' eksakt match
Private Const SCORE_PREFIX As Long = 70           ' prefix-match
Private Const SCORE_INFIX As Long = 40            ' infix/substring (valgfri)
Private Const SCORE_FUZZY_BASE As Long = 60       ' fuzzy baseline (minus step pr. distance)
Private Const SCORE_FUZZY_STEP As Long = 10       ' fratrækkes pr. Levenshtein-distance
Private Const VERY_LOW As Long = -32768           ' initial lav score pr. token

' Standardindstillinger for søgning (bruges i Search_InitOptionalSettings)
Private Const DEFAULT_MAX_FUZZY_PER_TOKEN As Long = 2
Private Const DEFAULT_PREFIX_MIN_LEN As Long = 2
Private Const DEFAULT_MIN_TOKEN_LEN_FOR_FUZZY As Long = 4
Private Const DEFAULT_INFIX_MIN_LEN As Long = 3

' ---------- Offentlige indstillinger ----------
Public Search_EnableInfix As Boolean
Public Search_MaxFuzzyPerToken As Long ' fallback-cap; beregnes dynamisk per token, men capper
Public Search_PrefixMinLen As Long      ' undgå prefix-match på ultrakorte tokens (støj)
Public Search_MinTokenLenForFuzzy As Long
Public Search_InfixMinLen As Long

Public Sub Search_InitOptionalSettings()
    ' Sæt modulstandarder (samlet ét sted)
    Search_EnableInfix = False
    Search_MaxFuzzyPerToken = DEFAULT_MAX_FUZZY_PER_TOKEN
    Search_PrefixMinLen = DEFAULT_PREFIX_MIN_LEN
    Search_MinTokenLenForFuzzy = DEFAULT_MIN_TOKEN_LEN_FOR_FUZZY
    Search_InfixMinLen = DEFAULT_INFIX_MIN_LEN
End Sub

' ---------- API ----------
' items: 1-dim Variant array (fx fra Range.Value, Application.Transpose, eller Collection->Array)
' returnerer: 2D Variant: [row, col] = (Index, Score, OriginalText)
Public Function SearchList(ByVal query As String, ByVal items As Variant) As Variant
    If IsEmpty(Search_EnableInfix) Then Search_InitOptionalSettings

    Dim qNorm As String: qNorm = Normalize(query)
    If Len(qNorm) = 0 Then
        SearchList = Empty
        Exit Function
    End If

    Dim qTokens() As String: qTokens = Tokens(qNorm)
    If UBound(qTokens) < 0 Then
        SearchList = Empty
        Exit Function
    End If

    Dim i As Long, n As Long: n = GetUpperBound1D(items)
    Dim results() As Variant
    ReDim results(1 To n, 1 To 3) ' (Index, Score, Original)

    Dim resCount As Long: resCount = 0
    Dim cand As String, candNorm As String, candTokens() As String
    Dim score As Long, matched As Boolean

    For i = LBound(items) To UBound(items)
        cand = CStr(items(i))
        candNorm = Normalize(cand)
        candTokens = Tokens(candNorm)

        matched = False
        score = 0
        If UBound(candTokens) >= 0 Then
            matched = MatchAndScore(qTokens, candTokens, score)
        End If

        If matched Then
            resCount = resCount + 1
            results(resCount, 1) = i                       ' Index i items
            results(resCount, 2) = score
            results(resCount, 3) = cand
        End If
    Next

    If resCount = 0 Then
        SearchList = Empty
        Exit Function
    End If

    ' Trim og sortér efter score (desc), sekundært efter længde (asc)
    Dim outArr() As Variant
    ReDim outArr(1 To resCount, 1 To 3)

    For i = 1 To resCount
        outArr(i, 1) = results(i, 1)
        outArr(i, 2) = results(i, 2)
        outArr(i, 3) = results(i, 3)
    Next

    QuickSortResults outArr, 1, resCount
    SearchList = outArr
End Function

' ---------- Match & scoring ----------
' Returnerer True hvis ALLE qTokens findes i candTokens via eksakt/prefix/fuzzy/(infix)
' score akkumuleres pr. token med vægte
Private Function MatchAndScore(ByRef qTokens() As String, ByRef candTokens() As String, ByRef totalScore As Long) As Boolean
    Dim foundCount As Long: foundCount = 0
    Dim q As Variant, c As Variant
    Dim tokenFound As Boolean, bestThis As Long

    totalScore = 0

    For Each q In qTokens
        tokenFound = False
        bestThis = VERY_LOW ' init for "bedste score for dette token"

        ' 1) Direkte token-eksakt match
        For Each c In candTokens
            If q = c Then
                tokenFound = True
                bestThis = MaxLng(bestThis, SCORE_EXACT)
            End If
        Next c

        ' 2) Prefix (hvis ikke fundet, og q er ikke for kort)
        If (Not tokenFound) And (Len(q) >= Search_PrefixMinLen) Then
            For Each c In candTokens
                If Left$(c, Len(q)) = q Then
                    tokenFound = True
                    bestThis = MaxLng(bestThis, SCORE_PREFIX)
                End If
            Next c
        End If

        ' 3) Fuzzy (hvis stadig ikke fundet)
        If Not tokenFound Then
            Dim maxDist As Long
            maxDist = FuzzyThreshold(Len(q))
            Dim d As Long
            For Each c In candTokens
                d = LevenshteinFast(q, c)
                If d <= maxDist Then
                    ' Lille “transponerings”-bonus: hvis d=2 og er ren adjacent swap -> treat som 1
                    If d = 2 And IsAdjacentTransposition(q, c) Then d = 1
                    tokenFound = True
                    ' Jo mindre distance, jo højere score
                    bestThis = MaxLng(bestThis, SCORE_FUZZY_BASE - (d * SCORE_FUZZY_STEP))
                End If
            Next c
        End If

        ' 4) (Valgfri) Infix/substring til allersidst
        If (Not tokenFound) And Search_EnableInfix And (Len(q) >= Search_InfixMinLen) Then
            For Each c In candTokens
                If InStr(1, c, q, vbBinaryCompare) > 0 Then
                    tokenFound = True
                    bestThis = MaxLng(bestThis, SCORE_INFIX)
                End If
            Next c
        End If

        If tokenFound Then
            foundCount = foundCount + 1
            totalScore = totalScore + bestThis
        Else
            MatchAndScore = False
            Exit Function ' AND-logik: ét token fejler -> ingen match
        End If
    Next q

    MatchAndScore = (foundCount = UBound(qTokens) + 1)
End Function

Private Function FuzzyThreshold(ByVal L As Long) As Long
    ' Dynamisk tærskel pr. token
    ' 1 fejl for 4–7 tegn, 2 fejl for 8+; max cap fra settings
    Dim t As Long
    If L < Search_MinTokenLenForFuzzy Then
        t = 0
    ElseIf L < 8 Then
        t = 1
    Else
        t = 2
    End If
    If t > Search_MaxFuzzyPerToken Then t = Search_MaxFuzzyPerToken
    FuzzyThreshold = t
End Function

' ---------- Normalisering ----------
Public Function Normalize(ByVal s As String) As String
    s = LCase$(Trim$(s))
    If s = "" Then Normalize = "": Exit Function

    ' Unicode/diakritik foldning (basis)
    s = FoldAccentsBasic(s)

    ' Dansk special: æ->ae, ø->oe, å->aa
    s = Replace(s, "æ", "ae")
    s = Replace(s, "ø", "oe")
    s = Replace(s, "å", "aa")

    ' Erstat visse tegn med mellemrum (tegnsæt samlet i konstant)
    s = ReplaceCharsWithSpace(s, SEARCH_SEPARATORS)

    ' Kollapsér whitespace
    s = CollapseSpaces(s)

    ' Saml bogstav + tal (C 18 / C-18 / C_18 -> C18)
    s = JoinLetterNumber(s)

    ' Final: kollapsér igen (hvis join gav ekstra spaces)
    s = CollapseSpaces(s)
    Normalize = s
End Function

Private Function Tokens(ByVal s As String) As String()
    Dim arr() As String
    If Len(s) = 0 Then
        ReDim arr(-1 To -1)
        Tokens = arr
        Exit Function
    End If
    arr = Split(s, " ")
    ' Fjern tomme tokens
    Dim tmp() As String, i As Long, k As Long
    ReDim tmp(0 To UBound(arr))
    For i = LBound(arr) To UBound(arr)
        If Len(arr(i)) > 0 Then
            tmp(k) = arr(i)
            k = k + 1
        End If
    Next
    If k = 0 Then
        ReDim arr(-1 To -1)
        Tokens = arr
    Else
        ReDim Preserve tmp(0 To k - 1)
        Tokens = tmp
    End If
End Function

Private Function ReplaceCharsWithSpace(ByVal s As String, ByVal chars As String) As String
    Dim i As Long
    For i = 1 To Len(chars)
        s = Replace(s, Mid$(chars, i, 1), " ")
    Next
    ReplaceCharsWithSpace = s
End Function

Private Function CollapseSpaces(ByVal s As String) As String
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    CollapseSpaces = Trim$(s)
End Function

' Brug regex til at fjerne separatorer mellem bogstav+tal
Private Function JoinLetterNumber(ByVal s As String) As String
    On Error GoTo Fallback
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.IgnoreCase = True
    re.Pattern = REGEX_JOIN_LETTER_NUMBER      ' samlet i konstant
    JoinLetterNumber = re.Replace(s, "$1$2")
    Exit Function
Fallback:
    ' Fallback uden regex (best-effort)
    JoinLetterNumber = Replace(Replace(Replace(s, "- ", ""), "_ ", ""), " ", "")
End Function

' Basal accent-foldning for typiske vokaler (ikke 100% dækkende – god i praksis)
Private Function FoldAccentsBasic(ByVal s As String) As String
    Dim src As Variant, dst As Variant, i As Long
    src = Array("á", "à", "ä", "â", "ã", "å", _
                "é", "è", "ë", "ê", _
                "í", "ì", "ï", "î", _
                "ó", "ò", "ö", "ô", "õ", _
                "ú", "ù", "ü", "û", _
                "ç", "ñ", "ý", "ÿ")
    dst = Array("a", "a", "a", "a", "a", "a", _
                "e", "e", "e", "e", _
                "i", "i", "i", "i", _
                "o", "o", "o", "o", "o", _
                "u", "u", "u", "u", _
                "c", "n", "y", "y")
    For i = LBound(src) To UBound(src)
        s = Replace(s, src(i), dst(i))
    Next
    FoldAccentsBasic = s
End Function

' ---------- Levenshtein (hurtig) ----------
Private Function LevenshteinFast(ByVal s As String, ByVal t As String) As Long
    Dim n As Long, m As Long
    n = Len(s): m = Len(t)
    If n = 0 Then LevenshteinFast = m: Exit Function
    If m = 0 Then LevenshteinFast = n: Exit Function

    Dim v0() As Long, v1() As Long
    ReDim v0(0 To m)
    ReDim v1(0 To m)

    Dim i As Long, j As Long, cost As Long
    For j = 0 To m: v0(j) = j: Next

    For i = 1 To n
        v1(0) = i
        For j = 1 To m
            cost = IIf(Mid$(s, i, 1) = Mid$(t, j, 1), 0, 1)
            v1(j) = Min3( _
                v1(j - 1) + 1, _
                v0(j) + 1, _
                v0(j - 1) + cost _
            )
        Next
        For j = 0 To m: v0(j) = v1(j): Next
    Next

    LevenshteinFast = v1(m)
End Function

Private Function IsAdjacentTransposition(ByVal A As String, ByVal b As String) As Boolean
    ' True hvis b kan fås ved at bytte to nabo-tegn i a (eller omvendt)
    Dim i As Long
    If Len(A) <> Len(b) Then Exit Function
    For i = 1 To Len(A) - 1
        If Mid$(A, i, 1) <> Mid$(b, i, 1) Then
            If Mid$(A, i, 1) = Mid$(b, i + 1, 1) And Mid$(A, i + 1, 1) = Mid$(b, i, 1) Then
                If Mid$(A, i + 2) = Mid$(b, i + 2) Then
                    IsAdjacentTransposition = True
                End If
            End If
            Exit Function
        End If
    Next
End Function

' ---------- Hjælpere ----------
Private Function Min3(ByVal A As Long, ByVal b As Long, ByVal c As Long) As Long
    Dim m As Long: m = A
    If b < m Then m = b
    If c < m Then m = c
    Min3 = m
End Function

Private Function MaxLng(ByVal A As Long, ByVal b As Long) As Long
    If A > b Then MaxLng = A Else MaxLng = b
End Function

Private Sub QuickSortResults(ByRef A() As Variant, ByVal lo As Long, ByVal hi As Long)
    ' Sorter desc på Score (kolonne 2), sekundært asc på længde(Original) (kolonne 3)
    Dim i As Long, j As Long
    i = lo: j = hi
    Dim p As Variant: p = A((lo + hi) \ 2, 2)
    Do While i <= j
        Do While (A(i, 2) > p) Or (A(i, 2) = p And Len(CStr(A(i, 3))) < Len(CStr(A((lo + hi) \ 2, 3))))
            i = i + 1
            If i > hi Then Exit Do
        Loop
        Do While (A(j, 2) < p) Or (A(j, 2) = p And Len(CStr(A(j, 3))) > Len(CStr(A((lo + hi) \ 2, 3))))
            j = j - 1
            If j < lo Then Exit Do
        Loop
        If i <= j Then
            Dim t1 As Variant, t2 As Variant, t3 As Variant
            t1 = A(i, 1): t2 = A(i, 2): t3 = A(i, 3)
            A(i, 1) = A(j, 1): A(i, 2) = A(j, 2): A(i, 3) = A(j, 3)
            A(j, 1) = t1: A(j, 2) = t2: A(j, 3) = t3
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then QuickSortResults A, lo, j
    If i < hi Then QuickSortResults A, i, hi
End Sub

Private Function GetUpperBound1D(ByVal v As Variant) As Long
    GetUpperBound1D = UBound(v)
End Function
