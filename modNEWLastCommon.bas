Attribute VB_Name = "modNEWLastCommon"
Option Explicit

'===========================================================
' modLastCommon
' Fælles typer og helper-funktioner for Lastbibliotek-
' subsystemet.
' Her samler vi alt, der bruges af flere moduler:
'   - TKonstrRow
'   - GetSymbol
'   - NzCell / SetCell / FindRowByKey
'   - NormalizeKey
'===========================================================

Public Type TKonstrRow
    Konstruktionsdel As String
    Lasttype As String
    ginf As Double
    gsup As Double
    Kilde As String
    Tags As String
End Type

Public Function GetSymbol(ByVal code As Long) As String
    GetSymbol = ChrW(code)
End Function

Public Function NzCell(lr As ListRow, ByVal header As String) As String
    Dim lo As ListObject: Set lo = lr.Parent
    Dim ix As Long: ix = GetColIndex(lo, header)
    If ix = 0 Then Exit Function
    NzCell = CStr(lr.Range.Cells(1, ix).Value)
End Function

Public Sub SetCell(lr As ListRow, ByVal header As String, ByVal v As Variant)
    Dim lo As ListObject: Set lo = lr.Parent
    Dim ix As Long: ix = GetColIndex(lo, header)
    If ix = 0 Then Exit Sub
    lr.Range.Cells(1, ix).Value = v
End Sub

Public Function FindRowByKey(lo As ListObject, ByVal keyHeader As String, ByVal keyValue As String) As ListRow
    Dim lr As ListRow, ix As Long
    ix = GetColIndex(lo, keyHeader)
    If ix = 0 Then Exit Function

    For Each lr In lo.ListRows
        If StrComp(CStr(lr.Range.Cells(1, ix).Value), keyValue, vbBinaryCompare) = 0 Then
            Set FindRowByKey = lr
            Exit Function
        End If
    Next
End Function

Public Function NormalizeKey(ByVal s As String) As String
    Dim t As String
    t = Replace$(CStr(s), ChrW(160), " ")
    On Error Resume Next
    t = WorksheetFunction.Trim(t)
    On Error GoTo 0
    NormalizeKey = LCase$(t)
End Function



