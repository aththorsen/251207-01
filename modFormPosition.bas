Attribute VB_Name = "modFormPosition"
Option Explicit
'=============================  Form-positionering  =============================
#If VBA7 Then
    Private Declare PtrSafe Function GetWindowRect Lib "user32" ( _
        ByVal hWnd As LongPtr, _
        ByRef lpRect As RECT) As Long

    Private Type RECT
        Left   As Long
        Top    As Long
        Right  As Long
        Bottom As Long
    End Type
#Else

    Private Declare PtrSafe Function GetWindowRect Lib "user32" ( _
        ByVal hWnd As Long, _
        ByRef lpRect As RECT) As Long

    Private Type RECT
        Left   As Long
        Top    As Long
        Right  As Long
        Bottom As Long
    End Type
#End If

' Centrer en UserForm over Excel-hovedvinduet (Application.Hwnd).
' Kan kaldes fra en hvilken som helst UserForm: CenterUserFormOnExcelWindow Me
Public Sub CenterUserFormOnExcelWindow(ByVal uf As Object)
    On Error Resume Next

    Dim hApp As LongPtr
#If VBA7 Then
    hApp = Application.hWnd
#Else
    hApp = Application.hWnd
#End If
    If hApp = 0 Then Exit Sub

    Dim rc As RECT
    If GetWindowRect(hApp, rc) = 0 Then Exit Sub

    ' Excel-vinduets midtpunkt i pixels
    Dim appMidX As Long
    Dim appMidY As Long
    appMidX = (rc.Left + rc.Right) \ 2
    appMidY = (rc.Top + rc.Bottom) \ 2

    ' UserForm-størrelse: Width/Height er i twips -> konverter til pixels
    Dim ufWidthPx As Long
    Dim ufHeightPx As Long
    ufWidthPx = uf.width / Screen.TwipsPerPixelX
    ufHeightPx = uf.Height / Screen.TwipsPerPixelY

    ' Ny øverste-venstre position (pixels)
    Dim newLeftPx As Long
    Dim newTopPx As Long
    newLeftPx = appMidX - (ufWidthPx \ 2)
    newTopPx = appMidY - (ufHeightPx \ 2)

    ' Konverter tilbage til twips til brug for uf.Left/Top
    uf.Left = newLeftPx * Screen.TwipsPerPixelX
    uf.Top = newTopPx * Screen.TwipsPerPixelY
End Sub

