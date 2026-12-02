Attribute VB_Name = "mDpiHelper"
Option Explicit

' ==============================================================================
' Module: mDpiHelper
' Description: 32/64-bit Win32 DPI scaling & desktop work-area clamping helper
'              for dynamic VBA UserForms without .frx binaries.
' ==============================================================================

Private Const LOGPIXELSX As Long = 88&
Private Const SPI_GETWORKAREA As Long = 48&
Private Const BASE_DPI As Double = 96#
Private Const POINTS_PER_INCH As Double = 72#

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

#If VBA7 Then
    Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
    Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hWnd As LongPtr, ByVal hDC As LongPtr) As Long
    Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hDC As LongPtr, ByVal nIndex As Long) As Long
    Private Declare PtrSafe Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoA" ( _
        ByVal uAction As Long, ByVal uParam As Long, ByRef lpvParam As RECT, ByVal fuWinIni As Long) As Long
#Else
    Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
    Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long
    Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC As Long, ByVal nIndex As Long) As Long
    Private Declare Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoA" ( _
        ByVal uAction As Long, ByVal uParam As Long, ByRef lpvParam As RECT, ByVal fuWinIni As Long) As Long
#End If

Public Function GetSystemDpiX() As Long
    Dim dpi As Long
    On Error GoTo Fallback
#If VBA7 Then
    Dim hDC As LongPtr
#Else
    Dim hDC As Long
#End If
    hDC = GetDC(0)
    If hDC <> 0 Then
        dpi = GetDeviceCaps(hDC, LOGPIXELSX)
        ReleaseDC 0, hDC
    End If
    If dpi <= 0& Then dpi = 96&
    GetSystemDpiX = dpi
    Exit Function
Fallback:
    GetSystemDpiX = 96&
End Function

Public Function GetDpiScaleFactor() As Double
    Dim s As Double
    s = CDbl(GetSystemDpiX()) / BASE_DPI
    If s < 0.75 Then s = 0.75
    If s > 3# Then s = 3#
    GetDpiScaleFactor = s
End Function

Public Function ScalePt(ByVal BasePoints As Double, Optional ByVal ScaleFactor As Double = -1#) As Double
    Dim s As Double
    If ScaleFactor <= 0# Then
        s = GetDpiScaleFactor()
    Else
        s = ScaleFactor
    End If
    ScalePt = BasePoints * s
End Function

Public Sub GetWorkAreaPoints(ByRef OutWidthPt As Double, ByRef OutHeightPt As Double)
    Dim rc As RECT
    Dim ok As Long
    Dim dpiX As Long
    Dim pxW As Long
    Dim pxH As Long

    On Error GoTo Fallback
    dpiX = GetSystemDpiX()
    ok = SystemParametersInfo(SPI_GETWORKAREA, 0&, rc, 0&)
    If ok <> 0& Then
        pxW = rc.Right - rc.Left
        pxH = rc.Bottom - rc.Top
        If pxW > 0& And pxH > 0& Then
            OutWidthPt = CDbl(pxW) * (POINTS_PER_INCH / CDbl(dpiX))
            OutHeightPt = CDbl(pxH) * (POINTS_PER_INCH / CDbl(dpiX))
            Exit Sub
        End If
    End If

Fallback:
    On Error Resume Next
    OutWidthPt = Application.UsableWidth
    OutHeightPt = Application.UsableHeight
    If OutWidthPt <= 0# Then OutWidthPt = 1024#
    If OutHeightPt <= 0# Then OutHeightPt = 768#
    On Error GoTo 0
End Sub

Public Sub ClampFormDimensions(ByVal Frm As Object, Optional ByVal MarginPt As Double = 24#)
    If Frm Is Nothing Then Exit Sub

    Dim maxW As Double
    Dim maxH As Double
    GetWorkAreaPoints maxW, maxH

    maxW = maxW - MarginPt
    maxH = maxH - MarginPt
    If maxW < 120# Then maxW = 120#
    If maxH < 100# Then maxH = 100#

    On Error Resume Next
    If Frm.Width > maxW Then Frm.Width = maxW
    If Frm.Height > maxH Then Frm.Height = maxH
    On Error GoTo 0
End Sub
