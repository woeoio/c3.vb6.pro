Attribute VB_Name = "Mod407"
Option Explicit

' Regression fixture (账 #305 第四百七刀 / 簇D1): a VB `Declare ... Lib "x"` maps to
' an `extern vb6_di_<alias>` (cgen_decl_api.cpp); the shared RTL di/*.c must forward it or the
' x86 link dies with LNK2019. McListBox Hybrid exposed 13 such missing forwarders.
Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type
Private Type TRACKMOUSEEVENT
    cbSize As Long
    dwFlags As Long
    hwnd As Long
    dwHoverTime As Long
End Type

Private Declare Function GetDC& Lib "user32" (ByVal hwnd As Long)
Private Declare Function ReleaseDC& Lib "user32" (ByVal hwnd As Long, ByVal hdc As Long)
' user32 A-variant (only the W variant was previously stubbed):
Private Declare Function DrawTextA& Lib "user32" (ByVal hDC As Long, ByVal lpStr As String, ByVal nCount As Long, lpRect As RECT, ByVal wFormat As Long)
Private Declare Function EnableScrollBar& Lib "user32" (ByVal hwnd As Long, ByVal wSBflags As Long, ByVal wArrows As Long)
' kernel32 A-variant reached via Alias (GetDriveType -> GetDriveTypeA):
Private Declare Function GetDriveType& Lib "kernel32" Alias "GetDriveTypeA" (ByVal nDrive As String)
' the leading-underscore-alias trap -> C3 emits vb6_di_vb6__TrackMouseEvent (hand-stubbed):
Private Declare Function vb6__TrackMouseEvent& Lib "comctl32" Alias "_TrackMouseEvent" (lpEventTrack As TRACKMOUSEEVENT)

Sub Main()
    Form407.Show
    Dim rc As RECT
    Dim tme As TRACKMOUSEEVENT
    Dim hdc As Long, d As Long, es As Long, dv As Long, tm As Long
    hdc = GetDC(0)
    d = DrawTextA(hdc, "hello", 5, rc, &H400)   ' DT_CALCRECT: compute, never paints
    ReleaseDC 0, hdc
    es = EnableScrollBar(0, 0, 0)               ' hwnd=0 -> fails cleanly, no crash
    dv = GetDriveType("C:\")                    ' DRIVE_FIXED etc, always > 0
    tme.cbSize = Len(tme)
    tm = vb6__TrackMouseEvent(tme)              ' hwnd=0 -> FALSE, no crash
    Debug.Print "B407-DRIVE=" & CBool(dv > 0)
    Debug.Print "B407-LINK=" & CBool(d >= 0 And es >= -1 And tm >= 0)
    Debug.Print "B407-OK"
    Unload Form407
    Debug.Print "B407-DONE"
End Sub
