VERSION 5.00
Begin VB.Form Fr817Main 
   BackColor       =   &H00FF0000&
   BorderStyle     =   0  'None
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4500
   LinkTopic       =   "Form1"
   Picture         =   "Fr817Main.frx":0000
   ScaleHeight     =   3000
   ScaleWidth      =   4500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
End
Attribute VB_Name = "Fr817Main"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' b817 (ledger 305, AnimationForm frmTest 125% DPI blank area on right/bottom):
' Form has a 100x100 white BMP background picture and a 4500x3000-twip client
' (300x200 @96dpi -> 375x250 @120dpi). In VB6 the whole DPI-unaware window is
' stretched by the OS, so the picture covers the whole client. A DPI-aware C3
' form must scale the 96-dpi natural bitmap pixel size by the same factor;
' old code BitBlt'd 100x100 at top-left and left the blue BackColor exposed on
' the right and bottom (at 125% scaling this probe reads blue instead of white).
Private Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hdc As Long) As Long
Private Declare Function GetPixel Lib "gdi32" (ByVal hdc As Long, ByVal x As Long, ByVal y As Long) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal ms As Long)

Private Done As Boolean

Private Sub Form_Paint()
    If Done Then Exit Sub
    Done = True
    Dim pw As Long, ph As Long, hdc As Long, c As Long
    DoEvents
    Sleep 300
    pw = ScaleX(ScaleWidth, vbTwips, vbPixels)
    ph = ScaleY(ScaleHeight, vbTwips, vbPixels)
    hdc = GetDC(Me.hwnd)
    c = GetPixel(hdc, pw - 5, ph - 5)
    ReleaseDC Me.hwnd, hdc
    Debug.Print "B817-W=" & CStr(pw)
    Debug.Print "B817-H=" & CStr(ph)
    Debug.Print "B817-PIXEL=" & CStr(c)
    If c = vbWhite Then
        Debug.Print "B817-STRETCH=1"
    Else
        Debug.Print "B817-STRETCH=0"
    End If
    Debug.Print "B817-DONE"
    Unload Me
End Sub