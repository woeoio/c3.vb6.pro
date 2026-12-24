VERSION 5.00
Begin VB.Form Form827 
   Caption         =   "B827"
   ClientHeight    =   900
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   900
   LinkTopic       =   "Form1"
   ScaleHeight     =   900
   ScaleWidth      =   900
   StartUpPosition =   3
   Begin VB.VScrollBar VScroll1 
      Height          =   3495
      LargeChange     =   1500
      Left            =   60
      SmallChange     =   750
      TabIndex        =   0
      Top             =   60
      Width           =   255
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   300
      Left            =   420
      Top            =   360
   End
End
Attribute VB_Name = "Form827"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Type SCROLLINFO
    cbSize As Long
    fMask As Long
    nMin As Long
    nMax As Long
    nPage As Long
    nPos As Long
    nTrackPos As Long
End Type
Private Declare PtrSafe Function GetScrollInfo Lib "user32" (ByVal hwnd As LongPtr, ByVal nBar As Long, ByRef lp As SCROLLINFO) As Long
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Function GetPixel Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long) As Long

Private Sub Form_Load()
    Timer1.Enabled = True
    VScroll1.Max = 6405
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Dim si As SCROLLINFO
    Dim hdc As LongPtr
    Dim x As Long, y As Long, c As Long, dark As Long
    si.cbSize = 28
    si.fMask = &H17
    GetScrollInfo VScroll1.hwnd, 2, si
    Debug.Print "B827-PAGE=" & CStr(si.nPage)
    Debug.Print "B827-MAX=" & CStr(si.nMax)
    Debug.Print "B827-LC=" & CStr(VScroll1.LargeChange)
    Debug.Print "B827-SC=" & CStr(VScroll1.SmallChange)
    dark = 0
    hdc = GetDC(VScroll1.hwnd)
    For y = 0 To 30
        For x = 0 To 25
            c = GetPixel(hdc, x, y)
            If c <> -1 And (c And &HFF) < 60 Then dark = 1
        Next x
    Next y
    ReleaseDC VScroll1.hwnd, hdc
    Debug.Print "B827-DARK=" & CStr(dark)
    Unload Me
End Sub