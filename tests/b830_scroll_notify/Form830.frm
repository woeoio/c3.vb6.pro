VERSION 5.00
Begin VB.Form Form830 
   Caption         =   "B830"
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
      Enabled         =   0
      Interval        =   200
      Left            =   420
      Top             =   360
   End
End
Attribute VB_Name = "Form830"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function SendMessageW Lib "user32" (ByVal hwnd As LongPtr, ByVal msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr

Private m_Change As Long

Private Sub Form_Load()
    Timer1.Enabled = True
    VScroll1.Max = 6405
End Sub

Private Sub VScroll1_Change()
    m_Change = m_Change + 1
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    ' Native scrollbar input notifications normally come from the SCROLLBAR
    ' control via its parent; here feed the same WM_VSCROLL to the form so the
    ' generated dispatch must advance the native position before _Change/_Scroll.
    SendMessageW Me.hWnd, &H115&, CLngPtr(1), VScroll1.hWnd
    Debug.Print "B830-LINE=" & CStr(VScroll1.Value)
    SendMessageW Me.hWnd, &H115&, CLngPtr(3), VScroll1.hWnd
    Debug.Print "B830-PAGE=" & CStr(VScroll1.Value)
    SendMessageW Me.hWnd, &H115&, CLngPtr(5 Or (300 * 65536)), VScroll1.hWnd
    Debug.Print "B830-TRACK=" & CStr(VScroll1.Value)
    SendMessageW Me.hWnd, &H115&, CLngPtr(0), VScroll1.hWnd
    Debug.Print "B830-UP=" & CStr(VScroll1.Value)
    ' Programmatic Value write still works and must not be double-applied.
    VScroll1.Value = 1500
    Debug.Print "B830-PROG=" & CStr(VScroll1.Value) & ":" & CStr(m_Change)
    Unload Me
End Sub