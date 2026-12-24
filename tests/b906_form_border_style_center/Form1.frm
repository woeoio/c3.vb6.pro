VERSION 5.00
Begin VB.Form Form1 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "b906 border style runtime"
   ClientHeight    =   2985
   ClientWidth     =   5055
   MaxButton       =   0   'False
   ScaleMode       =   3  'Pixel
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Timer1 
      Interval        =   150
      Left            =   120
      Top             =   120
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Type RECT
    x1 As Long
    y1 As Long
    x2 As Long
    y2 As Long
End Type

Private Declare PtrSafe Function GetWindowLongW Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As Long
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hWnd As LongPtr, ByRef lpRect As RECT) As Long
Private Declare PtrSafe Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long

Private Const GWL_STYLE As Long = -16
Private Const WS_CAPTION As Long = &HC00000

Private Sub Form_Load()
    Dim h As LongPtr
    h = Me.hWnd
    Me.ScaleMode = 3
    Me.BorderStyle = 0
    Dim cap0 As Boolean
    cap0 = ((GetWindowLongW(h, GWL_STYLE) And WS_CAPTION) = WS_CAPTION)
    Me.Width = 12000
    Me.Height = 9000
    Dim w0 As Single, h0 As Single
    w0 = Me.ScaleWidth
    h0 = Me.ScaleHeight
    Me.BorderStyle = 1
    Dim cap1 As Boolean
    cap1 = ((GetWindowLongW(h, GWL_STYLE) And WS_CAPTION) = WS_CAPTION)
    Dim w1 As Single, h1 As Single
    w1 = Me.ScaleWidth
    h1 = Me.ScaleHeight
    Debug.Print "B906-CAP0=" & (cap0 = False)
    Debug.Print "B906-CAP1=" & (cap1 = True)
    Debug.Print "B906-KEEP-W=" & (w1 = w0)
    Debug.Print "B906-KEEP-H=" & (h1 = h0)
    Debug.Print "B906-W0=" & w0
    Debug.Print "B906-H0=" & h0
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Dim h As LongPtr
    h = Me.hWnd
    Dim r As RECT
    GetWindowRect h, r
    Dim ww As Long, wh As Long, sw As Long, sh As Long
    ww = r.x2 - r.x1
    wh = r.y2 - r.y1
    sw = GetSystemMetrics(0)
    sh = GetSystemMetrics(1)
    Dim cl As Long, ct As Long
    cl = (sw - ww) \ 2
    ct = (sh - wh) \ 2
    Debug.Print "B906-CENTER-W=" & (Abs(r.x1 - cl) <= 1)
    Debug.Print "B906-CENTER-H=" & (Abs(r.y1 - ct) <= 1)
    Debug.Print "B906-CENTER-RECT=" & r.x1 & "," & r.y1 & "," & sw & "x" & sh & "," & ww & "x" & wh
    Debug.Print "B906-DONE"
    Unload Me
End Sub
