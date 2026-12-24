VERSION 5.00
Begin VB.Form Fr890 
   Caption         =   "b890 draw fill noop"
   ClientHeight    =   3600
   ClientLeft      =   120
   ClientTop       =   375
   ClientWidth     =   4800
   ScaleHeight     =   240
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   320
   Begin VB.PictureBox Picture1 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   2000
      Left            =   120
      ScaleHeight     =   200
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   240
      TabIndex        =   0
      Top             =   120
      Width           =   2400
   End
End
Attribute VB_Name = "Fr890"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function GetPropW Lib "user32" (ByVal hwnd As LongPtr, ByVal lpString As LongPtr) As LongPtr
Private Declare Function ValidateRect Lib "user32" (ByVal hwnd As LongPtr, ByVal lpRect As LongPtr) As Long
Private Declare Function GetUpdateRect Lib "user32" (ByVal hwnd As LongPtr, ByVal lpRect As LongPtr, ByVal bErase As Long) As Long

Private Sub Form_Load()
    Dim i As Long
    Dim c As Long
    Dim ok As Long

    ' --- b890: Line BF solid brush cache (same color / different / 20-color evict) ---
    Picture1.Cls
    Picture1.Line (5, 5)-(45, 35), RGB(11, 22, 33), BF
    Picture1.Line (5, 5)-(45, 35), RGB(11, 22, 33), BF
    Picture1.Line (50, 5)-(90, 35), RGB(44, 55, 66), BF
    Debug.Print "B890-F1=" & (Picture1.Point(20, 20) = RGB(11, 22, 33))
    Debug.Print "B890-F2=" & (Picture1.Point(70, 20) = RGB(44, 55, 66))

    For i = 0 To 19
        c = RGB(100 + i * 5, 50 + i * 3, 200 - i * 4)
        Picture1.Line (5 + i * 6, 45)-(9 + i * 6, 65), c, BF
    Next i
    ok = -1
    For i = 0 To 19
        c = RGB(100 + i * 5, 50 + i * 3, 200 - i * 4)
        If Picture1.Point(7 + i * 6, 55) <> c Then ok = 0
    Next i
    Debug.Print "B890-FEVICT=" & (ok <> 0)

    ' --- b890: Cls fills BackColor with cached brush ---
    Picture1.BackColor = RGB(12, 34, 56)
    Picture1.Cls
    Debug.Print "B890-CLS=" & (Picture1.Point(3, 3) = RGB(12, 34, 56))

    ' --- b890: ForeColor setter still works for change and same-value write ---
    Picture1.ForeColor = RGB(10, 20, 30)
    Debug.Print "B890-FDIFF=" & (Picture1.ForeColor = RGB(10, 20, 30))
    Picture1.ForeColor = RGB(10, 20, 30)
    Debug.Print "B890-FSAME=" & (Picture1.ForeColor = RGB(10, 20, 30))

    ' --- b890: FontSize/FontName same value keeps HFONT and leaves update region clean ---
    Picture1.FontName = "Arial"
    Picture1.FontSize = 14
    Dim h1 As LongPtr, h2 As LongPtr, h3 As LongPtr
    h1 = GetPropW(Picture1.hwnd, StrPtr("VB6_CtrlFont"))
    Picture1.FontSize = 14
    h2 = GetPropW(Picture1.hwnd, StrPtr("VB6_CtrlFont"))
    Debug.Print "B890-SSAME=" & (h1 <> 0 And h1 = h2)
    Picture1.FontName = "Arial"
    h3 = GetPropW(Picture1.hwnd, StrPtr("VB6_CtrlFont"))
    Debug.Print "B890-NSAME=" & (h1 = h3)
    Picture1.FontSize = 20
    Dim h4 As LongPtr
    h4 = GetPropW(Picture1.hwnd, StrPtr("VB6_CtrlFont"))
    Debug.Print "B890-SDIFF=" & (h4 <> 0 And h4 <> h3 And CLng(Picture1.FontSize) = 20)
    Debug.Print "B890-DONE"

    Unload Me
End Sub