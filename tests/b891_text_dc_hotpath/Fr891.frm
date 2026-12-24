VERSION 5.00
Begin VB.Form Fr891 
   Caption         =   "b891 text dc hot path"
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
Attribute VB_Name = "Fr891"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function GetPropW Lib "user32" (ByVal hwnd As LongPtr, ByVal lpString As LongPtr) As LongPtr

Private Sub Form_Load()
    Dim wNo As Single, hNo As Single, wAr As Single, hAr As Single
    Dim hdc1 As LongPtr, hdc2 As LongPtr, ar As LongPtr
    Dim y0 As Single, th As Single

    Picture1.AutoRedraw = False
    Picture1.FontName = "Arial"
    Picture1.FontSize = 12
    wNo = Picture1.TextWidth("Gradient")
    hNo = Picture1.TextHeight("Gradient")

    Picture1.AutoRedraw = True
    wAr = Picture1.TextWidth("Gradient")
    hAr = Picture1.TextHeight("Gradient")
    Debug.Print "B891-TW=" & (wAr > 0 And Abs(wAr - wNo) < 0.01)
    Debug.Print "B891-TH=" & (hAr > 0 And Abs(hAr - hNo) < 0.01)

    ' --- AutoRedraw .hDC 直接交记忆 DC，两次读取同一枚且非零 ---
    hdc1 = Picture1.hDC
    hdc2 = Picture1.hDC
    ar = GetPropW(Picture1.hwnd, StrPtr("VB6_AutoRedrawDC"))
    Debug.Print "B891-HDC=" & (hdc1 <> 0 And hdc1 = hdc2 And hdc1 = ar)

    ' --- Print 落点/行高推进：Pixel 档按一次 ScaleMode 换算，推进量 == TextHeight ---
    Picture1.CurrentX = 4
    Picture1.CurrentY = 4
    y0 = Picture1.CurrentY
    Picture1.Print "Gradient"
    th = Picture1.TextHeight("Gradient")
    Debug.Print "B891-PRINT=" & (Abs(Picture1.CurrentX) < 0.001 And Abs((Picture1.CurrentY - y0) - th) < 0.01)

    ' --- Twips 档：Print 用同一 ScaleMode 换算落点/推进，推进量仍 == TextHeight ---
    Picture1.ScaleMode = 1
    Picture1.CurrentX = 100
    Picture1.CurrentY = 100
    th = Picture1.TextHeight("Gradient")
    Picture1.Print "Gradient"
    Debug.Print "B891-TWIP=" & (th > 0 And Abs(Picture1.CurrentY - (100 + th)) < 1)

    Debug.Print "B891-DONE"
    Unload Me
End Sub