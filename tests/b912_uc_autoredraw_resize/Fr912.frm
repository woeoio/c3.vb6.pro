VERSION 5.00
Begin VB.Form Fr912 
   Caption         =   "b912 uc autoredraw resize"
   ClientHeight    =   2400
   ClientLeft      =   120
   ClientTop       =   375
   ClientWidth     =   3600
   ScaleHeight     =   160
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   240
   Begin B912.Uc912 Uc9121 
      Height          =   1200
      Left            =   120
      Top             =   120
      Width           =   1800
   End
End
Attribute VB_Name = "Fr912"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim c As Long
    c = RGB(10, 200, 30)
    Debug.Print "B912-HDC=" & Uc9121.HdcOk()
    Uc9121.DrawOnce
    Debug.Print "B912-1=" & (Uc9121.PixelAt(10, 10) = c)
    Uc9121.Width = 2400
    Uc9121.Height = 1600
    Debug.Print "B912-2=" & (Uc9121.PixelAt(10, 10) = c)
    Debug.Print "B912-DONE"
    Unload Me
End Sub