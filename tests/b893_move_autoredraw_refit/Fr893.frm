VERSION 5.00
Begin VB.Form Fr893 
   Caption         =   "b893 move autoredraw refit"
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
      Height          =   1500
      Left            =   0
      ScaleHeight     =   100
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   160
      TabIndex        =   0
      Top             =   0
      Width           =   2400
   End
End
Attribute VB_Name = "Fr893"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim c As Long
    c = RGB(220, 40, 60)

    ' AutoRedraw PictureBox grows via Move: persistent bitmap must refit to the new
    ' client size before background drawing, otherwise far pixels are clipped.
    Picture1.Move 0, 0, 320, 240
    Debug.Print "B893-MSIZE=" & (CLng(Picture1.ScaleWidth) = 320 And CLng(Picture1.ScaleHeight) = 240)

    Picture1.Line (0, 0)-(318, 238), c, BF
    Debug.Print "B893-NEAR=" & (Picture1.Point(10, 10) = c)
    Debug.Print "B893-FAR=" & (Picture1.Point(300, 220) = c)
    Debug.Print "B893-DONE"

    Unload Me
End Sub