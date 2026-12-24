VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "B872"
   ClientHeight    =   4500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6300
   ScaleHeight     =   300
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   420
   Begin VB.PictureBox picCanvas 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   4200
      Left            =   120
      ScaleHeight     =   280
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   400
      TabIndex        =   0
      Top             =   120
      Width           =   6000
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub PaintCanvas(ByRef target As PictureBox)
    Dim xx As Long
    Dim yy As Long
    Dim found As Boolean
    Dim tw As Single

    target.ForeColor = RGB(47, 47, 47)
    target.Line (0, 0)-(99, 99), RGB(47, 47, 47), BF
    Debug.Print "B872-BG=" & CStr(target.Point(10, 10) = RGB(47, 47, 47))

    target.Line (10, 20)-(60, 20), vbRed
    Debug.Print "B872-RED=" & CStr(target.Point(30, 20) = vbRed)

    target.Line (10, 30)-(40, 38), vbBlue, BF
    Debug.Print "B872-BLUE=" & CStr(target.Point(20, 34) = vbBlue)

    target.ForeColor = vbWhite
    target.Line (10, 45)-(30, 45)
    Debug.Print "B872-FG=" & CStr(target.Point(20, 45) = vbWhite)

    target.DrawWidth = 3
    target.Circle (50, 70), 8, vbGreen
    target.DrawWidth = 1
    For xx = 44 To 56
        For yy = 64 To 76
            If target.Point(xx, yy) = vbGreen Then found = True
        Next yy
    Next xx
    Debug.Print "B872-CIRCLE=" & CStr(found)

    tw = target.TextWidth("AB")
    Debug.Print "B872-TW=" & CStr(tw > 0)

    target.CurrentX = 10
    target.CurrentY = 80
    target.Print "AB"
    Debug.Print "B872-PRINTY=" & CStr(target.CurrentY > 80)
    Debug.Print "B872-DONE"
End Sub

Private Sub Form_Load()
    PaintCanvas picCanvas
    Unload Me
End Sub