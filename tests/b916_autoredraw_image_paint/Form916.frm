VERSION 5.00
Begin VB.Form Form916 
   Caption         =   "B916"
   ClientHeight    =   2400
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth    =   2400
   LinkTopic       =   "Form1"
   ScaleHeight     =   2400
   ScaleWidth      =   2400
   StartUpPosition    =   2
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   50
      Left            =   120
      Top             =   120
   End
   Begin VB.PictureBox src 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00FF0000&
      Height          =   1200
      Left            =   120
      ScaleHeight     =   1200
      ScaleWidth      =   1200
      TabIndex        =   0
      Top             =   120
      Width           =   1200
   End
   Begin VB.PictureBox dst 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00FFFFFF&
      Height          =   1200
      Left            =   120
      ScaleHeight     =   1200
      ScaleWidth      =   1200
      TabIndex        =   1
      Top             =   1320
      Width           =   1200
   End
End
Attribute VB_Name = "Form916"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function GetPixel Lib "gdi32" (ByVal hdc As Long, ByVal x As Long, ByVal y As Long) As Long

Private Sub Form_Load()
    Timer1.Interval = 50
    Timer1.Enabled = True
End Sub

Private Sub Timer1_Timer()
    Dim i As Long
    Dim c1 As Long
    Dim c2 As Long
    Timer1.Enabled = False
    src.ScaleMode = 3
    dst.ScaleMode = 3
    src.BackColor = &HFF0000
    src.Cls
    For i = 1 To 60
        dst.Cls
        dst.Picture = src.Image
        dst.Line (0, 0)-(20, 20), vbRed
        DoEvents
    Next i
    c1 = GetPixel(dst.hDC, 5, 5)
    dst.Cls
    dst.Line (0, 0)-(60, 60), vbBlue
    DoEvents
    c2 = GetPixel(dst.hDC, 50, 50)
    Debug.Print "B916-SRC=" & CStr(GetPixel(src.hDC, 50, 50) = vbBlue)
    Debug.Print "B916-RED=" & CStr(c1 = vbRed)
    Debug.Print "B916-ARDC=" & CStr(c2 = vbBlue)
    Debug.Print "B916-PX=" & CStr(c1) & "," & CStr(c2)
    Debug.Print "B916-DONE"
    Unload Me
End Sub