VERSION 5.00
Begin VB.Form Form934 
   Caption         =   "B934"
   ClientHeight    =   5000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6000
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox ZHost 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   600
      Begin VB.PictureBox ZA 
         Height          =   600
         Left            =   0
         Top             =   0
         Width           =   600
      End
      Begin VB.PictureBox ZB 
         Height          =   600
         Left            =   0
         Top             =   0
         Width           =   600
      End
   End
   Begin VB.PictureBox ScrollMain 
      Height          =   1200
      Left            =   1200
      Top             =   120
      Width           =   2000
      Begin VB.PictureBox Scroll 
         Height          =   600
         Index           =   1
         Left            =   0
         Top             =   0
         Width           =   1800
      End
      Begin VB.PictureBox Scroll 
         Height          =   600
         Index           =   2
         Left            =   0
         Top             =   0
         Width           =   1800
      End
   End
   Begin B934.ScrollCtl934 ScrollCtl9341 
      Height          =   1500
      Left            =   120
      Top             =   1500
      Width           =   400
   End
End
Attribute VB_Name = "Form934"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim z As Long
    Dim th As LongPtr
    z = 0
    If GetWindow(ZB.hWnd, 3) = ZA.hWnd Then z = 1
    Debug.Print "B934-ZORDER=" & CStr(z)
    z = 0
    If GetWindow(ScrollCtl9341.PicBHwnd(), 3) = ScrollCtl9341.PicAHwnd() Then z = 1
    Debug.Print "B934-CTLZ=" & CStr(z)
    th = ScrollCtl9341.ThumbHwnd()
    SendMessage th, &H201, 1, CLngPtr((10 * 65536) + 10)
    SendMessage th, &H200, 1, CLngPtr((22 * 65536) + 10)
    SendMessage th, &H202, 0, CLngPtr((22 * 65536) + 10)
    z = 0
    If ScrollCtl9341.ThumbTop() > 300 Then z = 1
    Debug.Print "B934-THUMBCHG=" & CStr(z)
    z = 0
    If Scroll(2).Top < 0 Then z = 1
    Debug.Print "B934-SCROLLCHG=" & CStr(z)
End Sub