VERSION 5.00
Begin VB.Form Form834 
   Caption         =   "B834"
   ClientHeight    =   1800
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   2400
   LinkTopic       =   "Form1"
   ScaleHeight     =   1800
   ScaleWidth      =   2400
   StartUpPosition    =   3
   Begin VB.Label Label1 
      Caption         =   "A"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
   Begin VB.PictureBox Picture1 
      Height          =   495
      Left            =   120
      ScaleHeight     =   435
      ScaleWidth      =   2205
      TabIndex        =   1
      Top             =   480
      Width           =   2265
   End
   Begin VB.VScrollBar VScroll1 
      Height          =   735
      LargeChange     =   20
      Left            =   120
      Max             =   100
      SmallChange     =   5
      TabIndex        =   2
      Top             =   1020
      Width           =   255
   End
   Begin VB.CommandButton cmdList 
      Caption         =   "c0"
      Height          =   375
      Index           =   0
      Left            =   480
      TabIndex        =   3
      Top             =   1020
      Width           =   975
   End
   Begin VB.CommandButton cmdList 
      Caption         =   "c1"
      Height          =   375
      Index           =   1
      Left            =   480
      TabIndex        =   4
      Top             =   1440
      Width           =   975
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   200
      Left            =   1680
      Top             =   1080
   End
End
Attribute VB_Name = "Form834"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Timer1.Enabled = True
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Me.VScroll1.Value = 40
    Me.VScroll1.Enabled = False
    Debug.Print "B834-SCROLL=" & CStr(Me.VScroll1.Value) & ":" & CStr(CInt(Me.VScroll1.Enabled))
    Me.Label1.Caption = "Q"
    Debug.Print "B834-LABEL=" & Me.Label1.Caption
    Me.Picture1.Height = 777
    Debug.Print "B834-PICH=" & CStr(Me.Picture1.Height)
    Debug.Print "B834-COUNT=" & CStr(Me.cmdList.Count) & ":" & CStr(Me.cmdList.LBound) & ":" & CStr(Me.cmdList.UBound)
    Me.cmdList(1).Caption = "Z"
    Debug.Print "B834-ARR=" & Me.cmdList(1).Caption
    Load Me.cmdList(2)
    Me.cmdList(2).Caption = "R"
    Debug.Print "B834-LOAD=" & CStr(Me.cmdList.UBound) & ":" & Me.cmdList(2).Caption
    Unload Me.cmdList(2)
    Debug.Print "B834-UNLOAD=" & CStr(Me.cmdList.UBound)
    Unload Me
End Sub
