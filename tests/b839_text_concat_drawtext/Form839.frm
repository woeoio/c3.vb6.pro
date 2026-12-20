VERSION 5.00
Begin VB.Form Form839 
   Caption         =   "B839"
   ClientHeight    =   900
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   1800
   LinkTopic       =   "Form1"
   ScaleHeight     =   900
   ScaleWidth      =   1800
   StartUpPosition    =   3
   Begin VB.Label Label1 
      Caption         =   "AB"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   975
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   120
      TabIndex        =   1
      Text            =   "CD"
      Top             =   360
      Width           =   1215
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   200
      Left            =   1320
      Top             =   480
   End
End
Attribute VB_Name = "Form839"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Declare PtrSafe Function DrawTextA Lib "user32" (ByVal hdc As LongPtr, ByVal lpStr As String, ByVal nCount As Long, ByRef lpRect As RECT, ByVal wFormat As Long) As Long

Private Sub Form_Load()
    Timer1.Enabled = True
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Dim s As String
    Dim r As RECT
    Dim n As Long
    s = Label1 & ":" & Text1
    Debug.Print "B839-CAT=" & s
    r.Left = 0
    r.Top = 0
    r.Right = 200
    r.Bottom = 100
    n = DrawTextA(Me.hDC, "W", 0, r, 0)
    Debug.Print "B839-DT=" & CStr(n > 0)
    Unload Me
End Sub
