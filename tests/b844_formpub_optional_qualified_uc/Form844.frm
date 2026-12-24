VERSION 5.00
Begin VB.Form Form844 
   Caption         =   "B844"
   ClientHeight    =   900
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   1800
   LinkTopic       =   "Form1"
   ScaleHeight     =   900
   ScaleWidth      =   1800
   StartUpPosition    =   3
   Begin B844.Uc844 Uc1 
      Height          =   480
      Left            =   120
      Top             =   120
      Width           =   480
   End
End
Attribute VB_Name = "Form844"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Sub AdjustLayout(Optional ByVal enabled As Boolean = True, Optional ByVal stepSize As Long = 7)
    Debug.Print "B844-OPT=" & CStr(enabled) & ":" & CStr(stepSize)
End Sub

Public Function DoubleOr(Optional ByVal n As Long = 5) As Long
    DoubleOr = n * 2
End Function

Private Sub Form_Load()
    Dim o As Object
    Set o = Me
    Call o.AdjustLayout
    o.AdjustLayout False, 3
    Dim t1 As Long
    Dim t2 As Long
    t1 = o.DoubleOr()
    t2 = o.DoubleOr(4)
    Debug.Print "B844-FN=" & CStr(t1) & ":" & CStr(t2)
    Call Me.Uc1.Ping
    Me.Uc1.Ping False, 9
    Unload Me
End Sub
