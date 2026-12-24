VERSION 5.00
Begin VB.Form Form828 
   Caption         =   "B828"
   ClientHeight    =   600
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   900
   LinkTopic       =   "Form1"
   ScaleHeight     =   600
   ScaleWidth      =   900
   StartUpPosition =   3
   Begin VB.Timer Timer1 
      Enabled         =   0
      Interval        =   200
      Left            =   600
      Top             =   120
   End
End
Attribute VB_Name = "Form828"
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
    Dim s As String
    ' Odd ANSI byte lengths occur for ASCII too, so these assertions are
    ' independent of the machine ACP (CP1252 vs CP936). Before b828 the
    ' LenB(StrConv(..., vbFromUnicode)) path rounded BSTR length down to
    ' floor(bytes/2): "ABC" -> 2, "A" -> 0.
    s = "ABC"
    Debug.Print "B828-ODD=" & CStr(LenB(StrConv(s, vbFromUnicode)))
    s = "AB"
    Debug.Print "B828-EVEN=" & CStr(LenB(StrConv(s, vbFromUnicode)))
    s = "A"
    Debug.Print "B828-SINGLE=" & CStr(LenB(StrConv(s, vbFromUnicode)))
    Unload Me
End Sub