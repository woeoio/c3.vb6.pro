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
    ' U+5217 (列) is 2 GBK bytes; two of them plus one ASCII byte = 5 (odd).
    ' Before b828 the LenB(StrConv(..., vbFromUnicode)) fold rounded the
    ' BSTR length down to 4, truncating the final DBCS character.
    s = ChrW(&H5217) & ChrW(&H5217) & "A"
    Debug.Print "B828-ODD=" & CStr(LenB(StrConv(s, vbFromUnicode)))
    Debug.Print "B828-EVEN=" & CStr(LenB(StrConv(ChrW(&H5217) & "A", vbFromUnicode)))
    Debug.Print "B828-SINGLE=" & CStr(LenB(StrConv(ChrW(&H5217), vbFromUnicode)))
    Unload Me
End Sub