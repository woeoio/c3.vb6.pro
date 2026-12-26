VERSION 5.00
Begin VB.Form Form946 
   Caption         =   "b946"
   ClientHeight    =   2400
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   3600
   Begin b946.Uc946 Uc9461 
      Height          =   900
      Left            =   120
      Top             =   120
      Width           =   1800
   End
End
Attribute VB_Name = "Form946"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Debug.Print "B946-HDC=" & CStr(Abs(CLng(Uc9461.HdcAtRead)))
    Debug.Print "B946-DPI=" & CStr(Abs(CLng(Uc9461.DpiAtRead > 0)))
    Debug.Print "B946-BMP=" & CStr(Abs(CLng(Uc9461.BmpAtRead)))
    Debug.Print "B946-IDLE=" & CStr(Abs(CLng(Uc9461.IdleHdcValid)))
End Sub