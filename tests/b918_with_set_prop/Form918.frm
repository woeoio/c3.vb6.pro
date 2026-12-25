VERSION 5.00
Begin VB.Form Form918 
   Caption         =   "B918"
   ClientHeight    =   1200
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   2400
   LinkTopic       =   "Form1"
   ScaleHeight     =   1200
   ScaleWidth      =   2400
   StartUpPosition    =   2
   Begin B918Lib.B918Uc B918Uc1 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   600
   End
End
Attribute VB_Name = "Form918"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    With B918Uc1
        Set .Icon = New Collection
        Debug.Print "B918-ICON=" & CStr(Not .Icon Is Nothing)
    End With
    Debug.Print "B919-WL-HWND=" & CStr(B918Uc1.ProbeHwndOk())
    Debug.Print "B918-DONE"
    Unload Me
End Sub
