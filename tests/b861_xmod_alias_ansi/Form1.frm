VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "B861"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4500
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    If GetModuleHandle("kernel32.dll") <> 0 Then
        Debug.Print "B861-HANDLE-OK=True"
    Else
        Debug.Print "B861-HANDLE-OK=False"
    End If
    Debug.Print "B861-DONE"
    Unload Me
End Sub