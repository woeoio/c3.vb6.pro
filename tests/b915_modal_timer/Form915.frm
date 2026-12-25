VERSION 5.00
Begin VB.Form Form915 
   Caption         =   "B915"
   ClientHeight    =   1200
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth    =   2400
   LinkTopic       =   "Form1"
   ScaleHeight     =   1200
   ScaleWidth      =   2400
   StartUpPosition    =   2
End
Attribute VB_Name = "Form915"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mTimer As Long

Private Sub Form_Load()
    Set gForm = Me
    mTimer = SetTimer(0, 0, 15, AddressOf Mod915_TimerProc)
    If mTimer = 0 Then
        Debug.Print "B915-SETTIMER=0"
        Unload Me
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If mTimer <> 0 Then Call KillTimer(0, mTimer)
    Debug.Print "B915-DONE"
    Set gForm = Nothing
End Sub