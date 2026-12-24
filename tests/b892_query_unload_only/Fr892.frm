VERSION 5.00
Begin VB.Form Fr892 
   Caption         =   "b892 queryunload only"
   ClientHeight    =   2400
   ClientLeft      =   120
   ClientTop       =   375
   ClientWidth     =   3600
   ScaleHeight     =   2400
   ScaleWidth      =   3600
   Begin VB.Timer tmrDrive 
      Interval        =   80
      Left            =   120
      Top             =   120
   End
End
Attribute VB_Name = "Fr892"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function PostMessage Lib "user32" (ByVal hwnd As LongPtr, ByVal msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long

Private qCalls As Long
Private allowClose As Long

Private Sub Form_Load()
    tmrDrive.Interval = 80
End Sub

Private Sub tmrDrive_Timer()
    Static step As Integer
    step = step + 1
    If step = 1 Then
        Debug.Print "B892-POST1"
        PostMessage Me.hWnd, &H10, 0, 0
    ElseIf step = 2 Then
        Debug.Print "B892-SURVIVED=" & (qCalls = 1 And allowClose = 0)
        allowClose = 1
        Debug.Print "B892-POST2"
        PostMessage Me.hWnd, &H10, 0, 0
    ElseIf step >= 3 Then
        Debug.Print "B892-STILLOPEN=True"
        tmrDrive.Interval = 0
        End
    End If
End Sub

' QueryUnload exists WITHOUT Form_Unload: WM_CLOSE must still call it and honor Cancel.
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    qCalls = qCalls + 1
    Debug.Print "B892-QU" & qCalls & "=" & (UnloadMode = 0)
    If allowClose = 0 Then Cancel = 1
End Sub

Private Sub Form_Terminate()
    Debug.Print "B892-QCALLS=" & (qCalls = 2)
    Debug.Print "B892-DONE"
End Sub