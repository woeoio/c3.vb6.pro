Attribute VB_Name = "Mod955"
Option Explicit

Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr

Public Sub Main()
    Form955.Show
    DoEvents
    Call Form955.Uc1.RunTest
    Debug.Print "B955-DONE"
    Unload Form955
End Sub