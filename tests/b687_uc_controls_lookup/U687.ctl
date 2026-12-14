VERSION 5.00
Begin VB.UserControl U687 
   ClientHeight    =   1200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2400
End
Attribute VB_Name = "U687"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' UC 的 UserControl_Initialize 里问 "自己在不在控件数组" —— PhotoDemon pdLabel.ctl:131-137
' (GetControlName) 的同一形。非数组成员在 VB6 里答 False。
Private Sub UserControl_Initialize()
    On Error Resume Next
    Dim r As Boolean
    r = Mod687.InControlArray(UserControl.Extender)
    Debug.Print "B687-UC=" & CStr(r)
    If Err.Number <> 0 Then Debug.Print "B687-UC-ERR=" & CStr(Err.Number)
    On Error GoTo 0
End Sub
