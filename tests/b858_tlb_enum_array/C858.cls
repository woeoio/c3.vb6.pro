VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "C858"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private aTbl() As WinSubHook.eMsg
Private aTblB() As WinSubHook.eMsg

Public Sub AddMsg(ByVal uMsg As WinSubHook.eMsg, ByVal When As WinSubHook.eMsgWhen)
    If When = WinSubHook.MSG_BEFORE Then
        ReDim aTblB(1 To 1)
        aTblB(1) = uMsg
    Else
        ReDim aTbl(1 To 1)
        aTbl(1) = uMsg
    End If
End Sub

Public Function HasMsg(ByVal uMsg As WinSubHook.eMsg) As Boolean
    If aTbl(1) = uMsg Then HasMsg = True
End Function

Public Sub PutInto(aArg() As WinSubHook.eMsg, ByVal uMsg As WinSubHook.eMsg)
    ReDim aArg(1 To 1)
    aArg(1) = uMsg
    If aArg(1) = uMsg Then Debug.Print "hit"
End Sub