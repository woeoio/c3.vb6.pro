Attribute VB_Name = "Mod687"
Option Explicit
' 账 §56.67b 夹具: PhotoDemon VB_Hacks.bas:235-247 那一形 ——
'   If (TypeOf Ctl.Parent Is Form) Then
'       InControlArray = Not Ctl.Parent.Controls(Ctl.Name) Is Ctl
'   改前 C3 宿主模型不认 `Form.Controls(name)` ⇒ 438 ⇒ FormMain_Load 中止
'   (smoke 47828248676)。修后: 非数组成员答 False (与 VB6 实测一致)。
Public Function InControlArray(Ctl As Object) As Boolean
    Dim r As Boolean
    If (TypeOf Ctl.Parent Is Form) Then
        r = (Not Ctl.Parent.Controls(Ctl.Name) Is Ctl)
    Else
        r = False
    End If
    InControlArray = r
End Function

Sub Main()
    X687Form.Show

    Dim f As Boolean
    f = InControlArray(X687Form.Label1)
    Debug.Print "B687-FORM=" & CStr(f)

    Debug.Print "B687-DONE"
    Unload X687Form
End Sub
