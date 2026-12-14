Attribute VB_Name = "Mod686"
Option Explicit
' 账 §56.67 夹具: PhotoDemon VB_Hacks.bas:238 那一形 ——
'   `If (TypeOf Ctl.Parent Is Form) Or (TypeOf Ctl.Parent Is pdContainer) Then`
'   C3 的 vb6_TypeOf 只认 StdPicture, 其余一律 False ⇒ 真的窗体也走进 else
'   ⇒ `Ctl.Parent.IsChildInControlArray(Ctl)` 对窗体调用 ⇒ 438
'   (smoke 47814710509: FormMain_Load #438 → 后续 AV)。
' 判据走 If 分支 (与 PD 用法同形), 不依赖 CStr(Boolean) 的文本形态。
Sub Main()
    X686Form.Show

    If TypeOf X686Form Is Form Then
        Debug.Print "B686-SELF=1"
    Else
        Debug.Print "B686-SELF=0"
    End If

    Dim p As Object
    Set p = X686Form.Label1.Parent
    If TypeOf p Is Form Then
        Debug.Print "B686-PARENT=1"
    Else
        Debug.Print "B686-PARENT=0"
    End If
    Debug.Print "B686-PARENTNAME=" & TypeName(p)

    Unload X686Form
    Debug.Print "B686-DONE"
End Sub
