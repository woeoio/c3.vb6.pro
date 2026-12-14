Attribute VB_Name = "B655Use"
Option Explicit

' 账 §56.59（C2440 桶 A）: 跨窗体控件数组元素作值 / 左值。
' 旧发码把 `XArrForm.ud(i)` 拼成 `vb6_form_ctrl_XArrForm_ud(i)`（返回 void*）:
'   读 → void* 赋给 Double（C2440）
'   写 → double 赋给 void*（C2440）
' 本夹具真编译 + 真跑，钉住读/写两侧都折到 UC 的默认成员。
Public Sub Main()
    Dim d As Double
    Dim n As Long
    Load XArrForm
    n = XArrForm.ud.Count
    Debug.Print "B655-COUNT=" & n
    XArrForm.ud(0) = 2.5
    XArrForm.ud(1) = 4
    d = XArrForm.ud(0) + XArrForm.ud(1)
    Debug.Print "B655-SUM=" & d
    If XArrForm.ud(0) <> 2.5 Then
        Debug.Print "B655-CMP=no"
    Else
        Debug.Print "B655-CMP=ok"
    End If
    Unload XArrForm
    Debug.Print "B655-DONE"
End Sub
