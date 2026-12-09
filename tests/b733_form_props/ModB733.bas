Option Explicit

' b733 (第三十二刀): 宿主模型补齐 5 个窗体标准属性的**晚绑定**读 ——
'   ScaleLeft / ScaleTop / CurrentX / CurrentY / DrawWidth。
'
'   同一个窗体属性有**两个门**: 接收者类型已知走 GetProp 站, As Object 接收者走
'   Call 站 —— 两边都得答, 少答一个就换一个写法又 438 (b727 那一枚 WindowState
'   正是栽在这上面: PD 的 pdWindowManager.SaveWindowLocation(ByRef frmReference
'   As Form) 实参是 UserControl.Parent (As Object))。
'
'   以前这 5 枚在宿主模型三门里**一个都没有** ⇒ 晚绑定读落到末尾 vb6_ho_report438
'   ⇒ 抛 VB6 原生 438 (b728 探针在 PD 现场实测过 site=GetProp name="ScaleLeft")。
'   b732 之后 438 不再直接杀死宿主进程, 但**功能仍然缺** —— 读到的是 438 而不是那个数。
'
'   写侧只覆盖三枚 (CurrentX / CurrentY / DrawWidth): ScaleLeft / ScaleTop 在 VB6 里
'   是**运行时只读**属性, RTL 侧也确实没有 setter ⇒ 写侧刻意不接。

' ① GetProp 站: 接收者声明成 `As Form` 但装在**变量**里 ⇒ 走 COM marker。
Public Sub ProbeGet(ByVal f As Form)
    Dim v As Variant
    Debug.Print "B733-GET-SL"
    v = f.ScaleLeft
    Debug.Print "B733-GET-SL=" & CStr(v)
    Debug.Print "B733-GET-ST"
    v = f.ScaleTop
    Debug.Print "B733-GET-ST=" & CStr(v)
    Debug.Print "B733-GET-CX"
    v = f.CurrentX
    Debug.Print "B733-GET-CX=" & CStr(v)
    Debug.Print "B733-GET-CY"
    v = f.CurrentY
    Debug.Print "B733-GET-CY=" & CStr(v)
    Debug.Print "B733-GET-DW"
    v = f.DrawWidth
    Debug.Print "B733-GET-DW=" & CStr(v)
End Sub

' ② Call 站: 接收者声明成 `As Object` ⇒ 走 Call 站那一门。
Public Sub ProbeCall(ByVal o As Object)
    Dim v As Variant
    Debug.Print "B733-CALL-SL"
    v = o.ScaleLeft
    Debug.Print "B733-CALL-SL=" & CStr(v)
    Debug.Print "B733-CALL-ST"
    v = o.ScaleTop
    Debug.Print "B733-CALL-ST=" & CStr(v)
    Debug.Print "B733-CALL-CX"
    v = o.CurrentX
    Debug.Print "B733-CALL-CX=" & CStr(v)
    Debug.Print "B733-CALL-CY"
    v = o.CurrentY
    Debug.Print "B733-CALL-CY=" & CStr(v)
    Debug.Print "B733-CALL-DW"
    v = o.DrawWidth
    Debug.Print "B733-CALL-DW=" & CStr(v)
End Sub

' ③ 写侧: 晚绑定写三枚 ⇒ 写完立刻晚绑定读回 (证明「读得到、写不进」那一族修好了)。
Public Sub ProbeWrite(ByVal f As Form)
    Dim v As Variant
    Debug.Print "B733-WRITE-CX"
    f.CurrentX = 123
    v = f.CurrentX
    Debug.Print "B733-WRITE-CX=" & CStr(v)
    Debug.Print "B733-WRITE-CY"
    f.CurrentY = 456
    v = f.CurrentY
    Debug.Print "B733-WRITE-CY=" & CStr(v)
    Debug.Print "B733-WRITE-DW"
    f.DrawWidth = 7
    v = f.DrawWidth
    Debug.Print "B733-WRITE-DW=" & CStr(v)
End Sub

Sub Main()
    Form1.Show 0
End Sub
