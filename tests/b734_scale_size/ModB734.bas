Option Explicit

' b734 (第三十三刀): 宿主模型的 **ScaleWidth / ScaleHeight** 改答 **Single** ——
'   权威换成与强类型那一路**同一处** (vb6_GetScaleWidth / vb6_GetScaleHeight),
'   型别答 Single (VB6 里这两枚是 Single), 并补上 As Object 接收者走的 **Call 那一门**
'   (改前那一门根本没有这一臂 ⇒ 晚绑定读抛 438)。
'
'   同一个窗体属性有**两个门**: 接收者类型已知走 GetProp 站、As Object 走 Call 站 ——
'   两边都得答, 少答一个就换一个写法又 438 (b727 那一枚 WindowState 正是栽在这上面:
'   PD 的 pdWindowManager.SaveWindowLocation(ByRef frmReference As Form) 实参是
'   UserControl.Parent (As Object))。
'
'   写侧**刻意不接**: VB6 里 ScaleWidth / ScaleHeight 是**运行时只读**属性 (坐标系只能
'   由 Scale 方法与 ScaleMode 那一族改), RTL 侧也确实**没有** setter ⇒ 写侧不摆一个
'   假的 setter (账 #305: 「没接」与「接错」症状不同 —— 接错会伪造出一个能读回来的数)。

' ① GetProp 站: 接收者声明成 `As Form` 但装在**变量**里 ⇒ 走 COM marker。
Public Sub ProbeGet(ByVal f As Form)
    Dim v As Variant
    Debug.Print "B734-GET-START"
    v = f.ScaleWidth
    Debug.Print "B734-GET-SW=" & CStr(v)
    Debug.Print "B734-GET-SW-TYPE=" & TypeName(v)
    v = f.ScaleHeight
    Debug.Print "B734-GET-SH=" & CStr(v)
    Debug.Print "B734-GET-SH-TYPE=" & TypeName(v)
End Sub

' ② Call 站: 接收者声明成 `As Object` ⇒ 走 Call 站那一门。
Public Sub ProbeCall(ByVal o As Object)
    Dim v As Variant
    Debug.Print "B734-CALL-START"
    v = o.ScaleWidth
    Debug.Print "B734-CALL-SW=" & CStr(v)
    Debug.Print "B734-CALL-SW-TYPE=" & TypeName(v)
    v = o.ScaleHeight
    Debug.Print "B734-CALL-SH=" & CStr(v)
    Debug.Print "B734-CALL-SH-TYPE=" & TypeName(v)
End Sub

' ③ 写侧: VB6 里这两枚运行时只读 ⇒ 写**不该**落下去 ⇒ 写完读回仍是 90 / 80。
'   (写侧刻意不接 ⇒ 宿主模型报一次 [C3_HOST_MEMBER_MISS] site=SetProp —— 那正是
'    「写侧没接这一枚」的证据, 不是缺口。)
Public Sub ProbeWrite(ByVal o As Object)
    Dim v As Variant
    Debug.Print "B734-WRITE-START"
    o.ScaleWidth = 123
    v = o.ScaleWidth
    Debug.Print "B734-WRITE-SW=" & CStr(v)
    o.ScaleHeight = 456
    v = o.ScaleHeight
    Debug.Print "B734-WRITE-SH=" & CStr(v)
End Sub

Sub Main()
    Form1.Show 0
End Sub
