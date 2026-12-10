Option Explicit

' b736 (第三十五刀): 这一族四个读出口上的 `(int32_t)` **去掉** ⇒ 读出来的是用户设出来的
'   那个**小数** (VB6: ScaleLeft=10.5 / ScaleTop=20.25 / ScaleWidth=90 / ScaleHeight=80.25)。
'   值源本来就是 float (vb6_SetUserScale 存 float 的位图案), 截断只在**出口**那一层。
'   型别仍答 **Single** (b733 / b734 / b735 三刀翻出来的, 不许回潮)。
'
'   同一个事实两个答复的族纪律: 强类型那一路与晚绑定那一路必须给出**同一个数**。

' ① 晚绑定读 (接收者声明成 `As Form` 但装在**变量**里 ⇒ 走 COM marker)。
'   **这一门是 Call 臂, 不是 GetProp 臂**: b735 实测 (把宿主模型的 Call 臂那一档改回 Long
'   重编一档 ⇒ 本形状的读数立刻变 Long) ⇒ 三条晚绑定读都走 Call 臂 (强类型那一路不走宿主
'   模型, 它走发码侧那枚直调)。同一个事实两个答复的族纪律要求两门同档 ⇒ 两门都得是 Single。
Public Sub ProbeGet(ByVal f As Form)
    Dim v As Variant
    Debug.Print "B736-GET-START"
    v = f.ScaleLeft
    Debug.Print "B736-GET-SL=" & CStr(v)
    Debug.Print "B736-GET-SL-TYPE=" & TypeName(v)
    v = f.ScaleTop
    Debug.Print "B736-GET-ST=" & CStr(v)
    Debug.Print "B736-GET-ST-TYPE=" & TypeName(v)
    v = f.ScaleWidth
    Debug.Print "B736-GET-SW=" & CStr(v)
    Debug.Print "B736-GET-SW-TYPE=" & TypeName(v)
    v = f.ScaleHeight
    Debug.Print "B736-GET-SH=" & CStr(v)
    Debug.Print "B736-GET-SH-TYPE=" & TypeName(v)
End Sub

' ② Call 站: 接收者声明成 `As Object` ⇒ 走 Call 站那一门。
Public Sub ProbeCall(ByVal o As Object)
    Dim v As Variant
    Debug.Print "B736-CALL-START"
    v = o.ScaleLeft
    Debug.Print "B736-CALL-SL=" & CStr(v)
    Debug.Print "B736-CALL-SL-TYPE=" & TypeName(v)
    v = o.ScaleTop
    Debug.Print "B736-CALL-ST=" & CStr(v)
    Debug.Print "B736-CALL-ST-TYPE=" & TypeName(v)
    v = o.ScaleWidth
    Debug.Print "B736-CALL-SW=" & CStr(v)
    Debug.Print "B736-CALL-SW-TYPE=" & TypeName(v)
    v = o.ScaleHeight
    Debug.Print "B736-CALL-SH=" & CStr(v)
    Debug.Print "B736-CALL-SH-TYPE=" & TypeName(v)
End Sub

' ③ 写侧: 本仓仍只有读出口 ⇒ 写**不该**落下去 ⇒ 写完读回仍是 10.5 / 20.25。
'   (写侧刻意不接 ⇒ 宿主模型报一次 [C3_HOST_MEMBER_MISS] site=SetProp —— 那正是
'    「写侧没接这一枚」的证据, 不是缺口。写侧另立一刀。)
Public Sub ProbeWrite(ByVal o As Object)
    Dim v As Variant
    Debug.Print "B736-WRITE-START"
    o.ScaleLeft = 123
    v = o.ScaleLeft
    Debug.Print "B736-WRITE-SL=" & CStr(v)
    o.ScaleTop = 456
    v = o.ScaleTop
    Debug.Print "B736-WRITE-ST=" & CStr(v)
End Sub

Sub Main()
    Form1.Show 0
End Sub
