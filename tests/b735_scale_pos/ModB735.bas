Option Explicit

' b735 (第三十四刀): 宿主模型的 **ScaleLeft / ScaleTop** 改答 **Single** ——
'   出口型别从 int32_t 翻成 float (vb6forms_widget.c / vb6forms_prop_form.h) ⇒
'   强类型那一路 (`vb6_VariantFromValue` 按 **C 类型**分派) 与宿主模型那一层
'   (vb6_ho_setVariantSingle) **同时**答 Single, 与 VB6 对齐。
'
'   权威**本来就是同一处** (vb6_GetScaleLeft / vb6_GetScaleTop —— 与强类型那一路同款),
'   值也早就是同一个数 ⇒ 本刀只改**型别**, 不改值。
'
'   同一个窗体属性有**两个门**: 接收者类型已知走 GetProp 站、As Object 走 Call 站 ——
'   两边都得答 (b733 那 5 枚与 b734 那 2 枚都已接上, 本刀只改两边的**档位**)。
'
'   写侧**不接**: 本仓 RTL 对这四枚只有**读**出口 (唯一那个写入口是 Scale 方法 ⇒
'   vb6_Form_Scale → vb6_SetUserScale, 一次性把四个数一起设) ⇒ 强类型与晚绑定**两路
'   都写不了** ⇒ 晚绑定写落宿主模型那条「认不得就静默忽略」的路 (报一次 MEMBER_MISS)。
'   (VB6 里这四枚是 read/write Single —— **一手实测**: 真 VB6 6.00.9782 编译探针里
'   四枚全部编译期通过、运行期 Err.Number=0、且各自只动自己那一枚 ⇒ 本仓与 VB6 在
'   **写侧**仍有差 ⇒ 另立一刀。底稿见 ai/VB6_SCALE_PROBE.md。)

' ① 晚绑定读 (接收者声明成 `As Form` 但装在**变量**里 ⇒ 走 COM marker)。
'   **这一门是 Call 臂, 不是 GetProp 臂**: 本机实测 (把宿主模型的 Call 臂那一档改回 Long
'   重编一档 ⇒ 本形状的读数立刻变 Long) ⇒ 三条晚绑定读都走 Call 臂 (强类型那一路不走宿主
'   模型, 它走发码侧那枚直调)。同一个事实两个答复的族纪律要求两门同档 ⇒ 本刀两门都改了。
Public Sub ProbeGet(ByVal f As Form)
    Dim v As Variant
    Debug.Print "B735-GET-START"
    v = f.ScaleLeft
    Debug.Print "B735-GET-SL=" & CStr(v)
    Debug.Print "B735-GET-SL-TYPE=" & TypeName(v)
    v = f.ScaleTop
    Debug.Print "B735-GET-ST=" & CStr(v)
    Debug.Print "B735-GET-ST-TYPE=" & TypeName(v)
End Sub

' ② Call 站: 接收者声明成 `As Object` ⇒ 走 Call 站那一门。
Public Sub ProbeCall(ByVal o As Object)
    Dim v As Variant
    Debug.Print "B735-CALL-START"
    v = o.ScaleLeft
    Debug.Print "B735-CALL-SL=" & CStr(v)
    Debug.Print "B735-CALL-SL-TYPE=" & TypeName(v)
    v = o.ScaleTop
    Debug.Print "B735-CALL-ST=" & CStr(v)
    Debug.Print "B735-CALL-ST-TYPE=" & TypeName(v)
End Sub

' ③ 写侧: 本仓两路都写不了 ⇒ 写**不该**落下去 ⇒ 写完读回仍是 10 / 20。
'   (写侧刻意不接 ⇒ 宿主模型报一次 [C3_HOST_MEMBER_MISS] site=SetProp —— 那正是
'    「写侧没接这一枚」的证据, 不是缺口。)
Public Sub ProbeWrite(ByVal o As Object)
    Dim v As Variant
    Debug.Print "B735-WRITE-START"
    o.ScaleLeft = 123
    v = o.ScaleLeft
    Debug.Print "B735-WRITE-SL=" & CStr(v)
    o.ScaleTop = 456
    v = o.ScaleTop
    Debug.Print "B735-WRITE-ST=" & CStr(v)
End Sub

Sub Main()
    Form1.Show 0
End Sub
