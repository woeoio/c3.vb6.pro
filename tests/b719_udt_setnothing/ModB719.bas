Attribute VB_Name = "ModB719"
Option Explicit

' b719: UDT 里声明为**项目类**的对象字段 (`As ClsB719`)，`Set <字段> = Nothing`
'   必须走「放手旧引用 + 清槽」(腿③)，不能当 Variant 容器去 vb6_VariantSetNothing。
' 现场: PhotoDemon pdButtonStrip.AddItem 的 `Set .btImages = Nothing` (btImages As pdDIB)。
'   语义层把 `As <项目类>` 的 UDT 成员记成 Variant (typeRefName 存类名)，C 侧却是
'   vb6_cls_pdDIB*。Set-Nothing 站只问 inferUdtFieldVb6Type==Variant 就落 VariantSetNothing，
'   往指针槽首 2 字节写 vt=9 (vb6_vtDispatch) ⇒ 槽变成 0x...0009；再在 +8 写 pdispVal=NULL
'   踩坏相邻字段。下游 `Is Nothing` 判 9≠NULL ⇒ 跳过 New ⇒ CreateBlank(me=9) 读
'   m_dibWidth 于 9+0x40=0x49 ⇒ AV read 0x49 (与冒烟 48091501938 逐字吻合)。
' 对照: Set-RHS 站 (cgen_setlet_set_rhs.inc D37) 早已按 udtFieldCTypeOfTarget 否决
'   `vb6_cls_*`，Set-Nothing 站漏了同款守卫。本刀补上，真 Variant 成员 (§11.275) 行为不变。

Private Type ButtonEntry
    btImages As ClsB719     ' 项目类对象字段 (C: vb6_cls_ClsB719*)
    btImageWidth As Long    ' 紧邻字段 —— VariantSetNothing 的 +8 写会踩它
    btImageHeight As Long
End Type

Private Type VariantEntry
    v As Variant            ' 真 Variant 成员 —— §11.275 行为必须保持
    n As Long
End Type

Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Public Sub Main()
    Dim e As ButtonEntry
    Dim arr() As ButtonEntry
    Dim ve As VariantEntry

    Say "B719-A=start"

    ' --- 格1: 裸 UDT 变量.项目类字段 = Nothing ( fresh NULL 槽 ) ---
    '   改前: VariantSetNothing 往空槽写 vt=9 ⇒ btImages=9 (非 NULL)。
    e.btImageWidth = 1234
    e.btImageHeight = 5678
    Set e.btImages = Nothing
    Say "B719-NULL=" & CStr(e.btImages Is Nothing)      ' 期望 True
    Say "B719-W=" & e.btImageWidth                       ' 期望 1234 (不被踩)
    Say "B719-H=" & e.btImageHeight                      ' 期望 5678

    ' --- 格2: 活对象放手 + 清槽 (腿③) ---
    Set e.btImages = New ClsB719
    e.btImages.m_val = 42
    Say "B719-LIVE=" & e.btImages.Ping                   ' 期望 42
    Set e.btImages = Nothing
    Say "B719-REL=" & CStr(e.btImages Is Nothing)        ' 期望 True
    Say "B719-W2=" & e.btImageWidth                      ' 期望 1234

    ' --- 格3: With 块内 .项目类字段 = Nothing (PD 现场同形) ---
    With e
        Set .btImages = New ClsB719
        .btImages.m_val = 7
        Say "B719-WITHLIVE=" & .btImages.Ping            ' 期望 7
        Set .btImages = Nothing
        Say "B719-WITHNULL=" & CStr(.btImages Is Nothing) ' 期望 True
    End With

    ' --- 格4: UDT 数组元素.项目类字段 = Nothing ---
    ReDim arr(0 To 1)
    Set arr(0).btImages = New ClsB719
    arr(0).btImages.m_val = 99
    Set arr(0).btImages = Nothing
    Say "B719-ARRNULL=" & CStr(arr(0).btImages Is Nothing) ' 期望 True
    ' PD 现场: Is Nothing 闸 → New → CreateBlank。改前 9≠NULL 跳过 New ⇒ me=9 崩。
    If (arr(1).btImages Is Nothing) Then Set arr(1).btImages = New ClsB719
    arr(1).btImages.m_val = 5
    Say "B719-GATE=" & arr(1).btImages.Ping              ' 期望 5

    ' --- 格5: 真 Variant 成员 (§11.275 对照, 行为不许变) ---
    Set ve.v = Nothing
    Say "B719-VARVT=" & VarType(ve.v)                    ' 期望 9 (vbObject)
    Say "B719-VARNULL=" & CStr(ve.v Is Nothing)          ' 期望 True
    Say "B719-VARN=" & ve.n                              ' 期望 0

    Say "B719-DONE"
End Sub