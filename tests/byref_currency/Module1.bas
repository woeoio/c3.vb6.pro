Attribute VB_Name = "Module1"
Option Explicit

' 账 #305 第四百卅九刀: byref_currency 守门件（转正自用户样本 Desktop\byref_currency）。
' 覆盖：ByRef / 隐式 ByRef / ByVal 标量回写、括号强制 ByVal、ByRef Currency 数组、
' Variant 装 Currency、以及 #3 裸 Debug.Print 与 #4 Debug.Print 尾分号（不换行）。
' 账 #305 §11.296 (第四百五十九刀): 残留 #1 (括号 ByVal, blade-441) 与 #2 (Currency 出字 /
' 字面量装箱, 本刀) 都已修 ⇒ 转正为运行期用例 (run_tests.ps1 的 byref_currency 两格)。
' 真机 VB6 读数 (ai/C3_DISPATCHABLE_OBJPTR_ARCH.md §13.8): 133.4567 / 143.4567 / 1.5 / 12.5 /
' 1 / 11 / 59.9997 True / 2.2 4.4 6.6 / Currency 6。唯一的约定差: Debug.Print 不仿 VB6 的
' 数字前导/尾随空格, 所以数组那行读回是 "2.24.46.6" (VB6 Immediate 窗口是 " 2.2  4.4  6.6 ")。

'========== 被测子过程 ==========
Public Sub AddTen(ByRef amount As Currency)
    amount = amount + 10@
End Sub

Public Sub AddTenImplicit(amount As Currency)
    amount = amount + 10@
End Sub

Public Sub AddTenByVal(ByVal amount As Currency)
    amount = amount + 10@
End Sub

Public Sub CalcTotal(ByVal qty As Long, ByVal price As Currency, _
                     ByRef total As Currency, ByRef ok As Boolean)
    total = qty * price
    ok = (total >= 0@)
End Sub

Public Sub ScaleArr(ByRef a() As Currency, ByVal k As Currency)
    Dim i As Long
    For i = LBound(a) To UBound(a)
        a(i) = a(i) * k
    Next i
End Sub

'========== 演示 ==========
Public Sub Demo1_Basic()
    Dim c As Currency
    c = 123.4567@
    AddTen c:          Debug.Print "VBC-BYREF="; c
    AddTenImplicit c:  Debug.Print "VBC-IMPLICIT="; c
    AddTenByVal c:     Debug.Print "VBC-BYVAL="; c
End Sub

Public Sub Demo2_TypeMismatch()
    Dim d As Double, v As Variant, c As Currency
    d = 1.5
    v = 2.5@
    AddTen CCur(d)
    Debug.Print "VBC-D-NOWRITE="; d
    c = CCur(v)
    AddTen c
    v = c
    Debug.Print "VBC-V="; v
End Sub

Public Sub Demo3_ParenthesesTrap()
    Dim c As Currency
    c = 1@
    AddTen (c)
    Debug.Print "VBC-PAREN="; c
    Call AddTen(c)
    Debug.Print "VBC-CALL="; c
End Sub

Public Sub Demo4_OutParams()
    Dim t As Currency, ok As Boolean
    CalcTotal 3, 19.9999@, t, ok
    Debug.Print "VBC-TOTAL="; t; " OK="; ok
End Sub

Public Sub Demo5_Array()
    Dim a(0 To 2) As Currency, i As Long
    a(0) = 1.1@: a(1) = 2.2@: a(2) = 3.3@
    ScaleArr a, 2@
    For i = 0 To 2: Debug.Print a(i);: Next i
    Debug.Print
End Sub

Public Sub Demo6_VariantInfo()
    Dim v As Variant
    v = 12.34@
    Debug.Print "VBC-VTYPE="; TypeName(v); "/"; VarType(v)
End Sub

Sub Main()
    Debug.Print String(40, "-")
    Demo1_Basic
    Demo2_TypeMismatch
    Demo3_ParenthesesTrap
    Demo4_OutParams
    Demo5_Array
    Demo6_VariantInfo
    Debug.Print "VBC-DONE"
End Sub
