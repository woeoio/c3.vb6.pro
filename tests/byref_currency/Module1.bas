Attribute VB_Name = "Module1"
Option Explicit

' 账 #305 第四百卅九刀: byref_currency 守门件（转正自用户样本 Desktop\byref_currency）。
' 覆盖：ByRef / 隐式 ByRef / ByVal 标量回写、括号强制 ByVal、ByRef Currency 数组、
' Variant 装 Currency、以及 #3 裸 Debug.Print 与 #4 Debug.Print 尾分号（不换行）。
' 本件先作 emit-shape + compile 门锁发码形状；运行时与 VB6 的严格全等需等残留 #1/#2
' (括号 ByVal / Currency 建模) 修好再加（见 ai/C3_DISPATCHABLE_OBJPTR_ARCH.md §12/§13.8）。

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
