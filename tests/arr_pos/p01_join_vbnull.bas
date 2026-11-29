' 正例 (第二百六十四刀 §11.246): `Join(vbNull, ",")` 真 VB6 **编得过** —— 首参是标量常量,
' 运行期才 raise 13 (全表 .temp/k246p P407..P412)。旧口径把它当 VB3043 编译期拒, 与真机相反:
' `UBound(vbNull)` 才是编译期「缺少数组」, 那一支仍留在 tests\arr_neg\n01_ubound_vbnull.bas。
Option Explicit

Public Sub Main()
    Debug.Print "["; Join(vbNull, ","); "]"
End Sub