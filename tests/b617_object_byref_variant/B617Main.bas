Attribute VB_Name = "B617Main"
Option Explicit

' filterList 刀 (第 349 格): 对象变量递进**无型 ByRef 形参**。
' `Sub AddAryItem.subItems(i) = si` / `push t, rs(x)` 那一族都靠这条:
' 早绑定接口变量与晚绑定 Object 变量都要按 VT_DISPATCH 装箱 (不是按值拷指针),
' 体里 `v.Add`/`TypeName(v)` 直接落到同一个对象上。
' 真 VB6 读数: 形参里 VarType=9, TypeName=Dictionary, 写通过后在调用方可见。
Private Sub Take(ByRef v As Variant, ByVal key As String)
    Debug.Print "617-in-vt=" & VarType(v) & "|tn=" & TypeName(v)
    v.Add key, 7
End Sub

Private Sub Touch(ByRef v)
    Debug.Print "617-untyped-vt=" & VarType(v) & "|tn=" & TypeName(v)
End Sub

Public Sub Main()
    Dim d As Object
    Dim v As Variant

    Set d = CreateObject("Scripting.Dictionary")
    Take d, "from-param"
    Debug.Print "617-a=" & d.Count & "|" & CStr(d("from-param"))

    Set v = d
    Take v, "second"
    Debug.Print "617-b=" & d.Count & "|" & CStr(v.Count) & "|" & CStr(d("second"))

    Touch d
    Debug.Print "617-c=" & TypeName(d)
End Sub