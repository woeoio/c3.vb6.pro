Attribute VB_Name = "M"
Option Explicit

' 第405格夹具: 晚绑定属性/默认成员交回 Variant, 其上的成员访问必须按对象续链。
' VBMAN 的公有对象字段在类型库里是 VT_VARIANT 属性 —— `ctx.Request.QueryString("id")`
' 就是这一形; 这里用 Scripting.Dictionary 造同形的两条链 (不依赖 VBMAN)。
Sub Main()
    Dim d As Object, e As Object
    Set d = CreateObject("Scripting.Dictionary")
    Set e = CreateObject("Scripting.Dictionary")
    d.Add "k", e
    d.Item("k").Add "a", 1
    Debug.Print "B645-1="; d.Item("k").Item("a")
    Debug.Print "B645-2="; TypeName(d.Item("k"))

    Dim h As Object
    Set h = CreateObject("Scripting.Dictionary")
    h.Add "child", e
    h("child").Add "b", 2
    Debug.Print "B645-3="; h("child").Item("b")

    ' 属性读后再链方法 (VBMAN Response.Text 同形: 成员是方法不是属性)
    d.Item("k").Remove "a"
    Debug.Print "B645-4="; d.Item("k").Count
    Debug.Print "B645-DONE"
End Sub
