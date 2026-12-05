Attribute VB_Name = "B616Main"
Option Explicit

' filterList 刀 (第 349 格): 按 CLSID 建出来的对象, TypeName 要答 ProgID 的类名。
' filterList 的 LoadRecordset 入口就是 `If TypeName(rs) <> "Recordset" Then Exit Function`,
' 此前 vb6_NewObjectClsid 不登记类名 ⇒ TypeName 答空 ⇒ 整条加载静默退出。
' 真 VB6 读数: Dictionary / 空对象("Nothing") / 变体里的对象同名。
Public Sub Main()
    Dim d As Object
    Dim v As Variant
    Dim x As Object

    Set d = CreateObject("Scripting.Dictionary")
    Debug.Print "616-a=" & TypeName(d)

    d.Add "k", 1
    Debug.Print "616-b=" & TypeName(d) & "|" & CStr(d("k"))

    Set x = Nothing
    Debug.Print "616-c=" & TypeName(x)

    Set v = d
    Debug.Print "616-d=" & TypeName(v) & "|" & VarType(v)
End Sub