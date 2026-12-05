Attribute VB_Name = "B629"
Option Explicit

' K386: `Set d.Item("k") = New X` 交给站点的值已经是按类生成的完整打包调用
' (`vb6_ComPack_X(实例)`, 经 __comObj 包装 + 移交销毁权), 不能再被套一层对象打包。
' 同一处还钉住两条相邻形状: 早期绑定 Dictionary 的 Item 写、以及默认成员写 `d("k")`。
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")

    Dim o As Object
    Set o = New B629Obj
    o.Name = "A"

    ' ① 立即 New: 打包权完全交给 vb6_ComPack_B629Obj
    Set d.Item("kB") = New B629Obj
    d.Item("kB").Name = "B"
    Debug.Print "B629A=" & d.Item("kB").Name

    ' ② 早期绑定接收者（Scripting.Dictionary 变量）
    Dim dd As Scripting.Dictionary
    Set dd = New Scripting.Dictionary
    Set dd.Item("kC") = o
    Debug.Print "B629B=" & dd.Item("kC").Name

    ' ③ 默认成员（无 .Item）
    Set d("kD") = o
    Debug.Print "B629C=" & d("kD").Name

    ' ④ 槽里的引用不随源变量放手而失效
    Set o = Nothing
    Debug.Print "B629D=" & dd.Item("kC").Name

    Debug.Print "B629-DONE"
End Sub