Attribute VB_Name = "B651Use"
' 本夹子只看**编译**：OptHost.Run 里的接口槽调用必须带上 `_has_Cancel` 尾标记，
' 否则 cl 报 "function through pointer: too few arguments"。
' 运行期只打印 DONE —— 接口视图 → 具体实现的运行期链路是另一族，不在这里钉。
Option Explicit

Public Sub Main()
    Debug.Print "B651-DONE"
End Sub
