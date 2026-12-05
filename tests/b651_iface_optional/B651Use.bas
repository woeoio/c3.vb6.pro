Attribute VB_Name = "B651Use"
' 本夹子只钉**编译形状**：
'   1) OptHost.Run 里的接口槽调用必须带上 `_has_Cancel` 尾标记，
'      否则 cl 报 "function through pointer: too few arguments"（§56.57 已修）。
'   2) OptHost.AttachIface 的 `Set m_List = x`（x As IOpt）必须把入参当
'      vb6_ivref_IOpt* 原样写槽，不许铸成 `&((vb6_cls_IOpt*)x)->__iv_IOpt`（C2039）。
' 运行期顺带验证接口槽真的接上了：Run 返回 True。
Option Explicit

Public Sub Main()
    Dim h As OptHost
    Dim o As OptImpl
    Set h = New OptHost
    Set o = New OptImpl
    h.AttachIface o
    Debug.Print "B651-RUN=" & h.Run
End Sub
