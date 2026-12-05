Attribute VB_Name = "ShadowNames"
Option Explicit
' 账 (Outlook2013 启动崩溃): 这枚 Public 成员的名字与 vbp 引用类型库中 coclass
' `NewTabCtl.NewTab` 的**短名**相同。跨模块注入后它会占住裸键 `NewTab`,
' 让 `lookupDotted("NewTabCtl.NewTab")` 的第二跳拿到 Property 而不是 ComClass。
' 修复要求: .frm 控件类型名解析**类型库优先** (lookupControlComClass).
Public Property Get NewTab() As Object
    Set NewTab = Nothing
End Property
