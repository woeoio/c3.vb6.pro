Attribute VB_Name = "B618Main"
Option Explicit

' filterList 刀 (第 350 格): ParamArray 形参的 For Each。
'
' 曾经 codegen 判不出 ParamArray 是数组 ⇒ 掉进 COM 枚举分支, 发成
' `vb6_ForEach_InitVariant(&subItems)` (SAFEARRAY** 被当 VARIANT* 读) ⇒ 枚举不终止。
' 实测 ucFilterList.AddItem 的 `For Each si In subItems` 把新建 ListItem 写到
' 32767 个子项, 宿主启动白屏 15 秒 (账 042)。
'
' 真 VB6 读数 (本夹具口径):
'   3 个实参 → 3 轮, 元素按传入顺序; 2 个 → 2 轮; 0 个 → 0 轮 (UBound = -1);
'   循环体自增的下标从 0 起, 与实参位置一一对应。

Private Function JoinPA(ParamArray a()) As String
    Dim v, s As String, n As Long
    For Each v In a
        s = s & "[" & CStr(v) & "]"
        n = n + 1
    Next
    JoinPA = n & "|" & s
End Function

Private Function IndexPA(ParamArray a()) As String
    Dim i As Long, v, s As String
    For Each v In a
        s = s & i & "=" & CStr(v) & ";"
        i = i + 1
    Next
    IndexPA = i & "|" & s
End Function

Public Sub Main()
    Debug.Print "618-a=" & JoinPA(1, 2, 3)
    Debug.Print "618-b=" & JoinPA("x", "y")
    Debug.Print "618-c=" & JoinPA()
    Debug.Print "618-d=" & IndexPA("p", "q", "r")
End Sub