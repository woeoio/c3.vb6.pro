Attribute VB_Name = "ModB882"
Option Explicit

' b882: DoEvents 在连续短突发空队列里不应每次固定睡 10ms。
' 旧 vb6_DoEvents 空队列每次 MsgWaitForMultipleObjects(..., 10)（实测 ~15.6ms/次），
' CompositionNodes 逐行渲染的 ~3000 次 DoEvents 因此耗 47s。这里量 1000 次空 DoEvents：
' 修复后 < 0.5s；旧实现约 15.8s。
Public Sub Main()
    Dim i As Long
    Dim t As Double
    Dim ms As Long
    t = Timer
    For i = 1 To 1000
        DoEvents
    Next
    ms = CLng((Timer - t) * 1000)
    Debug.Print "B882-MS=" & CStr(ms)
    If ms < 500 Then
        Debug.Print "B882-FAST=1"
    Else
        Debug.Print "B882-FAST=0"
    End If

    ' 阶段2: 调用方不做实际工作、连续紧轮询空转超过阈值时必须恢复等待节流，
    ' 否则像 XMLHTTP 异步下载那样 5001 次 polls 会在 ~0.5s 内烧完而被误判超时。
    ' 阶段1已累计 1000 次空转，这里再紧轮询 3150 次跨过 4096 阈值，后段每次约 15ms。
    t = Timer
    For i = 1 To 3150
        DoEvents
    Next
    ms = CLng((Timer - t) * 1000)
    Debug.Print "B882-WAIT-MS=" & CStr(ms)
    If ms >= 20 Then
        Debug.Print "B882-WAIT=1"
    Else
        Debug.Print "B882-WAIT=0"
    End If
    Debug.Print "B882-DONE"
End Sub