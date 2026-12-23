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
    Debug.Print "B882-DONE"
End Sub