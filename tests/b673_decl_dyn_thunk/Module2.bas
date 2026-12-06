Attribute VB_Name = "Module2"
Option Explicit

' 与 Module1 重复声明同一个导出：惰性转发的定义全工程只能有一份（否则 LNK2005）。
Private Declare Function zzTick Lib "C:\Windows\System32\kernel32.dll" Alias "GetTickCount" () As Long

Public Function Tick2() As Long
    Tick2 = zzTick()
End Function

' 模块限定名调用别的模块里的公有 Declare：调用点直接发 vb6_dy_<库名>_<导出名>，不经过 Module1 头里
' 的包装 —— 转发定义必须是外链接，static 的话这里链不上。
Public Function PubTick() As Long
    PubTick = Module1.zzPubTick()
End Function
