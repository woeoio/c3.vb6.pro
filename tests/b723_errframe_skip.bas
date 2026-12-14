' b723: 错误栈错位一格 -> 死帧 longjmp (账 §56.71 续)
'
' 场景 (四层):
'   Main (On Error GoTo MH) -> Level1 (On Error GoTo H1) -> Level2 (On Error GoTo 0) -> Level3 (Err.Raise 5)
'
' · Level2 的 `On Error GoTo 0` 关掉本过程自己的处理器 ⇒ 错误往外传给 Level1 的处理器
'   (真机 VB6 口径: Level1 接住 ⇒ B723-MID=5)。
' · longjmp 跨过了 Level2 的栈帧 ⇒ Level2 在错误栈里压过的那一格**没人弹**。
' · Level1 退出时 `vb6_RestoreErrState()` 弹错一格 ⇒ 全局 `vb6_error_jmp_ptr`
'   停在 **Level1 自己那枚已失效的** vb6_local_err_jmp 上。
' · 回到 Main 再报一次错 ⇒ longjmp 进死帧 ⇒ MSVC 抛 STATUS_LONGJUMP(0x80000026)
'   ⇒ 内核包成 0xC000041D ⇒ 进程硬崩 (实测 0xC00000FF / 0xC0000028 两种形态)。
'
' 修复后: 这一跳之前先把「被跨过的那一格」弹掉 ⇒ Main 的处理器正常接住
'         ⇒ B723-MAIN=7 + B723-DONE=1。
'
' 修复前: 崩在第二次报错上 ⇒ B723-MAIN / B723-DONE 两枚**缺席**,
'         而前三枚 (B723-A / B723-MID / B723-B) 仍绿 ⇒ lesion 精确。
Option Explicit

Sub Main()
    On Error GoTo MainHandler

    Debug.Print "B723-A=start"

    Call Level1

    Debug.Print "B723-B=level1-returned"

    ' 第二次报错: 真机应由 Main 自己的处理器接住
    Err.Raise 7

    Debug.Print "B723-C=unreachable"
    Exit Sub

MainHandler:
    Debug.Print "B723-MAIN=" & Err.Number
    Debug.Print "B723-DONE=1"
    Exit Sub
End Sub

Sub Level1()
    On Error GoTo Level1Handler
    Call Level2
    Exit Sub

Level1Handler:
    Debug.Print "B723-MID=" & Err.Number
    Exit Sub
End Sub

Sub Level2()
    ' 关掉本过程自己的处理器 ⇒ 此后本过程里的错误往调用方(Level1)的处理器传
    On Error GoTo 0
    Call Level3
End Sub

Sub Level3()
    Err.Raise 5
End Sub
