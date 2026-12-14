' b725: 跨**两格**的错误栈 => 弹格判据不成立 => 死帧留下 (b723 续)
'
' 场景 (五层):
'   Main (On Error GoTo MH) -> Level1 (On Error GoTo H1)
'     -> Level2 (On Error GoTo 0) -> Level3 (On Error GoTo 0) -> Level4 (Err.Raise 5)
'
' · Level2 与 Level3 都**关掉自己的处理器** ⇒ 错误一路往外传到 Level1 的处理器。
'   (真机 VB6 口径: Level1 接住 => B725-MID=5。)
' · 这一跳 longjmp 跨过了 Level2 与 Level3 **两个装了帧的过程** ⇒ 它们在错误栈里
'   压过的那两格**没人弹**。
' · b723 的弹格判据是「栈顶那一格装的 jmp_ptr == 落点」⇒ 只能弹掉**一格**
'   (Level3 那一格) ⇒ **Level2 那一格留在栈顶** ⇒ Level1 退出时
'   vb6_RestoreErrState() 弹的是 **Level2 的那一格**(不是 Level1 自己的)
'   ⇒ 全局 vb6_error_jmp_ptr 被还原成 **Level1 自己那枚已失效的**帧
'   ⇒ 回到 Main 再报一次错 ⇒ longjmp 进死帧 ⇒ MSVC 抛
'   STATUS_LONGJUMP(0x80000026) ⇒ 内核包成 0xC000041D ⇒ 进程硬崩。
'
' 与 b723 夹具的差别只有一处: 中间多一层「自己也装了帧、且关闸」的过程 ——
' 正是 PD 那一跑踩到的那一族 (那里跨过去的是 ShowPDDialog 那枚**早就返回**的帧,
' 后来被 `On Error GoTo 0` 抄进了全局落点)。
'
' 修复后: 这一跳之前把「被跨过的那些格」一次弹干净 => Level1 退出时弹的是**自己
'         那一格** => Main 的处理器正常接住 => B725-MAIN=7 + B725-DONE=1。
' 修复前: 崩在第二次报错上 => B725-MAIN / B725-DONE 两枚**缺席**,
'         而前三枚 (B725-A / B725-MID / B725-B) 仍绿 => lesion 精确。
Option Explicit

Sub Main()
    On Error GoTo MainHandler

    Debug.Print "B725-A=start"

    Call Level1

    Debug.Print "B725-B=level1-returned"

    ' 第二次报错: 真机应由 Main 自己的处理器接住
    Err.Raise 7

    Debug.Print "B725-C=unreachable"
    Exit Sub

MainHandler:
    Debug.Print "B725-MAIN=" & Err.Number
    Debug.Print "B725-DONE=1"
    Exit Sub
End Sub

Sub Level1()
    On Error GoTo Level1Handler
    Call Level2
    Exit Sub

Level1Handler:
    Debug.Print "B725-MID=" & Err.Number
    Exit Sub
End Sub

Sub Level2()
    ' 关掉本过程自己的处理器 ⇒ 此后本过程里的错误往调用方(Level1)的处理器传
    On Error GoTo 0
    Call Level3
End Sub

Sub Level3()
    ' 再关一闸 ⇒ 错误继续往外传 (这一层才是 b723 那刀没弹干净的那一格)
    On Error GoTo 0
    Call Level4
End Sub

Sub Level4()
    Err.Raise 5
End Sub
