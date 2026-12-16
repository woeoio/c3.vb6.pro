Attribute VB_Name = "AsmIdent"
' ai/vb-asm-extension-spec 兼容性刀 (账 #305 第四百卅七刀): `asm` 是「上下文关键字」。
' VB6 里 ASM 可作变量/数组名 (CTimer.cls 即 `Dim ASM(0 To (CODE_SIZE - 1)) As Byte` +
' `ASM(i) = &H..`)。本夹具把 ASM 标识符形态与一个真 Asm 块放进同一模块共存, 锁死两件事:
'   1) 若有人把 asm 重新登记成硬关键字 -> 本文件编译即失败 (Test-Vbp 报 BUILD-FAIL);
'   2) 上下文消歧不把 `ASM(...)=` / `ASM=` 误读成 Asm 语句, 也不漏掉真 `Asm ... End Asm`。
Option Explicit

' 真 Asm 块 (关键字形态), 返回常量 47 —— 与下面 Main 里的 ASM 标识符形态同模块共存
Private Function AsmFortySeven() As Long
    Asm
        mov eax, 47
    End Asm
End Function

Sub Main()
    Dim ASM(0 To (4 - 1)) As Byte        ' 括号上界 + 名 ASM: CTimer.cls 的原始形态
    Dim ASMscalar As Long
    Dim k As Long
    Dim s As Long
    For k = 0 To 3
        ASM(k) = CByte(k + 1)
    Next k
    For k = 0 To 3
        s = s + ASM(k)                   ' 1+2+3+4 = 10
    Next k
    ASMscalar = s * 100 + AsmFortySeven()   ' 10*100 + 47 = 1047
    Debug.Print "ASMI-ARR:" & s
    Debug.Print "ASMI-VAL:" & ASMscalar
    Debug.Print "ASMI-DONE"
End Sub
