Attribute VB_Name = "ModB732"
Option Explicit

' b732 夹具 —— 「未处理错误交回宿主」的第一段。
'
' 病根 (b727 §七 / b729 §六 / b730 §五 / b731 §八 四处点名, 一直挂着): 两个 raise 出口在
'   「没人接住」时直接 ExitProcess(errNum) / exit(errNum) ⇒ **报错即杀进程**。
'   在 PD 那种大工程里, 宿主模型的一枚缺口 (例如晚绑定读到一个不认识的成员 ⇒ 438)
'   就能把整个应用带走 —— 与死帧机制无关, 是另一条独立的硬伤。
'
' 本夹具的判据 (运行期, 7 格):
'   A=start → MAIN-RAISE (主泵那一层抛未处理错误) → MAIN-SURVIVED (**宿主接住了, 应用还活着**)
'   → MODAL-RAISE (模态泵那一层再抛一枚) → MODAL-SURVIVED → MAIN-AFTER-MODAL → DONE
' 改前 (真 VB6 口径 / 改前的 C3): 第一枚 raise 之后进程就死了 ⇒ 只有 A=start 与 MAIN-RAISE
'   两格, 退出码 = 5 (Err.Raise 5 的号)。改后: 七格逐格命中, 退出码 0。
'
' 另有一格用 C3_HOST_ERR_VB6=1 跑 (宿主模型开关): 那时按 **VB6 口径** 报完就结束进程 ⇒
'   退出码 = 5, 且 MAIN-SURVIVED 缺席 —— 证明那个开关真的把口径切回去了。
Public Sub Main()
    Debug.Print "B732-A=start"
    Form1.Show
End Sub
