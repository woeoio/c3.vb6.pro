Attribute VB_Name = "ModB721"
Option Explicit

' 第二十刀 (b721) 夹具 —— 模态 Show 必须在窗体**被隐藏**时就返回, 不只是被销毁。
'
' PD 现场: Dialog_UITheme.frm:265-272 的 cmdBar_CancelClick / cmdBar_OKClick 都是
'   m_CmdBarAnswer = vbCancel / vbOK
'   Me.Hide                      <- 隐藏, 不是 Unload
' 而 DialogManager.bas:615-625 在 ShowDialog 返回后**立刻**读 DialogResult、
' 取新设置、Unload、写 HasSeenThemeDialog 偏好。
'
' 改前: vb6forms.c 的模态循环只有 `while (IsWindow(hwnd) && GetMessage(...))` 一个出口。
'   Me.Hide 只让窗体不可见、窗口仍在 ⇒ IsWindow 恒真; 而 GetMessage 会阻塞,
'   隐藏之后若再无消息, 循环条件永远没机会重算 ⇒ Show 永不返回。PD 首启因此永久卡在
'   「Theme and language」对话框上 (b720 修好装箱与实参之后, PD 正是停在这里)。
'   最小实证: 本夹具改前 12 秒不退出, stdout 停在 B721-OWNER1=0, POST/HIDDEN/OWNER2/DONE 全缺席。
'
' 改后: 派发之后认「曾可见 -> 变不可见」这一 transition 即 break。
'   守卫 seenVisible 是刻意的: ShowWindow 用 SW_SHOWDEFAULT (vb6forms.c:1883), 它以隐藏方式
'   启动进程时窗体压根不上屏; 那种情形保持改前行为 (等到 Unload), 不让 Show 空返回。
'   仓库的 exe 跑法与 PD 冒烟都是 -NoNewWindow (run_tests.ps1:720 / pd_smoke_probe.ps1:46)。
'
' 运行期即主判据 (8 格):
'   A=start -> OWNER0=1 (模态前主窗可用) -> PRE show -> OWNER1=0 (模态中主窗被禁用)
'   -> POST show (Me.Hide 就让 Show 返回了) -> HIDDEN=0 (窗体还活着但不可见)
'   -> OWNER2=1 (退出后所有者恢复) -> DONE
' 与 b720 夹具分工: 那份用 Unload Me (销毁出口), 本份用 Me.Hide (隐藏出口), 两条出口各守一份。
' 接收者仍是 ByRef As Form 的晚绑定形, 故本份同时是 b720 A/D 两处修复的累积护栏。

Private Declare Function IsWindowEnabled Lib "user32" (ByVal hWnd As Long) As Long

' 供对话框在自己的 Timer 里问「所有者此刻可用吗」(Declare 是 Private, 开个公开出口)
Public Function OwnerEnabled() As Long
    OwnerEnabled = IsWindowEnabled(Form1.hWnd)
End Function

Public Sub ShowPDDialog(ByRef dialogModality As Long, ByRef dialogForm As Form)
    Debug.Print "B721-PRE show"
    dialogForm.Show dialogModality, Form1
    Debug.Print "B721-POST show"
End Sub

Public Sub Main()
    Debug.Print "B721-A=start"
    Debug.Print "B721-OWNER0=" & OwnerEnabled()
    ShowPDDialog 1, Form2
    Debug.Print "B721-HIDDEN=" & CLng(Form2.Visible)
    Unload Form2
    Debug.Print "B721-OWNER2=" & OwnerEnabled()
    Debug.Print "B721-DONE"
End Sub