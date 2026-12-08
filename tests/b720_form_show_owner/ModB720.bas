Attribute VB_Name = "ModB720"
Option Explicit

' 第十九刀 (b720) 夹具 —— PhotoDemon Interface.bas:1246 同形:
'   Public Sub ShowPDDialog(ByRef dialogModality As Long, ByRef dialogForm As Form)
'       dialogForm.Show dialogModality, FormMain
'
' 两处缺陷各一格:
'   A (装箱): 接收者 ByRef As Form ⇒ 晚绑定; 第二实参是**窗体默认实例** Form1
'     ⇒ 发码 vb6_form_hwnd_Form1() (裸 HWND)。改前 comPackExpr 推 Variant ⇒
'     vb6_ComPackValue ⇒ _Generic default = vb6_VariantObject ⇒ vt=9/pdispVal=裸 HWND,
'     不包宿主包装器 ⇒ ComDropPackedHostArgs 认不得 ⇒ VariantClear 拿 HWND 当 vtable
'     ⇒ OLEAUT32 AV (PD 冒烟 48178934968: av read target=0x400b6 = FormMain.hWnd)。
'     改后交 vb6_ComPackObject ⇒ 现造 Vb6HostWrap ⇒ 收尾只 free 结构体, 不崩。
'   D (实参): 宿主 Show 以前整段丢 argv —— modality 硬编码 0、owner 不接。
'     改后接住 argv[0] 进模态循环、argv[1] 落 GW_OWNER。
'
' 运行期即主判据: OWNER0=1 (模态前主窗可用) → OWNER1=0 (模态中主窗被禁用)
'   → POST show (模态循环退出, 证明没崩也没卡死) → OWNER2=1 (退出后恢复)。
'   改前 A 缺失时进程在 PRE show 之后即 AV, POST/DONE 永不出现。

Private Declare Function IsWindowEnabled Lib "user32" (ByVal hWnd As Long) As Long

' 供对话框在自己的 Timer 里问「所有者此刻可用吗」(Declare 是 Private, 开个公开出口)
Public Function OwnerEnabled() As Long
    OwnerEnabled = IsWindowEnabled(Form1.hWnd)
End Function

Public Sub ShowPDDialog(ByRef dialogModality As Long, ByRef dialogForm As Form)
    Debug.Print "B720-PRE show"
    dialogForm.Show dialogModality, Form1
    Debug.Print "B720-POST show"
End Sub

Public Sub Main()
    Debug.Print "B720-A=start"
    Debug.Print "B720-OWNER0=" & OwnerEnabled()
    ShowPDDialog 1, Form2
    Debug.Print "B720-OWNER2=" & OwnerEnabled()
    Debug.Print "B720-DONE"
End Sub