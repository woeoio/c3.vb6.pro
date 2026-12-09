Attribute VB_Name = "ModB722"
Option Explicit

' b722 取证夹具 —— PhotoDemon 输入子类化链的最小复刻 (本份只取证, 不改编译器)
'
' PD 真实链 (逐站有据):
'   pdButton.ctl:499          ucSupport.RegisterControl UserControl.hWnd, True  (UserControl_Initialize)
'   pdUCSupport.cls:231       VBHacks.StartSubclassing m_hWnd, Me
'   VB_Hacks.bas:784          SetWindowSubclass(hWnd, AddressOf SubclassProc, ObjPtr(Thing), 0)
'   VB_Hacks.bas:800          SubclassProc = uIdSubclass.WindowMsg(...)
'   pdInputMouse.cls:956-958  m_MouseMoveCount < 3 ⇒ RaiseEvent ClickCustom
'
' b690 已证「窗体自己 Implements ISubclass + 同一条 ObjPtr/AddressOf 往返」是通的
' (B690-SETSUB=1 / B690-SUBCLASS=737)。本份只摆出 PD 与 b690 的两处差别:
'   (甲) 实现者是**类实例** (PD 是 pdUCSupport 类, 不是窗体)
'   (乙) 目标是 **UC 宿主窗**, hwnd 取自 UC 内部的 UserControl.hWnd
' 判读: 主窗对照臂收得到而 UC 收不到 ⇒ 差别落在 (乙); 两者都收不到 ⇒ 落在 (甲)。
'
' 起因 (冒烟 run 48207786355): 几何法认对 cmdOK/cmdCancel 并送出 WM_LBUTTONDOWN/UP,
' SendMessage 及时返回 (⇒ PD 主线程确实派发了这条消息), 但对话框没关, 补 VK_RETURN 也没用。
' 鼠标与键盘同走这条中央子类化路 ⇒ 两条同时失效与「链子在同一处断」一致。

' 指针档一律 LongPtr (与 b690_form_implements/Mod690.bas:15-21 同一口径)。
' 原先 pfnSubclass / uIdSubclass 写 As Long —— x86 侥幸 (指针 4 字节), **x64 把回调地址与
' ObjPtr 交出的实例指针砍成 32 位** ⇒ 子类化链里跳进截断地址 ⇒ 0xC0000005。
' 本夹具要在双架构都跑运行期判据, 故按标准做法改 LongPtr, 不再只判 x86。
Public Declare Function SetWindowSubclass Lib "comctl32" Alias "#410" (ByVal hWnd As LongPtr, ByVal pfnSubclass As LongPtr, ByVal uIdSubclass As LongPtr, ByVal dwRefData As LongPtr) As Long
Public Declare Function RemoveWindowSubclass Lib "comctl32" Alias "#412" (ByVal hWnd As LongPtr, ByVal pfnSubclass As LongPtr, ByVal uIdSubclass As LongPtr) As Long
Public Declare Function DefSubclassProc Lib "comctl32" Alias "#413" (ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare Function SendMessageLong Lib "user32" Alias "SendMessageA" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare Function GetWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal wCmd As Long) As LongPtr
Private Declare Function GetClassNameA Lib "user32" (ByVal hWnd As LongPtr, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long

Public Const WM_LBUTTONDOWN As Long = &H201
Public Const WM_LBUTTONUP As Long = &H202
Private Const GW_CHILD As Long = 5
Private Const GW_HWNDNEXT As Long = 2

Public g_FormHits As Long
Public g_UcHits As Long
Public g_RealHits As Long
Public g_UcHwnd As LongPtr
Public g_SetSubForm As Long
Public g_SetSubUc As Long
Public g_SetSubReal As Long
Public g_ChainHits As Long
Public g_BarHits As Long

' 保活: PD 靠 ucSupport 成员持有; 这里用模块级变量, 免得钩子被回收后回调拿到死指针
Private m_FormHook As clsHook
Private m_UcHookA As clsHook
Private m_UcHookB As clsHook
Private m_UcHookN As Long
Private m_RealHook As clsHook

' 与 VB_Hacks.bas:799 同形: 第 5 参以 As ISubclass 收回 ObjPtr 交出去的那根整数
Public Function SubclassProc(ByVal hWnd As LongPtr, ByVal uiMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr, ByVal uIdSubclass As ISubclass, ByVal dwRefData As LongPtr) As LongPtr
    If uiMsg = WM_LBUTTONDOWN Or uiMsg = WM_LBUTTONUP Then
        Debug.Print "B722-PROC-IN msg=" & uiMsg & " ptr=" & ObjPtr(uIdSubclass)
    End If
    SubclassProc = uIdSubclass.WindowMsg(hWnd, uiMsg, wParam, lParam, dwRefData)
    If uiMsg = WM_LBUTTONDOWN Or uiMsg = WM_LBUTTONUP Then
        Debug.Print "B722-PROC-OUT msg=" & uiMsg
    End If
End Function

' 与 VB_Hacks.bas:783 同形: ByVal Thing As ISubclass → ObjPtr(Thing)
Public Function Attach(ByVal h As LongPtr, ByVal x As ISubclass) As Long
    Attach = SetWindowSubclass(h, AddressOf SubclassProc, ObjPtr(x), 0)
End Function

Public Sub RegisterForm(ByVal h As LongPtr)
    Set m_FormHook = New clsHook
    m_FormHook.SetTag 1
    g_SetSubForm = Attach(h, m_FormHook)
End Sub

' UC 内部在 Initialize 里调这一支 (pdButton.ctl:499 同形)
Public Sub RegisterUC(ByVal h As LongPtr)
    ' 现在有两枚 UcProbe (窗体上一枚、UcBar 里一枚), 读数只记**第一枚**(顶层那枚);
    ' 钩子则每枚都挂且**各留一份保活** (PD 靠每枚 UC 自己的 ucSupport 成员保活),
    ' 否则第二枚会把第一枚释放掉, 子类化链里留死指针。
    If g_UcHwnd = 0 Then g_UcHwnd = h
    m_UcHookN = m_UcHookN + 1
    If m_UcHookN = 1 Then
        Set m_UcHookA = New clsHook
        m_UcHookA.SetTag 2
        g_SetSubUc = Attach(h, m_UcHookA)
    ElseIf m_UcHookN = 2 Then
        Set m_UcHookB = New clsHook
        m_UcHookB.SetTag 2
        g_SetSubUc = Attach(h, m_UcHookB)
    End If
End Sub

Public Sub RegisterReal(ByVal h As LongPtr)
    Set m_RealHook = New clsHook
    m_RealHook.SetTag 3
    g_SetSubReal = Attach(h, m_RealHook)
End Sub

Public Function ClsOf(ByVal h As LongPtr) As String
    Dim buf As String, n As Long
    buf = String$(64, 0)
    n = GetClassNameA(h, buf, 64)
    If n > 0 Then ClsOf = Left$(buf, n)
End Function

Public Sub SendClick(ByVal h As LongPtr)
    SendMessageLong h, WM_LBUTTONDOWN, 0, 0
    SendMessageLong h, WM_LBUTTONUP, 0, 0
End Sub

' 四跳链的终点计数: clsMouse → clsSupport → UcProbe → Form1.ucProbe1_Click
Public Sub NoteChainHit()
    g_ChainHits = g_ChainHits + 1
    Debug.Print "B722-FORM-CLICK n=" & g_ChainHits
End Sub

' 孙辈臂的终点计数: clsMouse → clsSupport → UcProbe(子) → UcBar(父) → Form1
Public Sub NoteBarHit()
    g_BarHits = g_BarHits + 1
    Debug.Print "B722-FORM-BARCLICK n=" & g_BarHits
End Sub

Public Sub Main()
    Debug.Print "B722-A=start"
    Load Form1
    Debug.Print "B722-SETSUBFORM=" & g_SetSubForm
    Debug.Print "B722-SETSUBUC=" & g_SetSubUc
    Debug.Print "B722-UCHWND=" & g_UcHwnd
    Debug.Print "B722-FORMHWND=" & Form1.hWnd

    ' 主窗的真实子窗里, 认 UC 宿主那一枚 (类名 VB6_UserControlHost)
    Dim real As LongPtr, c As LongPtr, n As Long
    c = GetWindow(Form1.hWnd, GW_CHILD)
    Do While c <> 0 And n < 8
        Debug.Print "B722-CHILD" & n & "=" & c & " cls=" & ClsOf(c)
        If ClsOf(c) = "VB6_UserControlHost" And real = 0 Then real = c
        c = GetWindow(c, GW_HWNDNEXT)
        n = n + 1
    Loop
    Debug.Print "B722-REALHWND=" & real
    If real = g_UcHwnd Then
        Debug.Print "B722-EQ=1"
    Else
        Debug.Print "B722-EQ=0"
    End If

    ' 对照臂: 主窗 (类实例钩子)
    SendClick Form1.hWnd
    Debug.Print "B722-FORMHITS=" & g_FormHits
    Debug.Print "B722-CHAIN0=" & g_ChainHits

    ' UC 内部报出来的 hwnd
    SendClick g_UcHwnd
    Debug.Print "B722-UCHITS=" & g_UcHits
    Debug.Print "B722-CHAIN1=" & g_ChainHits

    ' 真实 UC 宿主窗
    If real <> 0 Then
        RegisterReal real
        Debug.Print "B722-SETSUBREAL=" & g_SetSubReal
        SendClick real
        Debug.Print "B722-REALHITS=" & g_RealHits
        Debug.Print "B722-CHAIN2=" & g_ChainHits
    Else
        Debug.Print "B722-SETSUBREAL=-1"
        Debug.Print "B722-REALHITS=-1"
    End If
    ' 孙辈臂: 设计期子 UC 嵌在父 UC 里 (PD: cmdOK 在 pdCommandBarMini 内)
    Dim barH As LongPtr, inner As LongPtr
    barH = Form1.BarHwnd
    Debug.Print "B722-BARHWND=" & barH
    inner = GetWindow(barH, GW_CHILD)
    Debug.Print "B722-INNERHWND=" & inner & " cls=" & ClsOf(inner)
    SendClick inner
    Debug.Print "B722-BARHITS=" & g_BarHits
    Debug.Print "B722-DONE"
    Unload Form1
End Sub