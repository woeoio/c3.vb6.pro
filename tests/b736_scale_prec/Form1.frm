VERSION 5.00
Begin VB.Form Form1
   Caption         =   "B736 main"
   ClientHeight    =   1500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3200
   LinkTopic       =   "Form1"
   ScaleHeight     =   1500
   ScaleWidth      =   3200
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer t1
      Enabled         =   -1   'True
      Interval        =   300
      Left            =   2640
      Top             =   240
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' b736 夹具 (第三十五刀) ——
'   **值精度**: 这一族四个读出口上那处 `(int32_t)` 截断去掉 ⇒ 读出来的是用户设出来的
'   那个**小数**, 与 VB6 一致。值源本来就是 float (vb6_SetUserScale 存 float 的位图案),
'   截断只发生在**出口**那一层 ⇒ 本刀只动那四行。
'
'   坐标系用 **真 VB6 认的那一种写法** `Me.Scale (10.5, 20.25)-(100.5, 100.5)` (点对点),
'   ⇒ 这一族四枚的**真值**是:
'       ScaleLeft   = **10.5**
'       ScaleTop    = **20.25**
'       ScaleWidth  = 90        (100.5 - 10.5)
'       ScaleHeight = **80.25**  (100.5 - 20.25)
'   这组数**由真 VB6 6.00.9782 编译探针实测背书** (同一段写法, 同一组读数) ⇒ 本夹具是
'   这一族里**第一个真 VB6 编译得过去、跑得起来**的夹具 (b733 / b734 / b735 那三个夹具
'   用的 `Me.Scale 10, 20, 100, 100` 在真 VB6 是**编译期语法错误**)。
'
'   钉两件东西, 缺一不可:
'   ① **值**: 强类型那一路与晚绑定那一路 (局部变量 / As Form / As Object) 必须给出**同一个
'      小数** —— 同一个事实一个答复 (b733 §四 同一族的纪律)。
'   ② **型别**: 仍是 **Single** (b733 / b734 / b735 三刀翻出来的型别不许回潮)。
'
'   写侧钉**边界**: 本仓 RTL 对这四枚仍只有**读**出口 ⇒ 强类型与晚绑定两路都写不了 ⇒
'   晚绑定写落宿主模型那条「认不得就静默忽略」的路 ⇒ 写完读回仍是 10.5 / 20.25
'   (报 2 次 MEMBER_MISS ⇒ -MaxHostMiss 2 钉它)。
'
'   改前 (本机 A/B, x64 档): 值那一格被截成 10 / 20 / 90 / 80 ⇒ **3 枚值 needle 缺**
'   (ScaleWidth=90 那一枚两边相同, 型别那 16 枚也相同); 改后: 逐格命中。

Private gTick As Long

Private Sub Form_Load()
    Me.Scale (10.5, 20.25)-(100.5, 100.5)
    Dim v As Variant
    v = Me.ScaleLeft
    Debug.Print "B736-STRONG-SL=" & CStr(v)
    Debug.Print "B736-STRONG-SL-TYPE=" & TypeName(v)
    v = Me.ScaleTop
    Debug.Print "B736-STRONG-ST=" & CStr(v)
    Debug.Print "B736-STRONG-ST-TYPE=" & TypeName(v)
    v = Me.ScaleWidth
    Debug.Print "B736-STRONG-SW=" & CStr(v)
    Debug.Print "B736-STRONG-SW-TYPE=" & TypeName(v)
    v = Me.ScaleHeight
    Debug.Print "B736-STRONG-SH=" & CStr(v)
    Debug.Print "B736-STRONG-SH-TYPE=" & TypeName(v)
End Sub

Private Sub t1_Timer()
    gTick = gTick + 1
    If gTick > 1 Then Exit Sub
    ' On Error Resume Next: 万一某一路抛错, 错误**在这一层**被接住 ⇒ 各路探针各自被截断,
    ' 但流程照样走到 Unload ⇒ 进程**干净退出** (退出码 0), 不留一个挂着的窗口。
    On Error Resume Next
    ProbeLocal
    ModB736.ProbeGet Form1
    ModB736.ProbeCall Form1
    ModB736.ProbeWrite Form1
    On Error GoTo 0
    Unload Me
End Sub

' 局部变量形状: 接收者装在**窗体模块里的局部变量**里 (Dim f As Form)。
'   实测 (b733 那一轮的 stderr 读数): 窗体模块里的局部变量 / ByVal f As Form /
'   ByVal o As Object 三个形状**全部落 Call 站** ⇒ 宿主模型那一门必须答这一枚,
'   否则换一个写法就又 438。
Private Sub ProbeLocal()
    Dim f As Form
    Set f = Form1
    Dim v As Variant
    Debug.Print "B736-LOCAL-START"
    v = f.ScaleLeft
    Debug.Print "B736-LOCAL-SL=" & CStr(v)
    Debug.Print "B736-LOCAL-SL-TYPE=" & TypeName(v)
    v = f.ScaleTop
    Debug.Print "B736-LOCAL-ST=" & CStr(v)
    Debug.Print "B736-LOCAL-ST-TYPE=" & TypeName(v)
    v = f.ScaleWidth
    Debug.Print "B736-LOCAL-SW=" & CStr(v)
    Debug.Print "B736-LOCAL-SW-TYPE=" & TypeName(v)
    v = f.ScaleHeight
    Debug.Print "B736-LOCAL-SH=" & CStr(v)
    Debug.Print "B736-LOCAL-SH-TYPE=" & TypeName(v)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Debug.Print "B736-DONE"
End Sub
