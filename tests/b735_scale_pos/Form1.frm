VERSION 5.00
Begin VB.Form Form1
   Caption         =   "B735 main"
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

' b735 夹具 (第三十四刀) ——
'   Form_Load 里先 `Me.Scale (10, 20)-(100, 100)` 把**用户坐标系**挂上 (vbUser 那一档),
'   于是 ScaleLeft / ScaleTop 的真值是 **10 / 20** (原点 = 起点, 见 vb6_Form_Scale:
'   `Scale (x1,y1)-(x2,y2)` ⇒ Left=x1 Top=y1 Width=x2-x1 Height=y2-y1) —— 不是「恒 0」
'   那种测不出差别的读数 (倒推出来的原点恒 0 正是那一味)。
'   (注: b737 第三十六刀起本夹具用 **VB6 只认的那一种写法** `Me.Scale (10, 20)-(100, 100)`;
'    原来那个 `Me.Scale 10, 20, 100, 100` 在真 VB6 是**编译期语法错误** (分叉 ①) ⇒
'    b737 起本仓也判语法错误 ⇒ 本夹具一并改成合法的写法; 四个数一字未改 ⇒ **发码逐字不变**。)
'
'   本夹具钉两件东西, 缺一不可:
'   ① **型别**: `TypeName(v)` 必须答 **Single** —— VB6 里 ScaleLeft / ScaleTop 是 Single。
'      强类型那一路的型别由**出口型别**决定: `vb6_GetScaleLeft` 的出口从 int32_t 翻成
'      float 之后, `v = Me.ScaleLeft` 装进 Variant 才是 Single (装箱口 vb6_VariantFromValue
'      按 **C 类型**分派: int32_t → VT_I4/Long, float → VT_R4/Single)。
'      晚绑定那一路由宿主模型答 (vb6_ho_setVariantSingle)。
'   ② **值**: 强类型那一路 (`Me.ScaleLeft`) 与晚绑定那一路 (局部变量 / As Form / As Object)
'      必须给出**同一个数** —— 同一个事实一个答复 (b733 §四 同一族的纪律)。
'
'   写侧钉**边界**: 本仓 RTL 对这四枚只有**读**出口 —— 唯一那个写入口是 Scale 方法
'   (vb6forms_draw.c 的 vb6_Form_Scale → vb6_SetUserScale, 一次性把四个数一起设)
'   ⇒ **强类型与晚绑定两路都写不了** ⇒ 晚绑定写落宿主模型那条「认不得就静默忽略」的路
'   (stderr 一次 MEMBER_MISS) ⇒ 写完读回仍是 10 / 20。
'   (VB6 里这四枚是 read/write Single 且**互相独立** —— 一手实测, 见 ai/VB6_SCALE_PROBE.md;
'    本仓写不了它们的理由是「只有读出口」, **不是**「必须一整套设」。)
'
'   Timer 那一下把各路读 + 写侧读回依次跑完, 最后 Unload ⇒ 进程干净退出 (退出码 0)。
'   改前 (b735 之前): 两路 TypeName 都答 "Long" (值都是 10 / 20 —— 值本来就在同一处权威)。
Private gTick As Long

Private Sub Form_Load()
    Me.Scale (10, 20)-(100, 100)
    Dim v As Variant
    Debug.Print "B735-STRONG-SL=" & CStr(Me.ScaleLeft)
    Debug.Print "B735-STRONG-ST=" & CStr(Me.ScaleTop)
    v = Me.ScaleLeft
    Debug.Print "B735-STRONG-SL-TYPE=" & TypeName(v)
    v = Me.ScaleTop
    Debug.Print "B735-STRONG-ST-TYPE=" & TypeName(v)
End Sub

Private Sub t1_Timer()
    gTick = gTick + 1
    If gTick > 1 Then Exit Sub
    ' On Error Resume Next: 万一某一路抛错, 错误**在这一层**被接住 ⇒ 各路探针各自被截断,
    ' 但流程照样走到 Unload ⇒ 进程**干净退出** (退出码 0), 不留一个挂着的窗口。
    On Error Resume Next
    ProbeLocal
    ModB735.ProbeGet Form1
    ModB735.ProbeCall Form1
    ModB735.ProbeWrite Form1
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
    Debug.Print "B735-LOCAL-START"
    v = f.ScaleLeft
    Debug.Print "B735-LOCAL-SL=" & CStr(v)
    Debug.Print "B735-LOCAL-SL-TYPE=" & TypeName(v)
    v = f.ScaleTop
    Debug.Print "B735-LOCAL-ST=" & CStr(v)
    Debug.Print "B735-LOCAL-ST-TYPE=" & TypeName(v)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Debug.Print "B735-DONE"
End Sub
