VERSION 5.00
Begin VB.Form Form1
   Caption         =   "B734 main"
   ClientHeight    =   1500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3200
   LinkTopic       =   "Form1"
   ScaleHeight     =   1500
   ScaleWidth      =   3200
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture1
      Height          =   1200
      Left            =   240
      Top             =   240
      Width           =   1800
   End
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

' b734 夹具 (第三十三刀) ——
'   Form_Load 里先 `Me.Scale (10, 20)-(100, 100)` 把**用户坐标系**挂上 (vbUser 那一档),
'   (b737 第三十六刀: 这里原来写的是 `Me.Scale 10, 20, 100, 100` —— 那个写法在真 VB6
'    6.00.9782 是**编译期语法错误**, 本仓以前收它 (= 比 VB6 宽松, 分叉 ①) ⇒ b737 起
'    改成 VB6 只认的那一种点对点写法; 四个数一字未改 ⇒ **发码逐字不变**。)
'   于是 ScaleWidth / ScaleHeight 的真值是 **90 / 80** (跨度 = 终点 - 起点, 见
'   vb6forms_draw.c 的 vb6_Form_Scale) —— 不是「恒 0」那种测不出差别的读数, 也
'   不是「客户区缇」那种与用户坐标系无关的读数。
'
'   本夹具钉两件东西, 缺一不可:
'   ① **值**: 强类型那一路 (`Me.ScaleWidth`) 与晚绑定那一路 (局部变量 / As Form /
'      As Object) 必须给出**同一个数** —— 同一个事实一个答复 (b733 §四 同一族的纪律)。
'   ② **型别**: `TypeName(v)` 必须答 **Single** —— VB6 里 ScaleWidth / ScaleHeight 是
'      Single。强类型那一路的型别由**出口型别**决定: `vb6_GetScaleWidth` 的出口从
'      int32_t 翻成 float 之后, `v = Me.ScaleWidth` 装进 Variant 才是 Single
'      (装箱口 vb6_VariantFromValue 按 **C 类型**分派: int32_t → Long, float → Single)。
'      晚绑定那一路由宿主模型答 (vb6_ho_setVariantSingle)。
'
'   写侧钉**只读边界**: VB6 里 ScaleWidth / ScaleHeight 是运行时只读属性 ⇒ 晚绑定写
'   不该落下去 ⇒ 写完读回仍是 90 / 80 (写侧刻意不接 ⇒ 报一次 MEMBER_MISS)。
'
'   Timer 那一下把各路读 + 写侧读回依次跑完, 最后 Unload ⇒ 进程干净退出 (退出码 0)。
'   改前 (b734 之前): 晚绑定那一路 `o.ScaleWidth` 落到末尾 vb6_ho_report438 ⇒ 抛
'   VB6 原生 438; 强类型那一路的 TypeName 答 "Long"。
Private gTick As Long

Private Sub Form_Load()
    Me.Scale (10, 20)-(100, 100)
    Dim v As Variant
    Debug.Print "B734-STRONG-SW=" & CStr(Me.ScaleWidth)
    Debug.Print "B734-STRONG-SH=" & CStr(Me.ScaleHeight)
    v = Me.ScaleWidth
    Debug.Print "B734-STRONG-SW-TYPE=" & TypeName(v)
    v = Me.ScaleHeight
    Debug.Print "B734-STRONG-SH-TYPE=" & TypeName(v)
End Sub

Private Sub t1_Timer()
    gTick = gTick + 1
    If gTick > 1 Then Exit Sub
    ' On Error Resume Next: 晚绑定那一路若抛 438 (改前的行为), 错误**在这一层**被接住
    ' ⇒ 各路探针各自被截断, 但流程照样走到 Unload ⇒ 进程**干净退出** (退出码 0),
    ' 不留一个挂着的窗口。判红由两处承担: 值/型别那一组 needle 缺失 + stderr 里有
    ' [C3_HOST_438]。否则 (不兜) 改前那一档会**永远等下去** (夹具走不到 Unload),
    ' 回归测试就变成超时而不是失败。
    On Error Resume Next
    ProbeLocal
    ProbeCtrl
    ModB734.ProbeGet Form1
    ModB734.ProbeCall Form1
    ModB734.ProbeWrite Form1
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
    Debug.Print "B734-LOCAL-START"
    v = f.ScaleWidth
    Debug.Print "B734-LOCAL-SW=" & CStr(v)
    Debug.Print "B734-LOCAL-SW-TYPE=" & TypeName(v)
    v = f.ScaleHeight
    Debug.Print "B734-LOCAL-SH=" & CStr(v)
    Debug.Print "B734-LOCAL-SH-TYPE=" & TypeName(v)
End Sub

' 已知类型的控件形状: PictureBox.ScaleWidth 走**强类型**那一路 (kFormPseudoRows 的
'   通用段有 scalewidth 这一行 ⇒ PictureBox 也答) ⇒ 它的**型别**由同一个出口型别
'   决定 ⇒ 这一格是「出口翻成 float ⇒ 强类型那一路也变 Single」的证人。
'   它的**值**与 DPI 相关 (客户区缇换算), 不作断言; 只断「非零」。
Private Sub ProbeCtrl()
    Dim v As Variant
    Debug.Print "B734-CTRL-START"
    v = Picture1.ScaleWidth
    Debug.Print "B734-CTRL-SW-TYPE=" & TypeName(v)
    If v > 0 Then
        Debug.Print "B734-CTRL-SW-POS=1"
    Else
        Debug.Print "B734-CTRL-SW-POS=0"
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Debug.Print "B734-DONE"
End Sub
