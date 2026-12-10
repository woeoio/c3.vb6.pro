VERSION 5.00
Begin VB.Form Form1
   Caption         =   "B733 main"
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

' b733 夹具 (第三十二刀) ——
'   Form_Load 里先 `Me.Scale (10, 20)-(100, 100)` 把**用户坐标系**挂上 (vbUser 那一档),
'   (b737 第三十六刀: 这里原来写的是 `Me.Scale 10, 20, 100, 100` —— 那个写法在真 VB6
'    6.00.9782 是**编译期语法错误**, 本仓以前收它 (= 比 VB6 宽松, 分叉 ①) ⇒ b737 起
'    改成 VB6 只认的那一种点对点写法; 四个数一字未改 ⇒ **发码逐字不变**。)
'   于是 ScaleLeft / ScaleTop 的真值是 10 / 20 —— 不是「恒 0」那种测不出差别的读数。
'   强类型那一路 (`Me.ScaleLeft`) 直发 RTL, 晚绑定那一路 (变量 / As Object) 走宿主模型;
'   两条路的读数必须**一致** (同一个事实一个答复)。
'   Timer 那一下把两路读 + 写侧读回依次跑完, 最后 Unload ⇒ 进程干净退出 (退出码 0)。
'   改前 (b733 之前): 晚绑定那一路第一发 `f.ScaleLeft` 就抛 438 ⇒ 进程死,
'   stdout 停在 B733-GET-SL, 退出码 438。
Private gTick As Long

Private Sub Form_Load()
    Me.Scale (10, 20)-(100, 100)
    Debug.Print "B733-STRONG-SL=" & CStr(Me.ScaleLeft)
    Debug.Print "B733-STRONG-ST=" & CStr(Me.ScaleTop)
    Debug.Print "B733-STRONG-CX=" & CStr(Me.CurrentX)
    Debug.Print "B733-STRONG-CY=" & CStr(Me.CurrentY)
    Debug.Print "B733-STRONG-DW=" & CStr(Me.DrawWidth)
End Sub

Private Sub t1_Timer()
    gTick = gTick + 1
    If gTick > 1 Then Exit Sub
    ' On Error Resume Next: 晚绑定那一路若抛 438 (改前的行为), 错误**在这一层**被接住
    ' ⇒ 三个探针各自被截断, 但流程照样走到 Unload ⇒ 进程**干净退出** (退出码 0),
    ' 不留一个挂着的窗口。判红由两处承担: 值那一组 needle 缺失 + stderr 里有
    ' [C3_HOST_438]。否则 (不兜) 改前那一档会**永远等下去** (夹具走不到 Unload),
    ' 回归测试就变成超时而不是失败。
    On Error Resume Next
    ProbeLocal
    ProbePic
    ModB733.ProbeGet Form1
    ModB733.ProbeCall Form1
    ModB733.ProbeWrite Form1
    On Error GoTo 0
    Unload Me
End Sub

' ④ GetProp 站: 接收者**类型已知** (PictureBox) 且发码表里没有这一枚
'   (kFormPseudoRows 把 scaleleft 标成 formOnly ⇒ PictureBox 那一档不答) ⇒
'   落 COM marker ⇒ 运行期 vb6_ComGetProp ⇒ 宿主模型 getprop 那一门。
'   前面三个形状 (窗体模块的局部变量 / ByVal f As Form / ByVal o As Object)
'   实测**都落 Call 站** ⇒ 这一枚是 GetProp 站唯一的运行时入口。
Private Sub ProbePic()
    Dim v As Variant
    Debug.Print "B733-PIC-SL"
    v = Picture1.ScaleLeft
    Debug.Print "B733-PIC-SL=" & CStr(v)
    Debug.Print "B733-PIC-DW"
    v = Picture1.DrawWidth
    Debug.Print "B733-PIC-DW=" & CStr(v)
End Sub

' ③ GetProp 站: 接收者装在**窗体模块里的局部变量**里 (b728 探针在 PD 现场读到的
'   正是 site=GetProp 这一站)。实测: 形参 (ByVal f As Form) 落 Call 站, 这里的
'   局部变量落 GetProp 站 ⇒ 两个门都得答, 少答一个就换一个写法又 438。
Private Sub ProbeLocal()
    Dim f As Form
    Set f = Form1
    Dim v As Variant
    Debug.Print "B733-LOCAL-SL"
    v = f.ScaleLeft
    Debug.Print "B733-LOCAL-SL=" & CStr(v)
    Debug.Print "B733-LOCAL-ST"
    v = f.ScaleTop
    Debug.Print "B733-LOCAL-ST=" & CStr(v)
    Debug.Print "B733-LOCAL-CX"
    v = f.CurrentX
    Debug.Print "B733-LOCAL-CX=" & CStr(v)
    Debug.Print "B733-LOCAL-CY"
    v = f.CurrentY
    Debug.Print "B733-LOCAL-CY=" & CStr(v)
    Debug.Print "B733-LOCAL-DW"
    v = f.DrawWidth
    Debug.Print "B733-LOCAL-DW=" & CStr(v)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Debug.Print "B733-DONE"
End Sub
