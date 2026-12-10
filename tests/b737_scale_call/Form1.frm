VERSION 5.00
Begin VB.Form Form1
   Caption         =   "B737 call"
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

' b737 (第三十六刀) 夹具 —— Call Me.Scale(10, 20, 100, 100) 那一形。
'
'   真 VB6 **收它**（编译期不报错），但把四个参数**丢掉** ⇒ 等价于**复位**坐标系。
'   一手实测 (真 VB6 6.00.9782): 先挂好 (10,20)-(100,100) 再 Call ⇒ 读回**默认**
'   (0/0/3195/1500) —— 不是「什么都不做」, 是**复位**（改前那轮探针因为基线读数
'   与复位后的读数**恰好一样**, 把它误记成「静默无效」; b737 这一轮把两件事分开量了)。
'
'   本仓以前照参数**设**坐标系 ⇒ 与 VB6 **方向相反** (VB6 复位, 本仓设)。
'   ⇒ b737 起照 VB6 **复位**。
'
'   钉两件, 缺一不可:
'   ① Call **之前**读数是 10/20/90/80 ⇒ 坐标系确实挂上了（不是一开始就空）;
'   ② Call **之后**读数回到**默认** ⇒ 是**复位**; 若本仓还按参数设, 这四格会答
'      10/20/90/80 ⇒ needle 不中 ⇒ 判红。
Private gTick As Long

Private Sub Form_Load()
    Me.Scale (10, 20)-(100, 100)
    Debug.Print "B737C-BEFORE-SL=" & CStr(Me.ScaleLeft)
    Debug.Print "B737C-BEFORE-ST=" & CStr(Me.ScaleTop)
    Debug.Print "B737C-BEFORE-SW=" & CStr(Me.ScaleWidth)
    Debug.Print "B737C-BEFORE-SH=" & CStr(Me.ScaleHeight)
End Sub

Private Sub t1_Timer()
    gTick = gTick + 1
    If gTick > 1 Then Exit Sub
    On Error Resume Next
    Call Me.Scale(10, 20, 100, 100)
    On Error GoTo 0
    Debug.Print "B737C-AFTER-SL=" & CStr(Me.ScaleLeft)
    Debug.Print "B737C-AFTER-ST=" & CStr(Me.ScaleTop)
    Debug.Print "B737C-AFTER-SW=" & CStr(Me.ScaleWidth)
    Debug.Print "B737C-AFTER-SH=" & CStr(Me.ScaleHeight)
    Debug.Print "B737C-DONE"
    Unload Me
End Sub
