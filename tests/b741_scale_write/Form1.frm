VERSION 5.00
Begin VB.Form Form1
   Caption         =   "B741 scale write"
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
' b741 夹具 (第四十刀) —— Scale 四枚属性写侧 (typed Me. + 晚绑定 As Object), 一手对读 VB6 §十一。
'   Form_Load 先挂用户坐标系 Scale (10,20)-(100,100) => 有效四元 (10,20,90,80)。
Private gTick As Long

Private Sub Form_Load()
    Me.Scale (10, 20)-(100, 100)
End Sub

Private Sub t1_Timer()
    gTick = gTick + 1
    If gTick > 1 Then Exit Sub
    On Error Resume Next
    Me.ScaleLeft = 12.75
    Debug.Print "B741-STRONG-SL=" & CStr(Me.ScaleLeft)
    Debug.Print "B741-STRONG-ST=" & CStr(Me.ScaleTop)
    Debug.Print "B741-STRONG-SW=" & CStr(Me.ScaleWidth)
    Me.ScaleWidth = 200.25
    Debug.Print "B741-STRONG-SW2=" & CStr(Me.ScaleWidth)
    Debug.Print "B741-STRONG-SL2=" & CStr(Me.ScaleLeft)
    ModB741.ProbeCallWrite Form1
    On Error GoTo 0
    Unload Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Debug.Print "B741-DONE"
End Sub
