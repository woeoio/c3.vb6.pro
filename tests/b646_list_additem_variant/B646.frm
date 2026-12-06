VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "B646"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox List1 
      Height          =   2775
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   4005
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Dim x As CJ
    Set x = New CJ
    ' 默认成员读 = Variant 值：修前第二枚实参不是指针，C2172
    List1.AddItem x("k")
    ' 带插入位置
    List1.AddItem x("k"), 0
    ' 数值实参仍走 Str 折算
    List1.AddItem 42
    ' 字符串拼接原样直通
    List1.AddItem "n=" & x("k")
End Sub