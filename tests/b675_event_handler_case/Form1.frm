VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "B675"
   ClientHeight    =   2400
   ClientLeft      =   60
   ClientTop       =   390
   ClientWidth     =   3600
   StartUpPosition =   3
   Begin B675.Clicker cmdOK 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   1200
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' 链接期收口 C（PD §56.65）：事件处理器的拼写与控件名 / WithEvents 变量名大小写不同。
' VB6 的名字不区分大小写 —— 控件叫 cmdOK，处理器完全可以写成 CmdOK_Click（PD:
' dialog_AutosaveWarning / dialog_IDEWarning / FormEdgeEnhance / FormFindEdges 的
' pdButton / pdListBox）；WithEvents 变量叫 m_lastUsedSettings，处理器写成
' m_LastUsedSettings_xxx（PD ×9）。处理器的定义按声明拼写发 (vb6_Form1_CmdOK_Click)；
' 控件 thunk / WithEvents 包装器此前拿「控件名 / 变量名 + 事件名」重新拼了一遍调用目标
' (vb6_Form1_cmdOK_Click) ⇒ 两个符号 ⇒ LNK2019。
' 内置控件 (VB.CommandButton 等) 走 wndproc 那一路，本来就按声明拼写引用，不在本刀内。

Private WithEvents m_src As Class1
Private m_last As String

Public Property Get Last() As String
    Last = m_last
End Property

' 控件事件的处理器。拼写: CmdOK（控件是 cmdOK）
Private Sub CmdOK_Click(ByVal n As Long)
    m_last = "UCT" & n
End Sub

' WithEvents 的处理器。拼写: m_Src（变量是 m_src）
Private Sub m_Src_Ev(ByVal x As Long)
    m_last = "EVT" & x
End Sub

Private Sub Form_Load()
    Set m_src = New Class1
End Sub

Public Sub Go()
    m_src.Fire 7
End Sub

Public Sub PokeOK()
    cmdOK.Poke 5
End Sub
