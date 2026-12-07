VERSION 5.00
Begin VB.UserControl B697Outer 
   ClientHeight    =   1500
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1800
   Begin B697.B697Host host 
      Height          =   900
      Left            =   120
      Top             =   120
      Width           =   1200
      Begin B697.B697Leaf leaf 
         Height          =   300
         Left            =   60
         Top             =   60
         Width           =   600
      End
   End
End
Attribute VB_Name = "B697Outer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 孙辈设计子控件 (host 里的 leaf) 的真实创建 —— 旧发码只声明全局槽、从不赋值:
' `leaf.V = x` 展开成以 vb6_UC_InstanceOf(NULL) 为 me 的属性写 ⇒ 0xC0000005。
Public Function LeafVal() As Long
    LeafVal = leaf.V
End Function

Public Sub PutLeaf(ByVal newValue As Long)
    leaf.V = newValue
End Sub
