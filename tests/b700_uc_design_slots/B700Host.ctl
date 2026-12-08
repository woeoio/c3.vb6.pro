VERSION 5.00
Begin VB.UserControl B700Host 
   ClientHeight    =   4200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2400
   Begin B700.B700Leaf c01 
      Height          =   240
      Left            =   0
      MyName          =   "c01"
      Top             =   0
      Width           =   300
   End
   Begin B700.B700Leaf c02 
      Height          =   240
      Left            =   300
      MyName          =   "c02"
      Top             =   0
      Width           =   300
   End
   Begin B700.B700Leaf c03 
      Height          =   240
      Left            =   600
      MyName          =   "c03"
      Top             =   0
      Width           =   300
   End
   Begin B700.B700Leaf c04 
      Height          =   240
      Left            =   900
      MyName          =   "c04"
      Top             =   0
      Width           =   300
   End
   Begin B700.B700Leaf c05 
      Height          =   240
      Left            =   0
      MyName          =   "c05"
      Top             =   240
      Width           =   300
   End
   Begin B700.B700Leaf c06 
      Height          =   240
      Left            =   300
      MyName          =   "c06"
      Top             =   240
      Width           =   300
   End
   Begin B700.B700Leaf c07 
      Height          =   240
      Left            =   600
      MyName          =   "c07"
      Top             =   240
      Width           =   300
   End
   Begin B700.B700Leaf c08 
      Height          =   240
      Left            =   900
      MyName          =   "c08"
      Top             =   240
      Width           =   300
   End
   Begin B700.B700Leaf c09 
      Height          =   240
      Left            =   0
      MyName          =   "c09"
      Top             =   480
      Width           =   300
   End
   Begin B700.B700Leaf c10 
      Height          =   240
      Left            =   300
      MyName          =   "c10"
      Top             =   480
      Width           =   300
   End
   Begin B700.B700Leaf c11 
      Height          =   240
      Left            =   600
      MyName          =   "c11"
      Top             =   480
      Width           =   300
   End
   Begin B700.B700Leaf c12 
      Height          =   240
      Left            =   900
      MyName          =   "c12"
      Top             =   480
      Width           =   300
   End
End
Attribute VB_Name = "B700Host"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 12 枚设计孩子 > 旧槽位表 8 格。c09..c12 的槽位落在共享 orphan 上,
' 互相覆盖 ⇒ Ping 打印的是最后写入者的名字 (c12)。
Public Sub RunAll()
    c01.Ping
    c02.Ping
    c03.Ping
    c04.Ping
    c05.Ping
    c06.Ping
    c07.Ping
    c08.Ping
    c09.Ping
    c10.Ping
    c11.Ping
    c12.Ping
End Sub
