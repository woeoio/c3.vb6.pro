VERSION 5.00
Begin VB.Form frmUCPrint 
   Caption         =   "UC Print Container"
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5160
   StartUpPosition =   3  'Windows Default
   Begin uc_print_container.UcBadge badge1 
      Height          =   360
      Left            =   4680
      Top             =   120
      Width           =   360
   End
   Begin VB.PictureBox picPage 
      BackColor       =   &H000000FF&
      BorderStyle     =   0  'None
      Height          =   2880
      Left            =   240
      Top             =   480
      Width           =   4320
   End
   Begin uc_print_container.UcTabs tabs1 
      Height          =   3360
      Left            =   120
      Top             =   120
      Width           =   4560
   End
End
Attribute VB_Name = "frmUCPrint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' 回归夹具: 标准 PictureBox 在 .frm 里先声明，容器型 UserControl UcTabs 后声明。
' 改前加载期把标准控件逐个沉底，而 UcTabs 不沉底 ⇒ UcTabs 盖住红色 picPage；
' 修后 ctlTabs 按 ControlContainer 沉底 ⇒ picPage 的红底可见。