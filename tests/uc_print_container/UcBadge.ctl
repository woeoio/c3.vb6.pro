VERSION 5.00
Begin VB.UserControl UcBadge 
   ClientHeight    =   360
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   360
   ScaleHeight     =   24
   ScaleWidth      =   24
End
Attribute VB_Name = "UcBadge"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 夹具第二个 UserControl: 只用于让 .frm 的创建顺序里在 picPage 前已有一个 UC 宿主
' (对应 frmOption 里 faePanel(0) 之前的 mbnCancel/mbnOK)，从而复现
' vb6_uc_fixZOrder 把后建的容器型 UC 插到其余标准控件之上、盖住页面的形态。