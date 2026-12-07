VERSION 5.00
Begin VB.UserControl B695Uc 
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
End
Attribute VB_Name = "B695Uc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' PD 同形: 27 份 .ctl 都有 `Public Function GetControlType() As PD_ControlType`
' (枚举返回)。晚绑定经宿主方法表分派，必须进 ucMethods 表（retBox=3 枚举档）。
Public Function GetControlType() As B695Kind
    GetControlType = b695Thunder
End Function

Public Sub Ping()
    NotifyLate Me
End Sub
