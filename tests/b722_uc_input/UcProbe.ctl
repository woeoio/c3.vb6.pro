VERSION 5.00
Begin VB.UserControl UcProbe 
   ClientHeight    =   900
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1800
End
Attribute VB_Name = "UcProbe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' pdButton 同形: WithEvents 持有 pdUCSupport, 收到 ClickCustom 后 RaiseEvent Click 给宿主窗体。
' 对应 pdButton.ctl:114 (Private WithEvents ucSupport As pdUCSupport)、
' :499 (Initialize 里 RegisterControl UserControl.hWnd)、:386-387 (ucSupport_ClickCustom ⇒ RaiseEvent Click)。
Private WithEvents ucSupport As clsSupport

Public Event Click(ByVal n As Long)

Private Sub UserControl_Initialize()
    ModB722.RegisterUC UserControl.hWnd
    Set ucSupport = New clsSupport
    ucSupport.RegisterControl UserControl.hWnd
End Sub

Private Sub ucSupport_ClickCustom(ByVal Button As Long)
    Debug.Print "B722-UC-IN"
    RaiseEvent Click(Button)
    Debug.Print "B722-UC-OUT"
End Sub