Attribute VB_Name = "B695Use"
' 438 语义刀 (枚举返回): PhotoDemon NavKey.NotifyControlLoad -> pdObjectList.NotifyChildControl
' 里 `childControl.GetControlType()` 是**晚绑定**（形参 As Object），而 .ctl 的
' `Public Function GetControlType() As PD_ControlType` 返回**工程枚举**（枚举定义在
' Modules/UserControl_Support.bas 的 Public Enum）。旧发码把枚举返回挡在 ucMethods 表外
' ⇒ 宿主模型回 438 ⇒ Form_Load 中断、FormMain 不显示（冒烟实测）。
' 本夹具复现同一链: UC 把 Me 经 As Object 形参传出后晚绑定调 GetControlType，
' 预期打印枚举值 (7) 且无 438。
Option Explicit

Public Enum B695Kind
    b695None = 0
    b695Thunder = 7
End Enum

Public Sub NotifyLate(ByRef childObject As Object)
    Dim t As Long
    t = childObject.GetControlType()
    Debug.Print "B695-TYPE=" & t
End Sub

Public Sub Main()
    Load XEnumForm
    Unload XEnumForm
    Debug.Print "B695-DONE"
End Sub
