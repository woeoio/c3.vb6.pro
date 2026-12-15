Attribute VB_Name = "Mod813"
Option Explicit

' 账 #305 第四百九刀 夹具驱动：把 UC 建起来触发 OffC.UserControl_Initialize，
' 探针在那里打 B813-OK=…（0 = 旧 RTL 的"桌面上多一张可见窗口"形态）。
Sub Main()
    OffHost.Show
    DoEvents
    Debug.Print "B813-DONE"
    Unload OffHost
    End
End Sub
