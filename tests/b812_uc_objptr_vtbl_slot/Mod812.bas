Attribute VB_Name = "Mod812"
Option Explicit

' 账 #305 第四百x刀 夹具驱动：只把 UserControl 建起来，探针在
' SlotC.UserControl_Initialize 里打 B812-SLOT=…（0 = 旧 RTL 的病形态）。
Sub Main()
    SlotHost.Show
    SlotHost.C1.Visible = True
    DoEvents
    Debug.Print "B812-DONE"
    Unload SlotHost
    End
End Sub
