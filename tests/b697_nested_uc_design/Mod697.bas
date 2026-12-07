Attribute VB_Name = "Mod697"
Option Explicit

' 回归: `.ctl` 设计面里「容器子控件内再嵌工程 UC」的创建。
' 旧发码 ucHostInit 只遍历顶层 children ⇒ B697Outer.host 里的 leaf 从不建，
' 槽恒 NULL；`leaf.V = 42`（以及读回）以 NULL 实例为 me ⇒ 0xC0000005
' (PhotoDemon: pdNavigator.pnlAnimation → sldFrame.UpdateAgainstCurrentTheme,
'  冒烟 run 47927301050 崩在 pdSliderStandalone_UpdateAgainstCurrentTheme+0x20)。
Public Sub Main()
    Load B697Form
    B697Form.outer.PutLeaf 42
    Debug.Print "B697-GET=" & B697Form.outer.LeafVal()
    Debug.Print "B697-DONE"
    Unload B697Form
End Sub
