Attribute VB_Name = "Mod696"
Option Explicit

' 回归: UserControl 实例表容量。旧上限 64 时, 第 65 枚元素
' `vb6_UC_HostCreate` 在 `vb6_ucRecCount >= VB6_UC_MAX_INST` 处早退交 NULL,
' 发码侧随后 `((vb6_cls_*)vb6_UC_InstanceOf(NULL))->events = &_sink_*` 写 NULL+0x30
' ⇒ 0xC0000005 (PhotoDemon 启动加载 toolbar_Layers 的 ttlPanel(0) 实测)。
' 本夹具的 65 枚控件数组元素 = 旧上限的下一枚, 真跑钉住它不再 AV。
Public Sub Main()
    Load B696Form
    Debug.Print "B696-COUNT=" & B696Form.uc.Count
    Debug.Print "B696-LAST=" & B696Form.LastSeq()
    Debug.Print "B696-DONE"
    Unload B696Form
End Sub
