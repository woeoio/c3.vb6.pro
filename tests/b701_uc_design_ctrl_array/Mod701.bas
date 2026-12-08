Attribute VB_Name = "Mod701"
Option Explicit

' b701: .ctl 设计面的工程 UC 控件数组。预期两枚元素各自报 "<数组名>_<Index>"。
Public Sub Main()
    Load B701Form
    B701Form.RunAll
    Debug.Print "B701-DONE"
    Unload B701Form
End Sub
