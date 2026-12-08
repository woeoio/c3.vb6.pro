Attribute VB_Name = "Mod700"
Option Explicit

' b700: UC 设计槽位表容量 (8 → 64)。预期 12 枚孩子各报自己的名字。
Public Sub Main()
    Load B700Form
    B700Form.RunAll
    Debug.Print "B700-DONE"
    Unload B700Form
End Sub
