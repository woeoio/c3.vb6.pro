Attribute VB_Name = "ModX679"
Option Explicit
' 账 §56.66：`Form.控件(0).Func` 是**工程外**取值语境（模块里看窗体），
' 与 PD Main.bas:553 的调用点同形。必须先 Show：UC 宿主窗口没建出来时控件数组
' 元素还是空槽（那是另一档，与 438 无关）。
Sub Main()
    X679Form.Show
    Debug.Print "B679-V=" & CStr(X679Form.uc(0).ZoomIndex)
    Unload X679Form
    Debug.Print "B679-DONE"
End Sub
