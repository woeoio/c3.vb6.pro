Attribute VB_Name = "Mod680"
Option Explicit
' 必须先 Show: 父 UC 的宿主窗口没建出来时子控件句柄本来就不会存在。
Sub Main()
    X680Form.Show
    Debug.Print "B680-CHILD=" & CStr(X680Form.Host1.ChildMark)
    Unload X680Form
    Debug.Print "B680-DONE"
End Sub
