Attribute VB_Name = "ModX717"
Option Explicit
' b717: 与 PD Toolbar_ToolSelect.frm:879/886/898 同形 ——
'   Dim targetObject As Object / Set targetObject = cmdTools(i) / targetObject.GetWidth
' 必须先 Show: UC 宿主窗口没建出来时控件数组元素还是空槽(另一档, 与 438 无关)。
Sub Main()
    X717Form.Show
    Debug.Print "B717-A=start"
    Dim o As Object
    Set o = X717Form.uc(0)
    Debug.Print "B717-W=" & CStr(o.GetWidth)
    Debug.Print "B717-N=" & CStr(o.GetCount)
    Debug.Print "B717-R=" & CStr(o.GetRatio)
    Debug.Print "B717-D=" & CStr(o.GetPrecise)
    Debug.Print "B717-B=" & CStr(o.GetFlag)
    Debug.Print "B717-S=" & o.GetLabel
    Debug.Print "B717-Y=" & CStr(o.GetTiny)
    ' 装箱档位: vbBoolean=11, vbDate=7。_Generic 按原生 C 类型选档会给 2 / 5。
    Debug.Print "B717-VTB=" & CStr(VarType(o.GetFlag))
    Debug.Print "B717-VTT=" & CStr(VarType(o.GetStamp))
    Debug.Print "B717-VTW=" & CStr(VarType(o.GetWidth))
    ' 对照: Sub 走 Call 站, 本刀不得改其行为。
    o.SetWidth 240
    Debug.Print "B717-CALL=ok"
    Unload X717Form
    Debug.Print "B717-DONE"
End Sub