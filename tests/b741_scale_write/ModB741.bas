Attribute VB_Name = "ModB741"
Option Explicit
' 晚绑定 (As Object) 写侧: 走宿主模型 setprop 门 (b741 新接的 Scale 四枚)。
Public Sub ProbeCallWrite(ByVal o As Object)
    o.ScaleTop = -3.5
    Debug.Print "B741-CALL-ST=" & CStr(o.ScaleTop)
    o.ScaleHeight = 100.5
    Debug.Print "B741-CALL-SH=" & CStr(o.ScaleHeight)
End Sub

Sub Main()
    Form1.Show 0
End Sub
