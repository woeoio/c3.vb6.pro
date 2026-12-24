Option Explicit

' b887: 标准模块里通过 ByRef PictureBox 形参访问画布/属性（CompositionNodes moduleLayout 同形）。
' 修复前这些成员全走 vb6_ComCall / vb6_ComSetProp((*target), ...) 晚绑定；
' 修复后应直连 vb6_Form_Line/Circle/Point、vb6_ControlPrint/TextWidth、vb6_ControlRefresh
' 与属性 setter/getter。运行结果用于双架构语义回归（标准模块前奏也必须能看到 forms 原型）。
Public Sub TakePic(ByRef target As PictureBox)
    target.ForeColor = RGB(47, 47, 47)
    target.Line (0, 0)-(99, 99), RGB(47, 47, 47), BF
    Debug.Print "B887-PIX=" & (target.Point(10, 10) = RGB(47, 47, 47))
    target.Line (10, 20)-(60, 20), vbRed
    Debug.Print "B887-RED=" & (target.Point(30, 20) = vbRed)

    target.DrawWidth = 4
    Debug.Print "B887-DW=" & target.DrawWidth
    target.Circle (20, 20), 6, RGB(0, 255, 0)
    target.DrawWidth = 1

    target.FontName = "Arial"
    target.ForeColor = RGB(12, 34, 56)
    target.FontSize = 11
    Debug.Print "B887-FS=" & target.FontSize

    target.CurrentX = 3
    target.CurrentY = 4
    Debug.Print "B887-CUR=" & CLng(target.CurrentX) & "," & CLng(target.CurrentY)

    target.Print "Hi"
    Dim w As Long
    w = Int(target.TextWidth("Hi") + 0.5)
    Debug.Print "B887-TW=" & (w > 0)
    target.Refresh
End Sub