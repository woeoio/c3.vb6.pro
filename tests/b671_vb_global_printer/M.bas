Attribute VB_Name = "Module1"
Option Explicit

' VB6 全局命名空间对象 VB.<成员>: VB.Printer / VB.Printers 与裸名同义
' (SSE 的 bMes.Printer 用 With VB.Printer)。
Sub Main()
    With VB.Printer
        .Print "x"
        .EndDoc
    End With
    Dim c As Object
    Set c = VB.Printers
    Debug.Print TypeName(c)
End Sub
