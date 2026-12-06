' b676: 内置函数**中间省略实参**要按 VB6 的缺省档补 (PhotoDemon pdXML.WriteBlankLine 那一形)。
'   InStrRev(s, tag, , vbBinaryCompare)   省略 Start = -1 (不是 0)
'   Split(s, ",", , vbBinaryCompare)      省略 Limit = -1
' 修前省略档留 arg-emit 的 0 占位 -> RTL 按 start<1 抛 5 (PD 启动期 #5)。
Option Explicit

Public Sub Main()
    Debug.Print "I1="; InStrRev("a-b-c", "-", , vbBinaryCompare)
    Debug.Print "I2="; InStrRev("abc", "b", , 1)
    Dim p() As String
    p = Split("a,b,c", ",", , vbBinaryCompare)
    Debug.Print "S1="; UBound(p)
    Debug.Print "B676-DONE"
End Sub
