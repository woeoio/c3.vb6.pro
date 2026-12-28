Attribute VB_Name = "B960Main"
' 账 #309 (b960) 回归: 无 Option Explicit 时 `On <未声明变量> GoTo` 的索引表达式
' 必须被语义分析登记为隐式变量 (EPM frmXZDA.frm: `On erron GoTo Errline`)。
' 未声明变量初始为 Empty/0 ⇒ On 0 GoTo 不跳转，后续语句照常执行。
Sub Main()
    On erron GoTo Errline
    Debug.Print "B960-PASS"
    GoTo Done
Errline:
    Debug.Print "B960-ERR"
Done:
    Debug.Print "B960-DONE"
End Sub