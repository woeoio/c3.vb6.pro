Option Explicit

' §11.249 (第二百六十七刀): `On Error GoTo -1` 与 `Resume` 的 20 档。
' 夹具 = 真机探针 .temp/k249p P252/P253/P254/P255 同一份源码（Print #f 改 Debug.Print）。
' 逐格对照的四条规则：
'   ① GoTo -1 清 Err，但 `On Error Resume Next` / `On Error GoTo H` 的设置不动（G1、E1、E7）；
'   ② 之后 `Resume` / `Resume Next` 报 20（E2、E3），按当前设置分派（H2 接住 / Resume Next 吞掉）；
'   ③ `Err.Clear` 不结束异常态（E5 照常 resume、不报 20）；
'   ④ 没走 Resume 就从 handler 里退出过程 ⇒ Err 清零（E4、E2 done、E3 done）。
Private hits As Integer

' ① handler 内 GoTo -1 之后再 raise ⇒ 依旧进同一个 handler
Private Sub Reenter()
    hits = 0
    On Error GoTo H
    Err.Raise 5
    Exit Sub
H:
    hits = hits + 1
    If hits = 1 Then
        On Error GoTo -1
        Err.Raise 9
        Exit Sub
    End If
    Debug.Print "E1=reenter/" & CStr(hits) & "/" & CStr(Err.Number)
    Resume Next
End Sub

' ② GoTo -1 之后的 Resume Next 报 20，被新装的 H2 接住
Private Sub ResumeCaught()
    On Error GoTo H
    Err.Raise 5
    Exit Sub
H:
    On Error GoTo -1
    On Error GoTo H2
    Resume Next
    Debug.Print "E2=no20"
    Exit Sub
H2:
    Debug.Print "E2=resume/" & CStr(Err.Number)
End Sub

' ② 连错误都没发生过，GoTo -1 之后的 Resume Next 也报 20
Private Sub NoPriorError()
    On Error GoTo H
    On Error GoTo -1
    Resume Next
    Debug.Print "E3=no20"
    Exit Sub
H:
    Debug.Print "E3=resume/" & CStr(Err.Number)
End Sub

' ④ 在 handler 里 Exit Sub ⇒ 调用方看到 Err=0
Private Sub ExitHandler()
    On Error GoTo H
    Err.Raise 5
    Exit Sub
H:
    Debug.Print "E4=in/" & CStr(Err.Number)
    Exit Sub
End Sub

' ③ Err.Clear 不结束异常态：Resume Next 照常恢复（回到出错语句的下一句 = Exit Sub）
Private Sub ClearThenResume()
    On Error GoTo H
    Err.Raise 5
    Exit Sub
H:
    Err.Clear
    Resume Next
    Debug.Print "E5=no20"
    Exit Sub
End Sub

' ②③ 对照：Resume Next 下那枚 20 被吞掉，语句继续，Err 留 20
Private Sub Swallow20()
    On Error Resume Next
    Err.Raise 5
    On Error GoTo -1
    Resume Next
    Debug.Print "E6=resumed"
End Sub

' ① GoTo -1 清 Err 之后新报的号活得下来（不被过程出口误清）
Private Sub PersistErr()
    On Error Resume Next
    Err.Raise 5
    On Error GoTo -1
    Err.Raise 7
    Debug.Print "E7=in/" & CStr(Err.Number)
End Sub

Public Sub Main()
    On Error Resume Next

    Err.Raise 5
    Debug.Print "G1a=" & CStr(Err.Number)
    On Error GoTo -1
    Debug.Print "G1b=" & CStr(Err.Number)
    Err.Raise 7
    Debug.Print "G1c=swallowed/" & CStr(Err.Number)
    On Error GoTo 0
    Debug.Print "G1d=" & CStr(Err.Number)

    On Error Resume Next
    Reenter
    Debug.Print "E1 done=" & CStr(Err.Number)
    ResumeCaught
    Debug.Print "E2 done=" & CStr(Err.Number)
    NoPriorError
    Debug.Print "E3 done=" & CStr(Err.Number)
    ExitHandler
    Debug.Print "E4 done=" & CStr(Err.Number)
    ClearThenResume
    Debug.Print "E5 done=" & CStr(Err.Number)
    Swallow20
    Debug.Print "E6 done=" & CStr(Err.Number)
    PersistErr
    Debug.Print "E7 done=" & CStr(Err.Number)
End Sub