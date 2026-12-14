Option Explicit

' ============================================================
'  test_rnd_shadow.bas - 数组名顶掉同名内置函数 (VB6 真机口径)
'
'  `rnd` 在 VB6 里既是内置函数 Rnd 也是合法变量名:
'    (1) 同名的声明只影响**它所在的过程**: 另一个过程里的 `rnd` 仍走内置 Rnd;
'    (2) 过程内 `Dim rnd() As Single` 之后, 该过程里 `rnd` 全部归数组
'        (UBound/LBound/元素读写), 内置 Rnd 被遮蔽;
'    (3) 把**整枚数组**交给 Debug.Print 是运行期 13 号 (Type mismatch), 整句中止
'        (有 On Error Resume Next 时下一条继续)。
'  修前 (C3): (3) 仍按**元素档**发码 `DebugWriteDouble((double)(rnd))` ⇒ MSVC C2440
'  (vb6_SafeArray1D* → double); 元素是 String 时则是把载体指针当 BSTR 读。
' ============================================================

Private Sub BuiltinRndNotShadowed()
    Dim v As Single
    v = rnd
    Debug.Print "builtin-inrange="; (v >= 0 And v < 1)
End Sub

Public Sub Main()
    Dim rnd() As Single
    ReDim rnd(1)
    rnd(0) = 1.2
    rnd(1) = 4
    Debug.Print "bounds="; UBound(rnd) - LBound(rnd())
    Debug.Print "sum="; rnd(0) + rnd(1)

    On Error Resume Next
    Debug.Print rnd, rnd()
    Debug.Print "after err="; Err.Number
    On Error GoTo 0

    BuiltinRndNotShadowed
    Debug.Print "=== Rnd Shadow Tests PASSED ==="
End Sub
