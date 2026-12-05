Attribute VB_Name = "B652Use"
' 账 §56.57（C2198 族 / 实为 C2113 级联）: Ptr 函数参与算术。
'
'   n = (StrPtr(needle) - StrPtr(hay)) \ 2 + 1
'
' StrPtr 的 C 返回是 void*，老发码直接 `int32 - void*` ⇒ C2113；
' MSVC 恢复时把外层 vb6_IntDiv 报成 C2198（PhotoDemon pdString.c:286/299）。
' 本夹子只钉**能编译**：两个 BSTR 的地址差没有可断言的运行期值。
Option Explicit

Sub Main()
    Dim hay As String
    Dim needle As String
    Dim n As Long
    hay = "abcdef"
    needle = "cd"
    n = (StrPtr(needle) - StrPtr(hay)) \ 2 + 1
    If n = 2147483647 Then Debug.Print "unreachable"
    Debug.Print "B652-DONE"
End Sub
