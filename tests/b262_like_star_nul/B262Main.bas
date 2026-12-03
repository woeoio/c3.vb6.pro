Option Explicit

' §11.239 (第二百五十七刀): Like 的 `*` 跨中段 NUL 的回溯。
' §11.235 已定 `likeMatchSpan` 按长度走、NUL 是普通字符、`#` 只认数字；本刀补的是
' `*` 的回溯面（`*` 要吃下含 NUL 的任意前缀、`?` 命中 NUL、空串与 `*`）。
' 真机 P383（18 格）恰好全对 —— 本刀是钉住，不改代码。
Public Sub Main()
    Dim z As String
    z = Chr(0)

    Debug.Print "T1|" & CStr(("a" & z & "b") Like "a*b")
    Debug.Print "T2|" & CStr(("a" & z & "b") Like "*b")
    Debug.Print "T3|" & CStr(("a" & z & "b") Like "*" & z & "*")
    Debug.Print "T4|" & CStr(("a" & z & "b") Like "a?b")
    Debug.Print "T5|" & CStr(("a" & z) Like "*")
    Debug.Print "T6|" & CStr(("" Like "*"))
    Debug.Print "T7|" & CStr((z Like "?"))
    Debug.Print "T8|" & CStr(("a" & z) Like "a")
    Debug.Print "T9|" & CStr(("a" & z & "c") Like "a*c")
    Debug.Print "T10|" & CStr(("a" & z & "c" & z & "d") Like "a*c*d")
    Debug.Print "T11|" & CStr(("a" & z) Like "a*")
    Debug.Print "T12|" & CStr((z Like "#"))
    Debug.Print "T13|" & CStr(("a" & z & "b" & z & "c") Like "a*b*c")
    Debug.Print "T14|" & CStr(("a" & z & "b") Like "*" & z & "b")
    Debug.Print "T15|" & CStr(("x" & z & "y" & z & "z") Like "x*z")
    Debug.Print "T16|" & CStr(("ab" & z) Like "a?*")
    Debug.Print "T17|" & CStr(("a" & z & z & "b") Like "a*b")
    Debug.Print "T18|" & CStr((z & "a") Like "?a")
End Sub