Option Explicit

' §11.254 (第二百七十二刀): 比较站吃「Variant 调用结果」时的 Null 传播。
' 真机读数: .temp/k254p 的 P277（C1..C15 / S1 / I2..I4）与 P278（V2..V4 / E1..E4 / W1 / S2），
' 本夹具取 28 格（剩下的「Null 进标量/条件/逻辑」那一族见文档「已知差异」）。
'   ① `(Trim(Null) = "")` / `(<> "" )` / `(UCase(Null) > "A")` 都是 **Null**（不是 True/False）：
'      调用结果也是「可能是 Null 的 Variant 操作数」，没有槽不代表不必问。
'   ② 一侧是槽、一侧是调用（`(x = Trim(Null))`）同样折 Null —— 槽和值都要问。
'   ③ `Null` **字面量**当操作数（`(x = Null)`、`(Empty = Null)`）也是这一族。
'   ④ 折成 Null 以后，String 目标（含 CStr 包一层）报 94 且目标不动（S1/S2）。
' 输出格式: 标号=值/Err.Number（串值用 [ ] 包起来）
Private Function D(ByVal v As Variant) As String
    If IsNull(v) Then
        D = "NULL"
    ElseIf IsEmpty(v) Then
        D = "EMPTY"
    Else
        D = CStr(v)
    End If
End Function

Sub Main()
    On Error Resume Next
    Dim r As Variant
    Dim x As Variant
    Dim s As String
    Err.Clear: r = "SENT": r = (Trim(Null) = "")
    Debug.Print "C1=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = (Trim(Null) <> "")
    Debug.Print "C2=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = (Trim(Null) = Trim(Null))
    Debug.Print "C3=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: x = "": r = "SENT": r = (x = Trim(Null))
    Debug.Print "C4=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: x = Null: r = "SENT": r = (Trim(x) = "")
    Debug.Print "C5=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = (UCase(Null) > "A")
    Debug.Print "C6=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = (Len(Trim(Null)) = 0)
    Debug.Print "C7=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = (Len(Trim(Null)) = Null)
    Debug.Print "C8=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = (Trim(Null) = Empty)
    Debug.Print "C9=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = (Trim(" a ") = "a")
    Debug.Print "C10=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: x = Null: r = "SENT": r = (x = "")
    Debug.Print "C11=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = IsNull(Trim(Null))
    Debug.Print "C12=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = (Trim(Null) = 0)
    Debug.Print "C13=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: x = 5: r = "SENT": r = (Trim(Null) = x)
    Debug.Print "C14=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = (Empty = Trim(Null))
    Debug.Print "C15=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: s = "KEEP": s = CStr((Trim(Null) = ""))
    Debug.Print "S1=" & D(s) & "/" & CStr(Err.Number)
    Err.Clear: r = "?": If (Trim(Null) <> "") Then r = "T" Else r = "F"
    Debug.Print "I2=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "?": If Not (Trim(Null) = "") Then r = "T" Else r = "F"
    Debug.Print "I3=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "?": If (Trim("a") = "a") Then r = "T" Else r = "F"
    Debug.Print "I4=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: x = Null: s = "KEEP": s = CStr((x = ""))
    Debug.Print "S2=" & D(s) & "/" & CStr(Err.Number)
    Err.Clear: x = Null: r = "SENT": r = (x = "")
    Debug.Print "V2=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: x = Null: r = "SENT": r = (x = x)
    Debug.Print "V3=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: x = Null: r = "SENT": r = (x > 1)
    Debug.Print "V4=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: x = Empty: r = "SENT": r = (x = Trim(Null))
    Debug.Print "E1=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: x = Empty: r = "SENT": r = (x = Null)
    Debug.Print "E2=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = (Empty = Null)
    Debug.Print "E3=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = (Null = Null)
    Debug.Print "E4=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = ((Trim(Null) = "") = True)
    Debug.Print "W1=" & D(r) & "/" & CStr(Err.Number)
End Sub
