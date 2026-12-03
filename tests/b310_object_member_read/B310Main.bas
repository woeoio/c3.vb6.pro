Attribute VB_Name = "B310Main"

' 第三百刀 (§11.282): 晚绑定**成员读**的接收者 —— `nObj.Count` 对 Nothing 报 91。
' 真机读数（VB6Mini P338）：裸 Object 变量 / 模块级 Object / With 里的 .Count
' 对 Nothing 一律 91、目标一个字不写；活 Collection 的 .Count 读得干净（0）。
Public gObj As Object

Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Private Sub Take(ByVal s As String)
    If Len(s) < 0 Then Say "take-never"
End Sub

Private Function RR() As String
    RR = CStr(Err.Number) & "|" & "[" & Err.Description & "]"
End Function

Private Function GetObj() As Object
    Set GetObj = Nothing
End Function

Public Sub Main()
    On Error Resume Next
    Dim nObj As Object
    Dim lObj As Object
    Dim a(1) As Object
    Dim n As Long
    Dim s As String
    Dim b As Boolean
    Dim v As Variant
    Set lObj = New Collection

    n = 7
    Err.Clear: n = nObj.Count
    Say "M01|n=nObj.Count|n=" & n & "|" & RR()

    s = "Z"
    Err.Clear: s = nObj.Count
    Say "M02|s=nObj.Count|s=[" & s & "]" & "|" & RR()

    v = 7
    Err.Clear: v = nObj.Count
    Say "M03|v=nObj.Count|vt=" & VarType(v) & "[" & v & "]" & "|" & RR()

    b = True
    Err.Clear: b = nObj.Count
    Say "M04|b=nObj.Count|b=" & b & "|" & RR()

    n = 7
    Err.Clear: Take nObj.Count
    Say "M05|Take nObj.Count|n=" & n & "|" & RR()

    n = 7
    Err.Clear: If nObj.Count Then n = 1
    Say "M06|If nObj.Count|n=" & n & "|" & RR()

    Set gObj = Nothing: n = 7
    Err.Clear: n = gObj.Count
    Say "M07|n=gObj.Count module|n=" & n & "|" & RR()

    n = 7
    Err.Clear: With nObj: n = .Count: End With
    Say "M08|With nObj n=.Count|n=" & n & "|" & RR()

    n = 7
    Err.Clear: n = nObj.Item(1)
    Say "M09|n=nObj.Item(1)|n=" & n & "|" & RR()

    Set a(0) = Nothing: n = 7
    Err.Clear: n = a(0).Count
    Say "M10|n=a(0).Count nothing|n=" & n & "|" & RR()

    n = 7
    Err.Clear: n = GetObj().Count
    Say "M11|n=GetObj().Count|n=" & n & "|" & RR()

    n = 7
    Err.Clear: n = lObj.Count
    Say "M12|n=lObj.Count live|n=" & n & "|" & RR()

    s = "Z"
    Err.Clear: s = lObj.Count
    Say "M13|s=lObj.Count live|s=[" & s & "]" & "|" & RR()

    v = 7
    Err.Clear: v = lObj.Count
    Say "M14|v=lObj.Count live|vt=" & VarType(v) & "[" & v & "]" & "|" & RR()

    b = True
    Err.Clear: b = lObj.Count
    Say "M15|b=lObj.Count live|b=" & b & "|" & RR()

    n = 7
    Err.Clear: Take lObj.Count
    Say "M16|Take lObj.Count live|n=" & n & "|" & RR()

    n = 7
    Err.Clear: If lObj.Count Then n = 1
    Say "M17|If lObj.Count live|n=" & n & "|" & RR()

    n = 7
    Err.Clear: With lObj: n = .Count: End With
    Say "M18|With lObj n=.Count|n=" & n & "|" & RR()

    Set a(0) = lObj: n = 7
    Err.Clear: n = a(0).Count
    Say "M19|n=a(0).Count live|n=" & n & "|" & RR()

    Say "B310Main-DONE"
End Sub
