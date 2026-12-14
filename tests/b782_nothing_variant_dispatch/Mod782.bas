Attribute VB_Name = "Mod782"
Function Classify(ByVal v As Variant) As String
    If IsObject(v) Then
        Classify = "OBJECT"
    ElseIf IsEmpty(v) Then
        Classify = "EMPTY"
    Else
        Classify = "OTHER:" & VarType(v)
    End If
End Function

Sub Main()
    Dim a As String, b As String
    a = Classify(Nothing)
    b = Classify(Empty)
    If a = "OBJECT" And b = "EMPTY" Then
        Debug.Print "B782-PASS"
    Else
        Debug.Print "B782-FAIL:" & a & "/" & b
    End If
End Sub
