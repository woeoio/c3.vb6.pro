Attribute VB_Name = "B634"
Option Explicit

' 394: String parameter (ByRef) + self-call with Optional args, compared to "".
Sub Main()
    Dim s As B634S
    Set s = New B634S
    Dim z As String
    Debug.Print "B634A=[" & CStr(s.IsEmptyByRef(z)) & "]"
    Debug.Print "B634B=[" & CStr(s.IsEmptyByVal(z)) & "]"
    Debug.Print "B634C=[" & CStr(s.IsEmptyConst(z)) & "]"
    Debug.Print "B634D=[len=" & Len(s.TrimEx(z)) & "]"
    Debug.Print "B634E=[" & CStr(s.IsEmptySelf(z)) & "]"
    z = "  "
    Debug.Print "B634F=[" & CStr(s.IsEmptySelf(z)) & "]"
    z = "x"
    Debug.Print "B634G=[" & CStr(s.IsEmptySelf(z)) & "]"
    Dim o As Object
    Set o = New B634S
    Dim z2 As String
    Debug.Print "B634H=[" & CStr(o.IsEmptySelf(z2)) & "]"
    Dim bag As B634Bag
    Set bag = New B634Bag
    Set bag.Str = s
    Dim zz As String
    Debug.Print "B634I=[" & CStr(bag.Str.IsEmptySelf(zz)) & "]"
    If bag.Str.IsEmptySelf(zz) Then
        Debug.Print "B634J=Yes"
    Else
        Debug.Print "B634J=No"
    End If
    Debug.Print "B634-DONE"
End Sub
