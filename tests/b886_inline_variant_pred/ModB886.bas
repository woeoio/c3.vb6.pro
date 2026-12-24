Attribute VB_Name = "ModB886"
Option Explicit

' b886: variant predicates IsEmpty/IsNull/IsObject/IsArray/IsDate/IsError/VarType
' are now static inline in vb6rtl_builtin.h. Lock their VB6 truth values and tags.
Public Sub Main()
    Dim v As Variant
    Debug.Print "B886-EMPTY=" & CStr(IsEmpty(v)) & "," & CStr(IsNull(v)) & "," & CStr(VarType(v))
    v = Null
    Debug.Print "B886-NULL=" & CStr(IsEmpty(v)) & "," & CStr(IsNull(v)) & "," & CStr(VarType(v))
    Set v = Nothing
    Debug.Print "B886-OBJ=" & CStr(IsObject(v)) & "," & CStr(VarType(v)) & "," & CStr(IsArray(v))
    v = Array(1, 2)
    Debug.Print "B886-ARR=" & CStr(IsArray(v)) & "," & CStr(VarType(v)) & "," & CStr(IsObject(v))
    v = "2026/11/26"
    Debug.Print "B886-DATE=" & CStr(IsDate(v)) & "," & CStr(IsDate("abc")) & "," & CStr(IsDate(123)) & "," & CStr(IsDate(CDate("11/26/2026")))
    v = CVErr(5)
    Debug.Print "B886-ERR=" & CStr(IsError(v)) & "," & CStr(IsError(5)) & "," & CStr(VarType(v))
    v = 1
    Debug.Print "B886-VAR=" & CStr(IsEmpty(v)) & "," & CStr(IsNull(v)) & "," & CStr(VarType(v))
    Debug.Print "B886-DONE"
End Sub