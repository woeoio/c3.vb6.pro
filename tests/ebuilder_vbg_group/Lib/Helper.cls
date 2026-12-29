VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Helper"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' No Option Explicit on purpose: the Property below uses implicit Variant names
' that collide with Win32 macros (EBuilder SYSObj.cls shape).

Public Value As Long
Public LastErr As Long

Public Sub FailIt()
    Err.Raise 5
End Sub

Public Function Compute(ByVal a As Long, ByVal b As Long) As Long
    Compute = a * 10 + b
End Function

Public Function MKDir(ByVal p As String) As Boolean
    ' Function named like the MkDir statement, returning via `MKDir = ...`
    ' (EBuilder EBComOBJ\FileObj.cls shape).
    MKDir = (Len(p) > 0)
End Function

Public Property Get MacroProp() As Long
    TOKEN_QUERY = 2
    SE_PRIVILEGE_ENABLED = 3
    MacroProp = TOKEN_QUERY + SE_PRIVILEGE_ENABLED
End Property

Private Sub Class_Initialize()
    Value = 0
End Sub
