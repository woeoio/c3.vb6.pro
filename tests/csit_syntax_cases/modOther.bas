Attribute VB_Name = "modOther"
Option Explicit

' Second module-level Status variable makes Status a duplicate module var
' (shadow macro candidate) across modules.
Private Status As String

Public Function OtherStatusLen() As Long
    Status = "abc"
    OtherStatusLen = Len(Status)
End Function
