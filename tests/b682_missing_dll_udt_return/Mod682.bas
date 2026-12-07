Attribute VB_Name = "Mod682"
Option Explicit
Private Type heif_error
    errCode As Long
    subCode As Long
    message As Long
End Type
Private Declare Function PD_probe Lib "PDHelper_win32_missing" () As heif_error
Sub Main()
    Dim e As heif_error
    On Error Resume Next
    e = PD_probe()
    Debug.Print "B682-A err=" & CStr(Err.Number)
    Err.Clear
    On Error GoTo 0
    Debug.Print "B682-DONE"
End Sub
