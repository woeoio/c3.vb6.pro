Attribute VB_Name = "modOther"
Option Explicit

' Second module-level Status variable makes Status a duplicate module var
' (shadow macro candidate) across modules.
Private Status As String

Public Function OtherStatusLen() As Long
    Status = "abc"
    OtherStatusLen = Len(Status)
End Function

' Compile-only: CS Internet Tools PRO.bas Draw_Make3d `myForm.Line -Step(...)`.
Public Sub DrawProbe(myForm As Form, MyCtl As Control)
    myForm.CurrentX = 1
    myForm.CurrentY = 1
    myForm.Line -Step(0, -(MyCtl.Height + 1)), RGB(92, 92, 92)
End Sub

' Compile-only: CS Internet Tools PRO.bas EnsureLoad(ByRef f As Variant): `Load f`.
Public Sub LoadProbe(ByRef f As Variant)
    Load f
End Sub

' Compile-only: CS Internet Tools FrmMain `FrmSettings.Hide` (external form Hide)
' and FrmReport `FrmPortScanner.txtip` matching designer control `txtIP` case-insensitively.
Public Sub FormProbe()
    frmLine.Hide
    Debug.Print frmLine.picture1.Enabled
End Sub

' Compile-only: CS Internet Tools `m_objIpHelper.Interfaces(1)` chained default Item
' whose vntIndexKey parameter is ByRef Variant.
Public Sub ItemProbe(h As Helper)
    Dim v As Long
    v = h.Self(1)
End Sub
