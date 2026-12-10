Attribute VB_Name = "ModP"
Option Explicit
Public Function InControlArray(Ctl As Object) As Boolean
  Dim par As Object
  Set par = Ctl.Parent
  Debug.Print "  [ICA] PARENT_IS_NOTHING=" & CStr(par Is Nothing) & " TYPE=" & TypeName(par)
  If (TypeOf Ctl.Parent Is Form) Then
    InControlArray = Not Ctl.Parent.Controls(Ctl.Name) Is Ctl
  Else
    InControlArray = Ctl.Parent.IsChildInControlArray(Ctl)
  End If
End Function
Sub Main()
  Pfrm.Show
  Debug.Print "PROBE-DONE"
  Unload Pfrm
End Sub