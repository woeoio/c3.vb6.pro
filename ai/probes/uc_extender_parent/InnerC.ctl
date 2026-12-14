VERSION 5.00
Begin VB.UserControl InnerC 
   ClientHeight    =   1000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1500
End
Attribute VB_Name = "InnerC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Sub UserControl_Initialize()
  On Error Resume Next
  Debug.Print "UC-PARENT-TYPE=" & TypeName(UserControl.Parent)
  Debug.Print "UC-PARENT-IS-OUTERC=" & CStr(TypeOf UserControl.Parent Is OuterC)
  Err.Clear
  Debug.Print "EXT-PARENT-TYPE=" & TypeName(UserControl.Extender.Parent) & " ERR=" & CStr(Err.Number)
  Err.Clear
  Dim rr As Boolean
  rr = ModP.InControlArray(UserControl.Extender)
  Debug.Print "EXT-ICA-RES=" & CStr(rr) & " ERR=" & CStr(Err.Number)
  On Error GoTo 0
End Sub