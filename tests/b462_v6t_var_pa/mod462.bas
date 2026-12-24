Attribute VB_Name = "mod462"
Option Explicit

Private Declare Sub RawVar Lib "b462vhost" (ByVal pObj As Long)

Sub Main()
    Dim cc As CSink3
    Set cc = New CSink3
    Dim o As I3
    Set o = cc
    Dim p As Long
    p = ObjPtr(o)
    If p <> 0 Then Debug.Print "PTR=OK" Else Debug.Print "PTR=NULL"
    RawVar p
    Debug.Print "SNAP=" & cc.Snapshot
End Sub