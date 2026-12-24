Attribute VB_Name = "mod461s"
Option Explicit

' blade-461 sink-side probe: hand the canonical thin IFakeCur pointer to a
' native caller (same bridge route as blade-451 FakeSrv) and let it drive the
' vtable slots with VB6-native CY (int64) encodings.

Private Declare Sub HitCur Lib "b461shost" (x As IFakeCur)

Sub Main()
    Dim cc As cCur2
    Set cc = New cCur2
    cc.SetAmt 7.25@
    HitCur cc
    Debug.Print "SNAP=" & cc.Snapshot
    Debug.Print "SUNK=OK"
End Sub
