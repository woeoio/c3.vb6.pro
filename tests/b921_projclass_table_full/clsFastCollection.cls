VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsFastCollection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (pDst As Any, pSrc As Any, ByVal ByteLen As Long)
Private mPtr As Long
Public Sub Add(Obj As Object)
    mPtr = ObjPtr(Obj)
End Sub
Public Function Item(ByVal Index As Long) As Object
Attribute Item.VB_UserMemId = 0
    Dim o As Object
    Call CopyMemory(o, mPtr, 4)
    Set Item = o
    Call CopyMemory(o, 0&, 4)
End Function
