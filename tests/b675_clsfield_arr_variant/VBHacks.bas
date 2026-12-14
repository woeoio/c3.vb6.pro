' b675: 类字段数组作 ByRef Variant 实参 (PhotoDemon pdDIB.m_SuspensionBuffer 那一形)。
' 判据用 GetMemPtr (指针宽度; x86 4 / x64 8) —— GetMem4 只是 PD 原样 32 位写法的兼容档,
' x64 上必然截断指针, 不是本夹具要钉的语义。
Option Explicit

Private Declare Sub GetMemPtr Lib "msvbvm60" (ByVal Address As LongPtr, ByRef retVal As LongPtr)

Public Function IsArrayInitialized(ByRef arr As Variant) As Boolean
    Dim saAddress As LongPtr
    GetMemPtr VarPtr(arr) + 8, saAddress
    GetMemPtr saAddress, saAddress
    IsArrayInitialized = (saAddress <> 0)
    If IsArrayInitialized Then IsArrayInitialized = (UBound(arr) >= LBound(arr))
End Function

Public Sub Main()
    Dim c As New ClsDib
    c.Go
    Debug.Print "B675-DONE"
End Sub
