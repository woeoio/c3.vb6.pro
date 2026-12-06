' PhotoDemon 启动崩溃复现 (run 47695303667, 0xC0000005 @ vb6_di_GetMem4):
'   VB_Hacks.IsArrayInitialized 对「声明了但没 ReDim」的动态数组做
'       GetMem4 VarPtr(arr) + 8, saAddress   ' 读 Variant.parray
'       GetMem4 saAddress, saAddress         ' 当 SAFEARRAY* 读首 4 字节 (cDims)
'   VB6 真机 (2026-12-07 探针 p_arrinit): 实参装箱后 parray **非空**, 该地址首 4 字节为 0
'   -> 第二次 GetMem4 读 0, 不 AV; 而 msvbvm60 的 GetMem4(0) 自己会崩, 所以不能靠桩兜底。
' 本夹具钉三件事: 不崩 / init=False / 回写后数组仍可 ReDim 使用。
Option Explicit

Private a() As Long

Private Declare Sub GetMem4 Lib "msvbvm60" (ByVal ptrSrc As Long, ByRef dstValue As Long)

Private Function IsArrayInitialized(ByRef arr As Variant) As Boolean
    Dim saAddress As Long
    GetMem4 VarPtr(arr) + 8, saAddress
    GetMem4 saAddress, saAddress
    IsArrayInitialized = (saAddress <> 0)
    If IsArrayInitialized Then IsArrayInitialized = (UBound(arr) >= LBound(arr))
End Function

Sub Main()
    Debug.Print "init="; IsArrayInitialized(a)
    ReDim a(0 To 1)
    a(0) = 5
    Debug.Print "ub="; UBound(a); " v0="; a(0)
    Debug.Print "init2="; IsArrayInitialized(a)
End Sub
