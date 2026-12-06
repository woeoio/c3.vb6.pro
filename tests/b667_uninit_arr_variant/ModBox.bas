' PhotoDemon 启动崩溃复现 (run 47695303667, 0xC0000005 @ vb6_di_GetMem4):
'   VB_Hacks.IsArrayInitialized 对「声明了但没 ReDim」的动态数组做
'       GetMem4 VarPtr(arr) + 8, saAddress   ' 读 Variant.parray
'       GetMem4 saAddress, saAddress         ' 当 SAFEARRAY* 读首 4 字节 (cDims)
'   VB6 真机 (2026-12-07 探针 p_arrinit): 实参装箱后 parray **非空**, 该地址首 4 字节为 0
'   -> 第二次读 0, 不 AV; 而 msvbvm60 的 GetMem4(0) 自己会崩, 所以不能靠桩兜底。
' 本夹具用 GetMemPtr (指针宽度; x86 4 / x64 8) 而不是 GetMem4 —— 后者是为了兼容
' PD 原样的 32 位写法, 在 x64 上必然截断指针。三件事: 不崩 / init=False / 回写后仍可 ReDim。
Option Explicit

Private a() As Long

Private Declare Sub GetMemPtr Lib "msvbvm60" (ByVal Address As LongPtr, ByRef retVal As LongPtr)

Private Function IsArrayInitialized(ByRef arr As Variant) As Boolean
    Dim saAddress As LongPtr
    GetMemPtr VarPtr(arr) + 8, saAddress
    GetMemPtr saAddress, saAddress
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
