Attribute VB_Name = "Mod691"
Option Explicit

' === 复刻 PhotoDemon 的「手工 SAFEARRAY」惯用法 ===
' PD 的 Strings.bas (StrStrBM) / VB_Hacks.bas / pdDIB.cls 都把一段裸内存或字符串
' 别名为 VB 数组: 先手工填一个 SAFEARRAY 前缀 (SafeArray1D UDT), 再用
'   PutMem4 VarPtrArray(arr()), VarPtr(sa)
' 让数组变量指向它。这个 UDT 只有 OLE 前缀 (x86 下 24 字节: cDims/fFeatures/
' cbElements/cLocks/pvData/cElements/lBound), **没有** C3 描述符 offset 24/28 的
' uBound/isDynamic 扩展槽 —— C3 的越界检查若去读 uBound, 读到的是隔壁栈垃圾
' (PD 冒烟实测 ub=1), 于是 idx=2 这种合法下标被误判成运行时错误 9
' (Strings.bas:1171 `needle(j)` 的 For 循环第二圈就死)。
'
' 判据: 边界内元素值正确; 真越界仍然抛错误 9 (断言不放宽)。

Private Type SafeArray1D
    cDims As Integer
    fFeatures As Integer
    cbElements As Long
    cLocks As Long
    pvData As LongPtr
    cElements As Long
    lBound As Long
End Type

#If Win64 Then
Private Const SIZEOF_PTR As Long = 8
#Else
Private Const SIZEOF_PTR As Long = 4
#End If

Private Declare Function VarPtrArray Lib "msvbvm60" Alias "VarPtr" (ptr() As Any) As LongPtr
Private Declare Sub PutMem4 Lib "msvbvm60" (ByVal Address As LongPtr, ByVal newValue As Long)
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal dstPtr As LongPtr, ByVal srcPtr As LongPtr, ByVal byteCount As LongPtr)

Sub Main()

    Dim src As String
    src = "ABCDEFGHI"

    Dim chars() As Integer
    Dim sa As SafeArray1D

    With sa
        .cbElements = 2
        .cDims = 1
        .cLocks = 1
        .lBound = 0
        .cElements = Len(src)
        .pvData = StrPtr(src)
    End With

#If Win64 Then
    Dim saPtr As LongPtr
    saPtr = VarPtr(sa)
    CopyMemory VarPtrArray(chars()), VarPtr(saPtr), SIZEOF_PTR
#Else
    PutMem4 VarPtrArray(chars()), VarPtr(sa)
#End If

    ' BSTR 是 UTF-16LE: 元素 0/2/8 依次是 'A'/'C'/'I' (65/67/73)
    Debug.Print "B691-E0=" & CStr(chars(0))
    Debug.Print "B691-E2=" & CStr(chars(2))
    Debug.Print "B691-E8=" & CStr(chars(8))

    ' 上界必须按 OLE 口径 (lBound + cElements - 1); 手工前缀没有 offset 24,
    ' 读它是隔壁栈垃圾 —— 负数时 "For i = 0 To UBound()" 零圈侥幸, 正数时
    ' 一直走到 cElements 那一格才被拦下 ⇒ 错误 9。
    ' (PhotoDemon Strings.CountCharOccurrences 的 srcAsShorts 就是这一档。)
    Debug.Print "B691-UB=" & CStr(UBound(chars))
    Debug.Print "B691-LB=" & CStr(LBound(chars))
    Dim hits As Long, li As Long
    For li = 0 To UBound(chars)
        If (chars(li) = 67) Then hits = hits + 1
    Next li
    Debug.Print "B691-LOOP=" & CStr(hits)

    Dim dummy As Integer
    Dim caught As Long
    Dim zeroPtr As LongPtr

    On Error GoTo OOB
    dummy = chars(9)
    On Error GoTo 0
    GoTo Unwrap
OOB:
    caught = Err.Number
    On Error GoTo 0
Unwrap:
#If Win64 Then
    zeroPtr = 0
    CopyMemory VarPtrArray(chars()), VarPtr(zeroPtr), SIZEOF_PTR
#Else
    PutMem4 VarPtrArray(chars()), 0&
#End If
    Debug.Print "B691-OOB=" & CStr(caught)

    Debug.Print "B691-DONE"

End Sub
