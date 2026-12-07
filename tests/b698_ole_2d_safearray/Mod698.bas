Attribute VB_Name = "Mod698"
Option Explicit

' === 复刻 PhotoDemon pdDIB 的「多维手工 SAFEARRAY」惯用法 ===
' Drawing.bas 的 CreateAlphaCheckerboardDIB / pdDIB.cls 的 GetPixelRGBQuad 都这么写:
'   1) 手工填一个 SafeArray2D UDT (与 OLE SAFEARRAY 同布局的 32 字节前缀);
'   2) PutMem4 VarPtrArray(img()), VarPtr(sa) 让数组变量指向它;
'   3) 按 VB6 语义 img(x, y) 直接读写这块内存 (DIB 位)。
'
' C3 的 ND 描述符 (vb6_SafeArrayND) 不是 OLE 布局: 头是 {cDims, fFeatures}/elemType/
' elemSize/totalElements/data/bounds[16]。以前首字段是 int32 dimCount, PD 那只 UDT 的
' cDims=2 / fFeatures=0 恰好被读成 dimCount=2, 于是把 rgsabound[0].cElements (DIB 高度)
' 当成 data 指针 ⇒ 第一次写落到 0x10 (PhotoDemon 冒烟 47933081590 的崩溃点)。
'
' 判据:
'   · 第 0 下标变化最快 (VB6 列主序), 界从 rgsabound 反序取;
'   · img(3, 2) 必须落进 pvData + 2*8 + 3, img(7, 3) 落进 pvData + 3*8 + 7;
'   · UBound/LBound 按 OLE 的 rgsabound 反序答;
'   · 真越界仍然抛运行时错误 9 (断言不放宽)。

Private Type SafeArrayBound
    cElements As Long
    lBound As Long
End Type

Private Type SafeArray2D
    cDims As Integer
    fFeatures As Integer
    cbElements As Long
    cLocks As Long
    pvData As LongPtr
    Bounds(1) As SafeArrayBound
End Type

#If Win64 Then
Private Const SIZEOF_PTR As Long = 8
#Else
Private Const SIZEOF_PTR As Long = 4
#End If

Private Declare Function VarPtrArray Lib "msvbvm60" Alias "VarPtr" (ptr() As Any) As LongPtr
Private Declare Sub PutMem4 Lib "msvbvm60" (ByVal ptrDst As LongPtr, ByVal newValue As LongPtr)
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal dstPtr As LongPtr, ByVal srcPtr As LongPtr, ByVal byteCount As LongPtr)

' 32 字节的「DIB 位」后备区 (4 行 × 8 字节)
Private m_Buf(0 To 31) As Byte

Sub Main()

    Dim img() As Byte
    Dim sa As SafeArray2D

    With sa
        .cbElements = 1
        .cDims = 2
        .cLocks = 1
        .Bounds(0).lBound = 0
        .Bounds(0).cElements = 4      ' 第 2 下标 (y): 4 行
        .Bounds(1).lBound = 0
        .Bounds(1).cElements = 8      ' 第 1 下标 (x): 每行 8 字节
        .pvData = VarPtr(m_Buf(0))
    End With

#If Win64 Then
    Dim saPtr As LongPtr
    saPtr = VarPtr(sa)
    CopyMemory VarPtrArray(img()), VarPtr(saPtr), SIZEOF_PTR
#Else
    PutMem4 VarPtrArray(img()), VarPtr(sa)
#End If

    ' x 是第 1 下标 (变化最快), y 是第 2 下标: 线性位置 = y * 8 + x
    img(3, 2) = 77
    img(7, 3) = 88

    Debug.Print "B698-E19=" & CStr(m_Buf(19))
    Debug.Print "B698-E31=" & CStr(m_Buf(31))
    Debug.Print "B698-E2=" & CStr(m_Buf(2))

    Debug.Print "B698-UB=" & CStr(UBound(img, 1))
    Debug.Print "B698-UB2=" & CStr(UBound(img, 2))
    Debug.Print "B698-LB2=" & CStr(LBound(img, 2))

    Dim dummy As Byte
    Dim caught As Long
    Dim zeroPtr As LongPtr

    On Error GoTo OOB
    dummy = img(8, 0)
    On Error GoTo 0
    GoTo Unwrap
OOB:
    caught = Err.Number
    On Error GoTo 0
Unwrap:
#If Win64 Then
    zeroPtr = 0
    CopyMemory VarPtrArray(img()), VarPtr(zeroPtr), SIZEOF_PTR
#Else
    PutMem4 VarPtrArray(img()), 0&
#End If
    Debug.Print "B698-OOB=" & CStr(caught)

    Debug.Print "B698-DONE"

End Sub
