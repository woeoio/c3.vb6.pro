' b677: 数组实参交给 `ByRef … As Variant` 形参时必须装箱成**真数组变体**。
'   PhotoDemon 形状: pdFSO.FileSaveAsText 的 `Dim fileBytes() As Byte`
'     -> Strings.UTF8FromStrPtr(ByRef dstUtf8() As Byte)
'     -> VBHacks.IsArrayInitialized(dstUtf8)  (`ByRef arr As Variant`, 内部 GetMem4 VarPtr(arr)+8)
'   修前 ByRef 发射站发裸 `&dstUtf8` (形参的 C 形是 SafeArray1D**), 被调方按 VARIANT 解
'   ⇒ 读 offset 8 拿到相邻栈槽(往往 0) ⇒ GetMem4(0) = 0xC0000005。
'   判据不碰 GetMem4 (那是 32 位专属写法), 改用 IsArray/UBound 这两个架构无关读数。
Option Explicit

Private m_ModBuf() As Byte

' 被调方: 与 PD VB_Hacks.IsArrayInitialized 同形 (ByRef Variant)
Public Function ArrKind(ByRef arr As Variant) As String
    If Not IsArray(arr) Then
        ArrKind = "NOTARR"
        Exit Function
    End If
    On Error Resume Next
    Dim ub As Long
    ub = UBound(arr)
    If Err.Number <> 0 Then
        ArrKind = "EMPTYARR:" & Err.Number
    Else
        ArrKind = "ARR:" & ub & "/" & LBound(arr)
    End If
    Err.Clear
    On Error GoTo 0
End Function

' 过程数组形参这一跳 (PD 崩在这条链上)
Public Sub ProbeParam(ByRef b() As Byte)
    Debug.Print "PARAM-UNALLOC="; ArrKind(b)
    ReDim b(0 To 4)
    Debug.Print "PARAM-ALLOC="; ArrKind(b)
End Sub

' 局部数组
Public Sub ProbeLocal()
    Dim loc() As Byte
    Debug.Print "LOCAL-UNALLOC="; ArrKind(loc)
    ReDim loc(0 To 2)
    Debug.Print "LOCAL-ALLOC="; ArrKind(loc)
End Sub

' 模块级数组
Public Sub ProbeModule()
    Debug.Print "MOD-UNALLOC="; ArrKind(m_ModBuf)
    ReDim m_ModBuf(0 To 6)
    Debug.Print "MOD-ALLOC="; ArrKind(m_ModBuf)
End Sub

Public Sub Main()
    Dim u() As Byte
    ProbeParam u
    Debug.Print "PARAM-WRITEBACK-UB="; UBound(u)
    ProbeLocal
    ProbeModule
    Debug.Print "B677-DONE"
End Sub
