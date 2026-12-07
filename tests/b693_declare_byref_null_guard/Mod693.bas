Attribute VB_Name = "Mod693"
Option Explicit

' === 复刻 PhotoDemon Strings.bas:288-292 (BytesFromBase64Ex) 的形状 ===
' VB6:
'   BytesFromBase64Ex = (CryptStringToBinary(..., 0&, dwActualUsed) <> 0)
' Declare 的 ByRef 出参 dwActualUsed 是 Long; CryptStringToBinaryW 会把
' pdwFlags 写成 CRYPT_STRING_BASE64 = 1。C3 的 §11.255 Null 守卫在收集
' "比较操作数的 Variant 槽" 时把调用文本里任何 `(&x` / `, &x` 都当成槽,
' 于是 `&dwActualUsed`(int32_t*) 被交给 vb6_VCmpNullV 当 vb6_VARIANT* 读 ——
' 低 16 位恰好 1 = vb6_vtNull ⇒ 比较结果折成 Null ⇒ Boolean 目标走
' vb6_Bool_AssignFromVariant 抛 94 (PD 冒烟 EXIT_CODE=94 的根因)。
'
' 判据 (x86/x64 双跑):
'   B693-RC=True ERR=0     —— 修后 Declare 的比较不再被误折成 Null
'   B693-NULLCMP=True ERR=94  —— 真 Null 传播语义保持不变 (目标不动)
'   B693-NULLTRIM=True ERR=94 —— V 出口 (Trim$(Null)) 那一档同样不变
'   B693-DONE

Private Declare Function CryptStringToBinary Lib "crypt32" Alias "CryptStringToBinaryW" (ByVal pszString As LongPtr, ByVal cchString As Long, ByVal dwFlags As Long, ByVal pbBinary As LongPtr, ByRef pcbBinary As Long, ByRef pdwSkip As Long, ByRef pdwFlags As Long) As Long

Private Function DecodeIntoPtr(ByVal dstPtr As LongPtr, ByRef dstBufferSize As Long, ByRef srcBase64 As String) As Boolean
    DecodeIntoPtr = False
    Dim dwActualUsed As Long
    DecodeIntoPtr = (CryptStringToBinary(StrPtr(srcBase64), Len(srcBase64), 1, dstPtr, dstBufferSize, 0&, dwActualUsed) <> 0)
End Function

Sub Main()

    Dim buf(0 To 7) As Byte
    Dim sz As Long
    Dim s As String
    s = "AAAA"
    sz = 3

    Dim ok As Boolean
    Dim e1 As Long
    Err.Clear
    On Error Resume Next
    ok = DecodeIntoPtr(VarPtr(buf(0)), sz, s)
    e1 = Err.Number
    On Error GoTo 0
    Debug.Print "B693-RC=" & CStr(ok) & " ERR=" & CStr(e1)

    Dim v As Variant
    Dim b As Boolean
    Dim e2 As Long
    v = Null
    b = True
    Err.Clear
    On Error Resume Next
    b = (v = 0)
    e2 = Err.Number
    On Error GoTo 0
    Debug.Print "B693-NULLCMP=" & CStr(b) & " ERR=" & CStr(e2)

    Dim e3 As Long
    b = True
    Err.Clear
    On Error Resume Next
    b = (Trim$(Null) = "")
    e3 = Err.Number
    On Error GoTo 0
    Debug.Print "B693-NULLTRIM=" & CStr(b) & " ERR=" & CStr(e3)

    Debug.Print "B693-DONE"

End Sub
