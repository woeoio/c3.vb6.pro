VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ClsDib"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' PhotoDemon 启动崩溃的第二条路径 (run 47698549262, 0xC0000005 @ vb6_di_GetMem4):
'   pdDIB.cls 的 m_SuspensionBuffer() As Byte 是**类字段数组**, 作
'   `VBHacks.IsArrayInitialized(m_SuspensionBuffer)` 的 ByRef Variant 实参。
' 修前这类实参落进 Fix 113j 的按元素档装箱 (类字段的 inferExprType 答 Long):
'   (&(vb6_VARIANT){.vt=VT_I4, .lVal=(int32_t)(me->m_Buf)})
' x86 上 parray 槽(偏移 8) = 被截断的字段指针, 字段为 NULL 时就是 0 ⇒ 被调方
' GetMem4(0) 直接 AV。修后应发 vb6_VariantArrayTyped(me->m_Buf, vb6_sa_long) + 回写。
Option Explicit

Private m_Buf() As Long

Public Sub Go()
    Debug.Print "init="; VBHacks.IsArrayInitialized(m_Buf)
    ReDim m_Buf(0 To 1)
    m_Buf(0) = 5
    Debug.Print "ub="; UBound(m_Buf); " v0="; m_Buf(0)
    Debug.Print "init2="; VBHacks.IsArrayInitialized(m_Buf)
End Sub
