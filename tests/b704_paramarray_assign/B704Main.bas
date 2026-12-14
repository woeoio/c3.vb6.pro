Attribute VB_Name = "B704Main"
Option Explicit

' b704: ParamArray → 局部 Variant 数组的**整体赋值** (`vTemp = pa`)。
'
' PhotoDemon Plugin_lz4.CallCDeclW 就是这么写的 ("make a copy of the params to
' prevent problems with VT_ByRef members in the ParamArray")。pa 的 C 侧类型是
' OLE SAFEARRAY* (SAFEARRAY* of VARIANT), 旧实现把描述符 offset 24 的 uBound 当
' 自家字段读 —— 1 维 SAFEARRAY 描述符只有 24+8 字节, 那里是堆邻居 ⇒ UBound 答
' 垃圾、vTemp(0) 抛错误 9; 在窗口回调里没有 VB 错误处理器, 升级成
' 0xC000041D (FATAL_USER_CALLBACK_EXCEPTION)。
'
' 真 VB6 读数 (本夹具口径):
'   4 个实参 → n=4, UBound(vTemp)=3, LBound=0, 元素按传入顺序;
'   1 个实参 → n=1, UBound(vTemp)=0。

Private Function EchoPA(ParamArray pa() As Variant) As String
    Dim vTemp() As Variant, i As Long, n As Long, s As String
    If (UBound(pa) < LBound(pa)) Then
        n = 0
    Else
        n = UBound(pa) + 1
    End If
    vTemp = pa     ' 整体数组赋值: 界与元素都必须对
    s = ""
    For i = 0 To n - 1
        s = s & "[" & CStr(vTemp(i)) & "]"
    Next i
    EchoPA = CStr(n) & "," & CStr(UBound(vTemp)) & "," & CStr(LBound(vTemp)) & "," & s
End Function

' 字符串元素深拷贝: 拷贝之后 vTemp 自己持有那份 BSTR。
Private Function KeepPA(ParamArray pa() As Variant) As String
    Dim vTemp() As Variant
    vTemp = pa
    KeepPA = "[" & CStr(vTemp(0)) & "]"
End Function

Public Sub Main()
    Debug.Print "B704-A=" & EchoPA(1, "two", 3.5, 4)
    Debug.Print "B704-B=" & EchoPA("x")
    Debug.Print "B704-C=" & KeepPA("keep")
    Debug.Print "B704-DONE"
End Sub
