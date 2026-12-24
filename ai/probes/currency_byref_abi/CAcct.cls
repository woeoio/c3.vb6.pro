VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'None
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CAcct"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements IAcct

' 通过接口 vtable 槽被调用时, cur 是指向 caller 那 8 字节定点整数的指针。
' Peek* 用 ModProbe 里的公共版本(内部已按 VBA6/VBA7 选 Long/LongPtr)。
Private Sub IAcct_Apply(ByRef cur As Currency)
    Emit "  [callee] 进入接口方法, cur =", cur
    Emit "  [callee] &cur 头8字节 hex =", PeekHex8(VarPtr(cur)), " (期望 0000000000003039 = 12345)"
    Emit "  [callee] 同8字节当 double =", PeekAsDouble(VarPtr(cur)), " (非 1.2345 => 槽传的是 i64*, 不是 double*)"
    cur = cur + 100@
    Emit "  [callee] 回写 +100@ 后 cur =", cur, " 头8字节=", PeekHex8(VarPtr(cur))
End Sub