Attribute VB_Name = "ModProbe"
Option Explicit

'==================================================================
'  Currency 参数 ABI 探针 —— 32位 VB6(VBA6) 与 64位 VBA7(VBA) 通用
'  判读: 1.2345@ 的 8 字节 = 0000000000003039 (12345, scaled i64/VT_CY)
'        若被当 double    = 3FB3D70A3D70A3D7
'  输出: Debug/立即窗口 + %TEMP%\cur_abi_probe.txt 双写
'==================================================================

#If VBA7 Then
    Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Dst As Any, ByRef Src As Any, ByVal Length As LongPtr)
#Else
    Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Dst As Any, ByRef Src As Any, ByVal Length As Long)
#End If

Public g_fno As Integer

Public Sub Main()
    RunAllProbes
    End
End Sub

' ---- 8 字节窥视器: VBA7 用 LongPtr, VBA6 用 Long(32位地址天然装得下) ----
#If VBA7 Then
Public Function PeekHex8(ByVal p As LongPtr) As String
    Dim b(0 To 7) As Byte
    CopyMemory b(0), ByVal p, 8
    PeekHex8 = Fmt8(b)
End Function
Public Function PeekAsDouble(ByVal p As LongPtr) As Double
    CopyMemory PeekAsDouble, ByVal p, 8
End Function
Public Function PeekAsCur(ByVal p As LongPtr) As Currency
    CopyMemory PeekAsCur, ByVal p, 8
End Function
#Else
Public Function PeekHex8(ByVal p As Long) As String
    Dim b(0 To 7) As Byte
    CopyMemory b(0), ByVal p, 8
    PeekHex8 = Fmt8(b)
End Function
Public Function PeekAsDouble(ByVal p As Long) As Double
    CopyMemory PeekAsDouble, ByVal p, 8
End Function
Public Function PeekAsCur(ByVal p As Long) As Currency
    CopyMemory PeekAsCur, ByVal p, 8
End Function
#End If

Private Function Fmt8(b() As Byte) As String
    Dim i As Long, s As String
    For i = 7 To 0 Step -1
        s = s & Right$("0" & Hex$(b(i)), 2)
    Next i
    Fmt8 = s
End Function

Public Sub RunAllProbes()
    On Error GoTo bail
    Dim f As String
    f = Environ("TEMP") & "\cur_abi_probe.txt"
    g_fno = FreeFile
    Open f For Output As #g_fno
    Emit "写入: " & f

#If VBA7 Then
#If Win64 Then
    Emit "环境: VBA7 / 64-bit (Office x64); LongPtr=8 字节, VarPtr 直接喂 Peek* 即可"

#Else
    Emit "环境: VBA7 / 32-bit (Office x86)"
#End If
#Else
    Emit "环境: VBA6 / VB6 IDE (32-bit), VarPtr=Long"
#End If

    Dim c As Currency
    c = 1.2345@
    Emit "Currency 值本身定宽 LenB(c) = " & LenB(c) & " (恒=8, 与位数无关)"
    Emit Space$(4)

    Emit "==================== [1] 本地存储 ===================="
    Emit "c (按 Currency 显示)   =", c
    Emit "VarPtr(c) 头8字节 hex  =", PeekHex8(VarPtr(c))
    Emit "  -> 期望 0000000000003039 (12345 定点); 若是 double 则 =3FB3D70A3D70A3D7"
    Emit "同8字节当 double 解读  =", PeekAsDouble(VarPtr(c))
    Emit "同8字节再当 Currency 读回=", PeekAsCur(VarPtr(c))
    Emit Space$(4)

    Emit "==================== [2] ByRef 传参 ===================="
    CallByRef c
    Emit "callee 内 ByRef 写回 2.5@ 之后, caller 的 c =", c, " (期望 2.5)"
    Emit "caller 端 c 头8字节 hex =", PeekHex8(VarPtr(c)), " (期望 00000000000061A8 = 25000)"
    Emit Space$(4)

    Emit "==================== [3] ByVal 传参 ===================="
    CallByVal c
    Emit Space$(4)

    Emit "============== [4] 接口 vtable 的 ByRef Currency =============="
    Dim o As IAcct
    Set o = New CAcct
    Dim a As Currency
    a = 1.2345@
    o.Apply a
    Emit "接口调用回写后 a =", a, " (期望 101.2345)"
    Emit "caller 端 a 头8字节 hex =", PeekHex8(VarPtr(a)), " (期望 00000000000F7279 = 1012345)"
    Emit Space$(4)

    Emit "==================== [5] 更多 Currency 基准点 ===================="
    DumpCur "1.5@", 1.5@
    DumpCur "-0.0001@", -0.0001@
    DumpCur "100000000000000@ (1e14)", 100000000000000@
    Dim e2 As Long
    e2 = Err.Number
    Err.Clear
    On Error Resume Next
    DumpCur "CCur(1E+15)", CCur(1E+15)
    Emit "CCur(1E+15) Err =", Err.Number, "(6=overflow, same as real VB6)"
    On Error GoTo 0
    Err.Clear

    Emit "================ 探针结束 ================"
    CloseFile
    Exit Sub
bail:
    CloseFile
    Debug.Print "PROBE ERROR: " & Err.Number & " " & Err.Description
End Sub

Private Sub DumpCur(ByVal label As String, ByVal cur As Currency)
    Emit label, "hex=" & PeekHex8(VarPtr(cur)), "当double=" & PeekAsDouble(VarPtr(cur))
End Sub

Private Sub CallByRef(ByRef cur As Currency)
    Emit "callee: ByRef cur 显示值     =", cur
    Emit "callee: ByRef cur 头8字节 hex=", PeekHex8(VarPtr(cur)), "(与 caller 的 c 同一地址)"
    Emit "callee: 同8字节当 double 解读=", PeekAsDouble(VarPtr(cur)), "(非 1.2345 => 指针指向定点 i64, 不是 double*)"
    cur = 2.5@
End Sub

Private Sub CallByVal(ByVal cur As Currency)
    Emit "callee: ByVal cur 显示值     =", cur
    Emit "callee: ByVal cur 头8字节 hex=", PeekHex8(VarPtr(cur)), "(VB6 传副本, 值仍是 scaled i64)"
End Sub

'================ Emit/CloseFile: 立即窗口 + 文件 双写 ================
Public Sub Emit(ParamArray a() As Variant)
    Dim s As String, i As Long
    For i = 0 To UBound(a)
        If i > 0 Then s = s & vbTab
        s = s & CStr(a(i))
    Next i
    Debug.Print s
    If g_fno <> 0 Then Print #g_fno, s
End Sub

Public Sub CloseFile()
    If g_fno <> 0 Then
        Close #g_fno
        g_fno = 0
    End If
End Sub
