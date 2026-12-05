Attribute VB_Name = "run_host"
' ===========================================================================
' run_host.bas - vbman runtime smoke host
'
' Used by tests\run_vbman_test.ps1 as the default host. Purpose: load the
' VBMAN.dll that C3 just built, exercise it at runtime, and report whether it
' crashes or hangs. Compile-time correctness is NOT the concern here -- that
' is regress_vbman.ps1's job.
'
' Design notes:
'   * Late binding only (CreateObject + IDispatch). No VBMANLIB type library
'     reference is declared on purpose:
'       1) the .vbp then contains no absolute path (repo is public);
'       2) the host builds even when the type library is not registered yet;
'       3) it keeps the test purely about the *runtime* COM path.
'   * Creating cVBMAN runs Class_Initialize, which instantiates several dozen
'     member objects (Json/Db/HttpClient/Csv/Ini/Logs/Cmd/...). That is the
'     heavy runtime path we actually want to smoke test.
'   * Output goes through Debug.Print, which the C3 runtime writes to stdout;
'     run_vbman_test.ps1 asserts on it via -Expect.
'   * ASCII only on purpose: .bas is read as ANSI by the VB6-family toolchain.
' ===========================================================================
Option Explicit

Sub Main()
    Dim vm As Object
    Dim v As String
    Dim ok As Long

    ok = 0
    Debug.Print "vbman-host:begin"

    Set vm = CreateObject("VBMANLIB.cVBMAN")
    If vm Is Nothing Then
        Debug.Print "vbman-host:create=FAIL"
        Debug.Print "vbman-host:ok="; ok
        Debug.Print "vbman-host:end"
        Exit Sub
    End If
    ok = ok + 1
    Debug.Print "vbman-host:create=OK"

    v = vm.Version()
    If Len(v) > 0 Then
        ok = ok + 1
        Debug.Print "vbman-host:version=OK"
    Else
        Debug.Print "vbman-host:version=FAIL"
    End If

    ' --- 394 probe: ToolsStr.IsEmptyEx / TrimEx 实际返回值 ---
    On Error Resume Next
    Err.Clear
    Debug.Print "e1:empty10=["; vm.ToolsStr.IsEmptyEx(""); "] err="; Err.Number
    Err.Clear
    Debug.Print "e2:emptyXx=["; vm.ToolsStr.IsEmptyEx("x"); "] err="; Err.Number
    Err.Clear
    Debug.Print "e3:emptySp=["; vm.ToolsStr.IsEmptyEx(" "); "] err="; Err.Number
    Err.Clear
    Debug.Print "e4:trim10len="; Len(vm.ToolsStr.TrimEx("")); " err="; Err.Number
    Err.Clear
    Debug.Print "e5:trimSpLen="; Len(vm.ToolsStr.TrimEx("  ")); " err="; Err.Number
    Err.Clear
    Dim b As Boolean
    b = vm.ToolsStr.IsEmptyEx("")
    Debug.Print "e6:isBool="; (TypeName(b) = "Boolean"); " val="; b; " err="; Err.Number
    On Error GoTo 0

    ' --- 395 probe: late-bound BSTR assignment (the 393 open item) ---
    On Error Resume Next
    Err.Clear
    v = vm.ToolsBase64.Encode("abc")
    If Err.Number = 0 And v = "YWJj" Then
        ok = ok + 1
        Debug.Print "vbman-host:b64=OK"
    Else
        Debug.Print "vbman-host:b64=FAIL0 v=["; v; "] err="; Err.Number
    End If
    Err.Clear
    If vm.ToolsStr.IsEmptyEx("") Then
        ok = ok + 1
        Debug.Print "vbman-host:strempty=OK"
    Else
        Debug.Print "vbman-host:strempty=FAIL0"
    End If
    Err.Clear
    v = vm.ToolsBase64.Decode(vm.ToolsBase64.Encode("hello"))
    If Err.Number = 0 And v = "hello" Then
        ok = ok + 1
        Debug.Print "vbman-host:b64rt=OK"
    Else
        Debug.Print "vbman-host:b64rt=FAIL0 v=["; v; "] err="; Err.Number
    End If

    ' --- 第399格附加: 更多成员的真实读数（把 ok 从 6 往上推）---
    Err.Clear
    v = vm.ToolsStr.TrimEx("  x  ")
    If Err.Number = 0 And v = "x" Then
        ok = ok + 1
        Debug.Print "vbman-host:trim=OK"
    Else
        Debug.Print "vbman-host:trim=FAIL0 v=["; v; "] err="; Err.Number
    End If
    Err.Clear
    If vm.ToolsStr.IsEmptyEx(" ") Then
        ok = ok + 1
        Debug.Print "vbman-host:stremptysp=OK"
    Else
        Debug.Print "vbman-host:stremptysp=FAIL0"
    End If
    Err.Clear
    v = vm.ToolsBase64.Decode("YWJj")
    If Err.Number = 0 And v = "abc" Then
        ok = ok + 1
        Debug.Print "vbman-host:b64dec=OK"
    Else
        Debug.Print "vbman-host:b64dec=FAIL0 v=["; v; "] err="; Err.Number
    End If
    ' --- 第402格附加: cVBMAN 的 As New 字段逐个真读数（把 ok 从 9 往上推）---
    On Error Resume Next
    Err.Clear
    vm.Collection.Add "a"
    vm.Collection.Add "b"
    Dim n As Long
    n = vm.Collection.Count()
    If Err.Number = 0 And n = 2 Then
        ok = ok + 1
        Debug.Print "vbman-host:collcount=OK"
    Else
        Debug.Print "vbman-host:collcount=FAIL0 n="; n; " err="; Err.Number
    End If
    Err.Clear
    Dim cur As Currency
    cur = vm.ToolsMath.Ceil(1.2)
    If Err.Number = 0 And cur = 2 Then
        ok = ok + 1
        Debug.Print "vbman-host:ceil=OK"
    Else
        Debug.Print "vbman-host:ceil=FAIL0 v=["; cur; "] err="; Err.Number
    End If
    Err.Clear
    Dim rep As String
    ' 第403格附: VBA.vbCr/vbLf/vbTab 是 String 常量, 不能内联成 13/10/9 —— 否则
    ' 传给 Replace 的 BSTR 形参就是把整数当指针解引用 (0xC0000005)。
    rep = VBA.Replace("a" & VBA.vbCr & "b", VBA.vbCr, "|")
    If Err.Number = 0 And rep = "a|b" Then
        ok = ok + 1
        Debug.Print "vbman-host:vbcr=OK"
    Else
        Debug.Print "vbman-host:vbcr=FAIL0 v=["; rep; "] err="; Err.Number
    End If
    Err.Clear
    Dim jj As Object
    Set jj = vm.Json.Decode("{""a"":42}")
    If Err.Number = 0 And CStr(jj.RootItem.Item("a")) = "42" Then
        ok = ok + 1
        Debug.Print "vbman-host:json=OK"
    Else
        Debug.Print "vbman-host:json=FAIL0 err="; Err.Number; " v=["; jj.RootItem.Item("a"); "]"
    End If
    Err.Clear
    Dim va As Variant
    va = vm.ToolsUtf8.Encode("abc")
    If Err.Number = 0 And IsArray(va) Then
        If UBound(va) = 2 And Join(va, ",") = "97,98,99" Then
            ok = ok + 1
            Debug.Print "vbman-host:utf8=OK"
        Else
            Debug.Print "vbman-host:utf8=FAIL1 tn="; TypeName(va); " ub="; UBound(va)
        End If
    Else
        Debug.Print "vbman-host:utf8=FAIL0 err="; Err.Number; " tn="; TypeName(va)
    End If

    ' --- 404 probe: array return (arrconv), ByRef byte-array args (findbyte), SHA-256 (sha256) ---
    Err.Clear
    Dim ba() As Byte
    Dim kw() As Byte
    ba = vm.ToolsArray.StringToByteArray("abc")
    If Err.Number = 0 And IsArray(ba) Then
        If UBound(ba) = 2 And Join(ba, ",") = "97,98,99" Then
            ok = ok + 1
            Debug.Print "vbman-host:arrconv=OK"
        Else
            Debug.Print "vbman-host:arrconv=FAIL1 ub="; UBound(ba)
        End If
    Else
        Debug.Print "vbman-host:arrconv=FAIL0 err="; Err.Number; " tn="; TypeName(ba)
    End If
    Err.Clear
    Dim sba() As Byte
    Dim skw() As Byte
    ReDim sba(5)
    sba(0) = 97: sba(1) = 98: sba(2) = 99
    sba(3) = 120: sba(4) = 121: sba(5) = 122
    ReDim skw(2)
    skw(0) = 120: skw(1) = 121: skw(2) = 122
    Dim pos As Long
    pos = vm.ToolsArray.FindByteArray(sba, skw)
    If Err.Number = 0 And pos = 3 Then
        ok = ok + 1
        Debug.Print "vbman-host:findbyte=OK"
    Else
        Debug.Print "vbman-host:findbyte=FAIL0 pos="; pos; " err="; Err.Number
    End If
    Err.Clear
    v = vm.Hash.ComputeHash("abc")
    If Err.Number = 0 And v = "BA7816BF8F01CFEA414140DE5DAE2223B00361A396177A9CB410FF61F20015AD" Then
        ok = ok + 1
        Debug.Print "vbman-host:sha256=OK"
    Else
        Debug.Print "vbman-host:sha256=FAIL0 len="; Len(v); " err="; Err.Number
    End If
    Err.Clear
    Dim tb() As Byte
    tb = vm.ToolsArray.StringToByteArray("xyz")
    If Err.Number = 0 And UBound(tb) = 2 And tb(0) = 120 And tb(2) = 122 Then
        ok = ok + 1
        Debug.Print "vbman-host:typedarr=OK"
    Else
        Debug.Print "vbman-host:typedarr=FAIL0 ub="; UBound(tb); " err="; Err.Number
    End If
    ' --- 405 probe: byte-array in + byte-array out, Variant-array inbound ---
    Err.Clear
    Dim enc() As Byte
    Dim rt() As Byte
    enc = vm.Utf8.Encode("abc")
    rt = vm.Utf8.DecodeToByteArray(enc)
    If Err.Number = 0 And UBound(rt) = 2 And rt(0) = 97 And rt(2) = 99 Then
        ok = ok + 1
        Debug.Print "vbman-host:roundtrip=OK"
    Else
        Debug.Print "vbman-host:roundtrip=FAIL0 ub="; UBound(rt); " err="; Err.Number
    End If
    Err.Clear
    Dim varr(2) As Variant
    varr(0) = 1: varr(1) = 2: varr(2) = 3
    Dim vlen As Long
    vlen = vm.ToolsArray.GetArrayLength(varr)
    If Err.Number = 0 And vlen = 3 Then
        ok = ok + 1
        Debug.Print "vbman-host:vararray=OK"
    Else
        Debug.Print "vbman-host:vararray=FAIL0 len="; vlen; " err="; Err.Number
    End If
    On Error GoTo 0

    ' Second instance: exercises Class_Initialize / Class_Terminate twice.
    Dim vm2 As Object
    Set vm2 = CreateObject("VBMANLIB.cVBMAN")
    If Not (vm2 Is Nothing) Then
        ok = ok + 1
        Debug.Print "vbman-host:create2=OK"
    Else
        Debug.Print "vbman-host:create2=FAIL"
    End If
    Set vm2 = Nothing

    Debug.Print "vbman-host:ok="; ok
    Debug.Print "vbman-host:end"
End Sub
