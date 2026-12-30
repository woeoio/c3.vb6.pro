Option Explicit

' b962: native WinHTTP (WinHttp.WinHttpRequest.5.1, raw IDispatch over winhttp.dll)
' 用法: b962_winhttp_native.exe <base-url>   (本地回环服务 tests/b962_winhttp_serve.ps1)
' 断言在 tests/run_tests.ps1 的 winhttp_native_* (Test-WinHttpLocal)。
' 覆盖: 对象身份 / Option 默认与读写 (含现代 TLS 默认 10240=0x2800) /
'       GET / POST / 404 / 响应头 / ResponseBody / WaitForResponse 同步与异步。

Private Function HasStr(ByVal s As String, ByVal needle As String) As Boolean
    HasStr = (InStr(1, s, needle) > 0)
End Function

Sub Main()
    Dim url As String
    url = Command$
    Dim xhr As Object
    Set xhr = CreateObject("WinHttp.WinHttpRequest.5.1")
    Debug.Print "B962-TYPE=" & TypeName(xhr)
    Debug.Print "B962-OPT9-DEFAULT=" & CStr(CLng(xhr.Option(9)))
    xhr.Option(9) = 2048
    Debug.Print "B962-OPT9-SET=" & CStr(CLng(xhr.Option(9)))
    xhr.Option(9) = 10240
    Debug.Print "B962-OPT9-MODERN=" & CStr(CLng(xhr.Option(9)))
    Debug.Print "B962-OPT6=" & CStr(xhr.Option(6))
    xhr.SetTimeouts 5000, 5000, 10000, 10000

    xhr.Open "GET", url & "/text", False
    xhr.SetRequestHeader "X-B962", "hello"
    xhr.Send
    Debug.Print "B962-STATUS=" & CStr(xhr.Status)
    Debug.Print "B962-STATUSTEXT=" & xhr.StatusText
    Debug.Print "B962-TEXT=" & xhr.ResponseText
    Debug.Print "B962-HDR=" & xhr.GetResponseHeader("X-B962-R")
    Dim all As String
    all = xhr.GetAllResponseHeaders()
    Debug.Print "B962-ALLHDR=" & CStr(HasStr(all, "X-B962-R: yes"))
    Dim b() As Byte
    b = xhr.ResponseBody
    Debug.Print "B962-BODY-UB=" & CStr(UBound(b))
    Debug.Print "B962-BODY0=" & CStr(b(0))
    Debug.Print "B962-WAIT-SYNC=" & CStr(xhr.WaitForResponse(1000))

    ' 异步 + WaitForResponse
    Dim a As Object
    Set a = CreateObject("WinHttp.WinHttpRequest.5.1")
    a.Open "GET", url & "/text", True
    a.Send
    Debug.Print "B962-WAIT-ASYNC=" & CStr(a.WaitForResponse(10))
    Debug.Print "B962-ASYNC-STATUS=" & CStr(a.Status)
    Debug.Print "B962-ASYNC-TEXT=" & a.ResponseText

    ' POST 回显
    Dim p As Object
    Set p = CreateObject("WinHttp.WinHttpRequest.5.1")
    p.Open "POST", url & "/echo", False
    p.SetRequestHeader "X-B962", "post-hdr"
    p.Send "PING"
    Debug.Print "B962-POST=" & p.ResponseText

    ' 404 路径
    Dim n As Object
    Set n = CreateObject("WinHttp.WinHttpRequest.5.1")
    n.Open "GET", url & "/missing", False
    n.Send
    Debug.Print "B962-404=" & CStr(n.Status)

    ' 前期申明 (不引用 typelib, 直接编译 .bas): Dim ... As New WinHttp.WinHttpRequest
    Dim e As New WinHttp.WinHttpRequest
    Debug.Print "B962-EARLY-TYPE=" & TypeName(e)
    Debug.Print "B962-EARLY-OPT9=" & CStr(CLng(e.Option(9)))
    e.Open "GET", url & "/text", False
    e.Send
    Debug.Print "B962-EARLY-STATUS=" & CStr(e.Status)
    Debug.Print "B962-EARLY-TEXT=" & e.ResponseText

    ' SetClientCertificate: 库路径解析 (不存在的证书 / 非法路径均不崩, 普通请求照常)
    Dim cc As New WinHttp.WinHttpRequest
    cc.SetClientCertificate "CURRENT_USER\MY\B962-NoSuchCert"
    cc.Open "GET", url & "/text", False
    cc.Send
    Debug.Print "B962-CLIENTCERT-STATUS=" & CStr(cc.Status)
    Dim cc2 As New WinHttp.WinHttpRequest
    cc2.SetClientCertificate "nonsense"
    cc2.Open "GET", url & "/text", False
    cc2.Send
    Debug.Print "B962-CLIENTCERT-BADPATH-STATUS=" & CStr(cc2.Status)

    Debug.Print "B962-DONE"
End Sub
