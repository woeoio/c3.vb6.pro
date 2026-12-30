Attribute VB_Name = "modWshom"
'=====================================================================
' WSHOMNative - modWshom.bas
' Win32 ???????API ??????????????????????????????????
' vtable ?????IShellLink ????????????
' ????????? wshom.ocx / cscript.exe / wscript.exe / VBS ???��
'=====================================================================
Option Explicit

'------------------- ?????????????? wshom ???�� -------------------
Public Const WSHOM_NAME As String = "Windows Script Host"
Public Const WSHOM_VERSION As String = "5.8"       ' ???? wshom.ocx 5.8
Public Const WSHOM_BUILD As Long = 16384           ' BuildVersion ?��?

' WshScriptExec.Status
Public Const wshRunning As Long = 0
Public Const wshFinished As Long = 1
Public Const wshFailed As Long = 2

' WshShell.LogEvent ??????? EVENTLOG_* ????
Public Const WshSuccess As Long = 0
Public Const WshError As Long = 1
Public Const WshWarning As Long = 2
Public Const WshInformation As Long = 4
Public Const WshAuditSuccess As Long = 8
Public Const WshAuditFailure As Long = 16

Public Const INFINITE As Long = -1&
Public Const STILL_ACTIVE As Long = 259
Public Const CREATE_NO_WINDOW As Long = &H8000000
Public Const STARTF_USESHOWWINDOW As Long = &H1
Public Const STARTF_USESTDHANDLES As Long = &H100
Public Const HANDLE_FLAG_INHERIT As Long = 1

Public Const STD_INPUT_HANDLE As Long = -10&
Public Const STD_OUTPUT_HANDLE As Long = -11&
Public Const STD_ERROR_HANDLE As Long = -12&
Public Const ATTACH_PARENT_PROCESS As Long = -1&

' ????
Public Const HKEY_CLASSES_ROOT As Long = &H80000000
Public Const HKEY_CURRENT_USER As Long = &H80000001
Public Const HKEY_LOCAL_MACHINE As Long = &H80000002
Public Const HKEY_USERS As Long = &H80000003
Public Const HKEY_CURRENT_CONFIG As Long = &H80000005
Public Const KEY_QUERY_VALUE As Long = &H1
Public Const KEY_SET_VALUE As Long = &H2
Public Const KEY_CREATE_SUB_KEY As Long = &H4
Public Const KEY_ENUMERATE_SUB_KEYS As Long = &H8
Public Const REG_OPTION_NON_VOLATILE As Long = 0
Public Const REG_NONE As Long = 0
Public Const REG_SZ As Long = 1
Public Const REG_EXPAND_SZ As Long = 2
Public Const REG_BINARY As Long = 3
Public Const REG_DWORD As Long = 4
Public Const REG_MULTI_SZ As Long = 7
Public Const ERROR_SUCCESS As Long = 0
Public Const ERROR_MORE_DATA As Long = 234
Public Const ERROR_NO_MORE_ITEMS As Long = 259
Public Const ERROR_ENVVAR_NOT_FOUND As Long = 203

' vtable / DispCallFunc
Public Const CC_STDCALL As Long = 4
Public Const VT_HRESULT As Integer = 24
Public Const VT_I2 As Integer = 2
Public Const VT_I4 As Integer = 3
Public Const VT_BSTR As Integer = 8

'------------------- ???? -------------------
Public Type GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(7) As Byte
End Type

Public Type SECURITY_ATTRIBUTES
    nLength As Long
    lpSecurityDescriptor As Long
    bInheritHandle As Long
End Type

Public Type STARTUPINFOA
    cb As Long
    lpReserved As Long
    lpDesktop As Long
    lpTitle As Long
    dwX As Long
    dwY As Long
    dwXSize As Long
    dwYSize As Long
    dwXCountChars As Long
    dwYCountChars As Long
    dwFillAttribute As Long
    dwFlags As Long
    wShowWindow As Integer
    cbReserved2 As Integer
    lpReserved2 As Long
    hStdInput As Long
    hStdOutput As Long
    hStdError As Long
End Type

Public Type PROCESS_INFORMATION
    hProcess As Long
    hThread As Long
    dwProcessId As Long
    dwThreadId As Long
End Type

Public Type NETRESOURCEA
    dwScope As Long
    dwType As Long
    dwDisplayType As Long
    dwUsage As Long
    lpLocalName As Long
    lpRemoteName As Long
    lpComment As Long
    lpProvider As Long
End Type

'------------------- API ???? -------------------
' kernel32
Public Declare Function GetModuleFileNameA Lib "kernel32" (ByVal hModule As Long, ByVal lpFilename As String, ByVal nSize As Long) As Long
Public Declare Function GetCurrentDirectoryA Lib "kernel32" (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long
Public Declare Function SetCurrentDirectoryA Lib "kernel32" (ByVal lpPathName As String) As Long
Public Declare Function ExpandEnvironmentStringsA Lib "kernel32" (ByVal lpSrc As String, ByVal lpDst As String, ByVal nSize As Long) As Long
Public Declare Function GetEnvironmentStringsA Lib "kernel32" () As Long
Public Declare Function FreeEnvironmentStringsA Lib "kernel32" (ByVal p As Long) As Long
Public Declare Function GetEnvironmentVariableA Lib "kernel32" (ByVal lpName As String, ByVal lpBuffer As String, ByVal nSize As Long) As Long
Public Declare Function SetEnvironmentVariableA Lib "kernel32" (ByVal lpName As String, lpValue As Any) As Long
Public Declare Sub apiSleep Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
Public Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)
Public Declare Function GetCommandLineW Lib "kernel32" () As Long
Public Declare Function lstrlenA Lib "kernel32" (ByVal p As Long) As Long
Public Declare Function lstrlenW Lib "kernel32" (ByVal p As Long) As Long
Public Declare Function GetComputerNameA Lib "kernel32" (ByVal lpBuffer As String, ByRef nSize As Long) As Long
Public Declare Function GetModuleHandleA Lib "kernel32" (ByVal lpModuleName As String) As Long
Public Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long

Public Declare Function CreateProcessA Lib "kernel32" (ByVal lpApplicationName As Long, lpCommandLine As Any, ByVal lpProcessAttributes As Long, ByVal lpThreadAttributes As Long, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As Long, ByVal lpCurrentDirectory As Long, lpStartupInfo As STARTUPINFOA, lpProcessInformation As PROCESS_INFORMATION) As Long
Public Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long
Public Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As Long, ByRef lpExitCode As Long) As Long
Public Declare Function TerminateProcess Lib "kernel32" (ByVal hProcess As Long, ByVal uExitCode As Long) As Long
Public Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long

Public Declare Function CreatePipe Lib "kernel32" (ByRef phReadPipe As Long, ByRef phWritePipe As Long, ByRef lpPipeAttributes As SECURITY_ATTRIBUTES, ByVal nSize As Long) As Long
Public Declare Function SetHandleInformation Lib "kernel32" (ByVal hObject As Long, ByVal dwMask As Long, ByVal dwFlags As Long) As Long
Public Declare Function ReadFile Lib "kernel32" (ByVal hFile As Long, lpBuffer As Any, ByVal nNumberOfBytesToRead As Long, ByRef lpNumberOfBytesRead As Long, ByVal lpOverlapped As Long) As Long
Public Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, lpBuffer As Any, ByVal nNumberOfBytesToWrite As Long, ByRef lpNumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long
Public Declare Function PeekNamedPipe Lib "kernel32" (ByVal hNamedPipe As Long, ByVal lpBuffer As Long, ByVal nBufferSize As Long, ByVal lpBytesRead As Long, ByRef lpTotalBytesAvail As Long, ByVal lpBytesLeftThisMessage As Long) As Long

Public Declare Function AllocConsole Lib "kernel32" () As Long
Public Declare Function FreeConsole Lib "kernel32" () As Long
Public Declare Function AttachConsole Lib "kernel32" (ByVal dwProcessId As Long) As Long
Public Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As Long

' user32
Public Declare Function MessageBoxA Lib "user32" (ByVal hWnd As Long, ByVal lpText As String, ByVal lpCaption As String, ByVal uType As Long) As Long
Public Declare Function MapVirtualKeyA Lib "user32" (ByVal uCode As Long, ByVal uMapType As Long) As Long
Public Declare Function VkKeyScanA Lib "user32" (ByVal ch As Byte) As Integer
Public Declare Sub keybd_event Lib "user32" (ByVal bVk As Byte, ByVal bScan As Byte, ByVal dwFlags As Long, ByVal dwExtraInfo As Long)
Public Declare Function GetWindowTextA Lib "user32" (ByVal hWnd As Long, ByVal lpString As String, ByVal cch As Long) As Long
Public Declare Function EnumWindows Lib "user32" (ByVal lpEnumFunc As Long, ByVal lParam As Long) As Long
Public Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function IsIconic Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function ShowWindow Lib "user32" (ByVal hWnd As Long, ByVal nCmdShow As Long) As Long
Public Declare Function SendMessageTimeoutA Lib "user32" (ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long, ByVal fuFlags As Long, ByVal uTimeout As Long, ByRef lpdwResult As Long) As Long

' advapi32 / secur32
Public Declare Function RegOpenKeyExA Lib "advapi32" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, ByRef phkResult As Long) As Long
Public Declare Function RegCreateKeyExA Lib "advapi32" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal Reserved As Long, ByVal lpClass As String, ByVal dwOptions As Long, ByVal samDesired As Long, ByRef lpSecurityAttributes As SECURITY_ATTRIBUTES, ByRef phkResult As Long, ByRef lpdwDisposition As Long) As Long
Public Declare Function RegCloseKey Lib "advapi32" (ByVal hKey As Long) As Long
Public Declare Function RegQueryValueExA Lib "advapi32" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, ByRef lpType As Long, lpData As Any, ByRef lpcbData As Long) As Long
Public Declare Function RegSetValueExA Lib "advapi32" (ByVal hKey As Long, ByVal lpValueName As String, ByVal Reserved As Long, ByVal dwType As Long, lpData As Any, ByVal cbData As Long) As Long
Public Declare Function RegDeleteValueA Lib "advapi32" (ByVal hKey As Long, ByVal lpValueName As String) As Long
Public Declare Function RegDeleteKeyA Lib "advapi32" (ByVal hKey As Long, ByVal lpSubKey As String) As Long
Public Declare Function RegEnumValueA Lib "advapi32" (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpValueName As String, ByRef lpcbValueName As Long, ByVal lpReserved As Long, ByRef lpType As Long, lpData As Any, ByRef lpcbData As Long) As Long
Public Declare Function RegisterEventSourceA Lib "advapi32" (ByVal lpUNCServerName As Long, ByVal lpSourceName As String) As Long
Public Declare Function ReportEventA Lib "advapi32" (ByVal hEventLog As Long, ByVal wType As Long, ByVal wCategory As Long, ByVal dwEventID As Long, ByVal lpUserSid As Long, ByVal wNumStrings As Long, ByVal dwDataSize As Long, lpStrings As Long, ByVal lpRawData As Long) As Long
Public Declare Function DeregisterEventSource Lib "advapi32" (ByVal hEventLog As Long) As Long
Public Declare Function GetUserNameA Lib "advapi32" (ByVal lpBuffer As String, ByRef nSize As Long) As Long
Public Declare Function GetUserNameExA Lib "secur32" (ByVal NameFormat As Long, ByVal lpNameBuffer As String, ByRef nSize As Long) As Long

' mpr??????????????
Public Declare Function WNetAddConnection2A Lib "mpr" (ByRef lpNetResource As NETRESOURCEA, lpPassword As Any, lpUsername As Any, ByVal dwFlags As Long) As Long
Public Declare Function WNetCancelConnection2A Lib "mpr" (ByVal lpName As String, ByVal dwFlags As Long, ByVal fForce As Long) As Long
Public Declare Function WNetOpenEnumA Lib "mpr" (ByVal dwScope As Long, ByVal dwType As Long, ByVal dwUsage As Long, ByVal lpNetResource As Long, ByRef lphEnum As Long) As Long
Public Declare Function WNetEnumResourceA Lib "mpr" (ByVal hEnum As Long, ByRef lpcCount As Long, lpBuffer As Any, ByRef lpBufferSize As Long) As Long
Public Declare Function WNetCloseEnum Lib "mpr" (ByVal hEnum As Long) As Long

' winspool?????????
Public Declare Function EnumPrintersA Lib "winspool.drv" (ByVal Flags As Long, ByVal Name As String, ByVal Level As Long, lpPrinterEnum As Any, ByVal cbBuf As Long, ByRef pcbNeeded As Long, ByRef pcReturned As Long) As Long
Public Declare Function SetDefaultPrinterA Lib "winspool.drv" (ByVal pPrinterName As String) As Long
Public Declare Function AddPrinterConnectionA Lib "winspool.drv" (ByVal pName As String) As Long
Public Declare Function DeletePrinterConnectionA Lib "winspool.drv" (ByVal pName As String) As Long

' ole32 / oleaut / shell32
Public Declare Function CoCreateInstance Lib "ole32" (ByRef rclsid As GUID, ByVal pUnkOuter As Long, ByVal dwClsContext As Long, ByRef riid As GUID, ByRef ppv As Long) As Long
Public Declare Function DispCallFunc Lib "oleaut32" (ByVal pvInstance As Long, ByVal oVft As Long, ByVal lCc As Long, ByVal vtReturn As Integer, ByVal cActuals As Long, ByVal prgpVarg As Long, ByVal prgVt As Long, ByVal pvArg As Long) As Long
Public Declare Function SHGetSpecialFolderPathA Lib "shell32" (ByVal hwndOwner As Long, ByVal lpszPath As String, ByVal csidl As Long, ByVal fCreate As Long) As Long

' ??�U??????????��?????? As Any ???��
Public Declare Sub CopyMemA Lib "kernel32" Alias "RtlMoveMemory" (ByVal dst As Long, ByVal src As Long, ByVal nBytes As Long)
Public Declare Sub CopyMemW Lib "kernel32" Alias "RtlMoveMemory" (ByVal dst As Long, ByVal src As Long, ByVal nBytes As Long)
Public Declare Sub OutputDebugStringA Lib "kernel32" (ByVal lpOutputString As String)

' ??????????
Public Const wshErr_Invalid As Long = 5            ' ???????/?????
Public Const wshErr_NotFound As Long = &H80070002  ' ???/????????

'=====================================================================
' GUID / vtable ????
'=====================================================================
' --- hoisted module declarations (VB6Mini requires declarations before procedures) ---
Public g_CmdLineOverride As String   ' ????/?????????????
Public g_Parsed As Boolean
Private mEnumTarget As String
Private mEnumFound As Long
Public g_CountAll As Long
Public g_CountNamed As Long
Public g_CountUnnamed As Long

' --- hoisted module declarations (VB6: module-level vars must precede any procedure) ---
Public g_Raw() As String        ' ???????????????
Public g_Kind() As Integer      ' 0=��???? 1=????
Public g_Nm() As String
Public g_Vv() As Variant
Public g_NamedName() As String
Public g_NamedVal() As Variant
Public g_Unnamed() As Variant

' --- hoisted module declarations (must precede procedures for VB6) ---
Private mEnumMode As Long       ' 0=??? 1=?? 2=????

Public Function GuidFromStr(ByVal s As String) As GUID
    Dim g As GUID
    s = Replace(s, "{", ""): s = Replace(s, "}", ""): s = Replace(s, "-", "")
    g.Data1 = CLng(Val("&H" & Mid(s, 1, 8)))
    g.Data2 = CInt(Val("&H" & Mid(s, 9, 4)))
    g.Data3 = CInt(Val("&H" & Mid(s, 13, 4)))
    Dim i As Long
    For i = 0 To 7
        g.Data4(i) = CByte(Val("&H" & Mid(s, 17 + i * 2, 2)))
    Next
    GuidFromStr = g
End Function

' ??? vtable ????????????????? oVft=0 ?????????????
' a()/t() ????? Variant ???? VARTYPE??vtRet ????? VARTYPE??vRet ????????
Public Function VtInvoke(ByVal pTarget As Long, ByVal oVft As Long, _
                         ByVal cArgs As Long, ByRef a() As Variant, ByRef t() As Integer, _
                         ByVal vtRet As Integer, ByRef vRet As Variant) As Long
    Dim pv() As Long, i As Long
    ' prgpvarg needs, per arg, the ADDRESS where the VALUE lives.
    ' a(i) is a Variant whose payload (the pointer/long we stored) sits at base+4.
    If cArgs <= 0 Then
        VtInvoke = DispCallFunc(pTarget, oVft, CC_STDCALL, 3, 0, 0, 0, VarPtr(vRet))
    Else
        ReDim pv(0 To cArgs - 1)
        For i = 0 To cArgs - 1
            ' oleauto.h: prgpvarg is VARIANT** -- each element = address of the
            ' VARIANT itself (DispCallFunc unwraps payload per prgvt[i]).
            pv(i) = VarPtr(a(i))
        Next
        VtInvoke = DispCallFunc(pTarget, oVft, CC_STDCALL, 3, cArgs, VarPtr(t(0)), VarPtr(pv(0)), VarPtr(vRet))
    End If
End Function

'=====================================================================
' ?????/??????????
'=====================================================================
Public Sub AnsiWithNullTo(ByVal s As String, ByRef out() As Byte)
    If Len(s) = 0 Then
        ReDim out(0 To 0)
        out(0) = 0
        Exit Sub
    End If
    Dim t() As Byte, i As Long, ub As Long
    t = StrConv(s, vbFromUnicode)
    ub = UBound(t)
    ReDim out(0 To ub + 1)
    For i = 0 To ub
        out(i) = t(i)
    Next i
    out(ub + 1) = 0
End Sub

Public Function BufToStr(b() As Byte) As String
    Dim s As String
    s = StrConv(b, vbUnicode)
    Dim p As Long
    p = InStr(s, vbNullChar)
    If p > 0 Then s = Left(s, p - 1)
    BufToStr = s
End Function

Public Function PtrToAnsiStr(ByVal p As Long) As String
    Dim n As Long
    n = lstrlenA(p)
    If n <= 0 Then Exit Function
    Dim b() As Byte
    ReDim b(0 To n - 1)
    CopyMemA VarPtr(b(0)), p, n
    PtrToAnsiStr = StrConv(b, vbUnicode)
End Function

Public Function PtrToWideStr(ByVal p As Long) As String
    Dim n As Long
    n = lstrlenW(p)
    If n <= 0 Then Exit Function
    Dim s As String
    s = Space(n)
    CopyMemW StrPtr(s), p, n * 2
    PtrToWideStr = s
End Function

'=====================================================================
' ???????
'=====================================================================
Public Function HostExePath() As String
    Dim s As String
    s = Space(520)
    Dim n As Long
    n = GetModuleFileNameA(0&, s, 520)
    HostExePath = Left(s, n)
End Function

'=====================================================================
' ???????cscript ?????????????
'=====================================================================
Public Function WshHasConsole() As Boolean
    Dim h As Long
    h = GetStdHandle(STD_OUTPUT_HANDLE)
    WshHasConsole = (h <> 0 And h <> -1)
End Function

Public Function WshEnsureConsole() As Boolean
    If WshHasConsole() Then WshEnsureConsole = True: Exit Function
    If AttachConsole(ATTACH_PARENT_PROCESS) <> 0 Then
        ' ????????????????
    ElseIf AllocConsole() <> 0 Then
        ' ???????????
    Else
        Exit Function
    End If
    Dim h As Long
    h = GetStdHandle(STD_OUTPUT_HANDLE)
    WshEnsureConsole = (h <> 0 And h <> -1)
End Function

Public Sub WshConsoleWrite(ByVal hStd As Long, ByVal s As String)
    If hStd = 0 Or hStd = -1 Then Exit Sub
    If Len(s) = 0 Then Exit Sub
    Dim b() As Byte, w As Long
    b = StrConv(s, vbFromUnicode)
    WriteFile hStd, b(0), UBound(b) + 1, w, 0&
End Sub

Public Function WshConsoleReadLine(ByVal hStd As Long) As String
    If hStd = 0 Or hStd = -1 Then Exit Function
    Dim b(0 To 0) As Byte, n As Long, s As String
    Do
        If ReadFile(hStd, b(0), 1, n, 0&) = 0 Then Exit Do
        If n = 0 Then Exit Do
        If b(0) = 10 Then Exit Do          ' LF
        If b(0) <> 13 Then s = s & Chr(b(0))   ' ???? CR
    Loop
    WshConsoleReadLine = s
End Function

'=====================================================================
' ?????WshShell.Run / Exec??
'=====================================================================
' style<0 ?????????????????wait=True ???????????????? 0?????? WSH????
Public Function WshRunProcess(ByVal cmdline As String, ByVal style As Long, ByVal wait As Boolean) As Long
    Dim si As STARTUPINFOA, pi As PROCESS_INFORMATION
    si.cb = LenB(si)
    If style >= 0 Then
        si.dwFlags = STARTF_USESHOWWINDOW
        si.wShowWindow = CInt(style)
    End If
    Dim cmd() As Byte
    cmdline = WshExpandEnv(cmdline)
    AnsiWithNullTo cmdline, cmd
    If CreateProcessA(0&, cmd(0), 0&, 0&, 0&, 0&, 0&, 0&, si, pi) = 0 Then
        Err.Raise (&H80070000 Or Err.LastDllError), "WshShell.Run", _
            "???????????: " & cmdline
    End If
    CloseHandle pi.hThread
    If wait Then
        WaitForSingleObject pi.hProcess, INFINITE
        Dim code As Long
        GetExitCodeProcess pi.hProcess, code
        CloseHandle pi.hProcess
        WshRunProcess = code
    Else
        CloseHandle pi.hProcess
        WshRunProcess = 0
    End If
End Function

' ?????????????WshRemote.Execute ???????????????? PID??
Public Sub WshStartProcess(ByVal cmdline As String, ByRef hProc As Long, ByRef pid As Long)
    Dim si As STARTUPINFOA, pi As PROCESS_INFORMATION
    si.cb = LenB(si)
    Dim cmd() As Byte
    cmdline = WshExpandEnv(cmdline)
    AnsiWithNullTo cmdline, cmd
    If CreateProcessA(0&, cmd(0), 0&, 0&, 0&, 0&, 0&, 0&, si, pi) = 0 Then
        hProc = 0: pid = 0
        Err.Raise (&H80070000 Or Err.LastDllError), "WshRemote.Execute", _
            "???????????: " & cmdline
    End If
    CloseHandle pi.hThread
    hProc = pi.hProcess
    pid = pi.dwProcessId
End Sub

' ????????? stdio ????????WshScriptExec ?????
' hInW=??��?????hOutR/hErrR=??????��??
Public Sub WshCreateExec(ByVal cmdline As String, ByRef hProc As Long, ByRef pid As Long, _
                         ByRef hInW As Long, ByRef hOutR As Long, ByRef hErrR As Long)
    Dim sa As SECURITY_ATTRIBUTES
    sa.nLength = LenB(sa)
    sa.bInheritHandle = 1
    Dim inR As Long, outW As Long, errW As Long
    If CreatePipe(inR, hInW, sa, 0) = 0 Then Err.Raise wshErr_Invalid, "WshShell.Exec", "??????????"
    If CreatePipe(hOutR, outW, sa, 0) = 0 Then Err.Raise wshErr_Invalid, "WshShell.Exec", "??????????"
    If CreatePipe(hErrR, errW, sa, 0) = 0 Then Err.Raise wshErr_Invalid, "WshShell.Exec", "??????????"
    ' ??????????????????
    SetHandleInformation hInW, HANDLE_FLAG_INHERIT, 0
    SetHandleInformation hOutR, HANDLE_FLAG_INHERIT, 0
    SetHandleInformation hErrR, HANDLE_FLAG_INHERIT, 0

    Dim si As STARTUPINFOA, pi As PROCESS_INFORMATION
    si.cb = LenB(si)
    si.dwFlags = STARTF_USESTDHANDLES Or STARTF_USESHOWWINDOW
    si.wShowWindow = 0   ' SW_HIDE
    si.hStdInput = inR
    si.hStdOutput = outW
    si.hStdError = errW

    Dim cmd() As Byte
    cmdline = WshExpandEnv(cmdline)
    AnsiWithNullTo cmdline, cmd
    If CreateProcessA(0&, cmd(0), 0&, 0&, 1&, CREATE_NO_WINDOW, 0&, 0&, si, pi) = 0 Then
        CloseHandle inR: CloseHandle hInW
        CloseHandle hOutR: CloseHandle outW
        CloseHandle hErrR: CloseHandle errW
        Err.Raise (&H80070000 Or Err.LastDllError), "WshShell.Exec", _
            "???????????: " & cmdline
    End If
    CloseHandle inR
    CloseHandle outW
    CloseHandle errW
    CloseHandle pi.hThread
    hProc = pi.hProcess
    pid = pi.dwProcessId
End Sub

'=====================================================================
' ??????RegRead / RegWrite / RegDelete / ????????
'=====================================================================
Public Function RegRootByName(ByVal s As String) As Long
    Select Case UCase(s)
        Case "HKCR", "HKEY_CLASSES_ROOT": RegRootByName = HKEY_CLASSES_ROOT
        Case "HKCU", "HKEY_CURRENT_USER": RegRootByName = HKEY_CURRENT_USER
        Case "HKLM", "HKEY_LOCAL_MACHINE": RegRootByName = HKEY_LOCAL_MACHINE
        Case "HKU", "HKEY_USERS": RegRootByName = HKEY_USERS
        Case "HKCC", "HKEY_CURRENT_CONFIG": RegRootByName = HKEY_CURRENT_CONFIG
    End Select
End Function

' ??? "HKLM\Sub\Key\Value" / "HKLM\Sub\Key\"????????
Public Sub RegSplitPath(ByVal s As String, ByRef hRoot As Long, ByRef sSub As String, ByRef sVal As String)
    Dim p As Long
    p = InStr(s, "\")
    If p = 0 Then Err.Raise wshErr_Invalid, "WshShell.RegRead", "????��????? '\'??" & s
    hRoot = RegRootByName(Left(s, p - 1))
    If hRoot = 0 Then Err.Raise wshErr_Invalid, "WshShell.RegRead", "?????????????????" & s
    Dim rest As String, r As Long
    rest = Mid(s, p + 1)
    r = InStrRev(rest, "\")
    If r > 0 Then
        sSub = Left(rest, r - 1)
        sVal = Mid(rest, r + 1)
    Else
        sSub = ""
        sVal = rest
    End If
End Sub

Public Function RegReadValue(ByVal path As String) As Variant
    Dim hRoot As Long, sSub As String, sVal As String
    RegSplitPath path, hRoot, sSub, sVal
    Dim hKey As Long, opened As Boolean
    If Len(sSub) = 0 Then
        hKey = hRoot
    Else
        If RegOpenKeyExA(hRoot, sSub, 0, KEY_QUERY_VALUE, hKey) <> 0 Then
            Err.Raise wshErr_NotFound, "WshShell.RegRead", "????????????????????" & path
        End If
        opened = True
    End If
    On Error GoTo Done
    Dim t As Long, cb As Long, hr As Long
    hr = RegQueryValueExA(hKey, sVal, 0&, t, ByVal 0&, cb)
    If hr <> 0 And hr <> ERROR_MORE_DATA Then
        If opened Then RegCloseKey hKey
        Err.Raise wshErr_NotFound, "WshShell.RegRead", "????????????" & path
    End If
    Dim b() As Byte, s As String, d As Long, c2 As Long, p As Long
    Select Case t
        Case REG_SZ, REG_EXPAND_SZ
            If cb < 1 Then cb = 1
            ReDim b(0 To cb - 1)
            RegQueryValueExA hKey, sVal, 0&, t, b(0), cb
            s = BufToStr(b)
            If t = REG_EXPAND_SZ Then s = WshExpandEnv(s)
            RegReadValue = s
        Case REG_DWORD
            c2 = 4
            If RegQueryValueExA(hKey, sVal, 0&, t, d, c2) = 0 Then RegReadValue = d
        Case REG_BINARY
            If cb < 1 Then
                ReDim b(0 To 0)
            Else
                ReDim b(0 To cb - 1)
            End If
            RegQueryValueExA hKey, sVal, 0&, t, b(0), cb
            RegReadValue = b
        Case REG_MULTI_SZ
            If cb < 1 Then cb = 2
            ReDim b(0 To cb - 1)
            RegQueryValueExA hKey, sVal, 0&, t, b(0), cb
            s = StrConv(b, vbUnicode)
            Dim arr() As String, n As Long, part As Variant, i As Long
            ReDim arr(0 To cb)
            For Each part In Split(s, vbNullChar)
                If Len(part) > 0 Then
                    arr(n) = CStr(part)
                    n = n + 1
                End If
            Next
            If n = 0 Then
                RegReadValue = Array()
            Else
                Dim out() As String
                ReDim out(0 To n - 1)
                For i = 0 To n - 1
                    out(i) = arr(i)
                Next
                RegReadValue = out
            End If
        Case Else
            Err.Raise wshErr_Invalid, "WshShell.RegRead", "????????????????type=" & t & "????" & path
    End Select
Done:
    If opened And hKey <> 0 Then RegCloseKey hKey
    If Err.Number <> 0 Then Err.Raise Err.Number, Err.Source, Err.Description
End Function

Public Sub RegWriteValue(ByVal path As String, ByVal v As Variant, ByVal typ As String)
    Dim hRoot As Long, sSub As String, sVal As String
    RegSplitPath path, hRoot, sSub, sVal
    Dim hKey As Long, opened As Boolean, disp As Long
    Dim sa As SECURITY_ATTRIBUTES
    sa.nLength = LenB(sa)
    If Len(sSub) = 0 Then
        hKey = hRoot
    Else
        If RegCreateKeyExA(hRoot, sSub, 0, "", REG_OPTION_NON_VOLATILE, _
                           KEY_SET_VALUE Or KEY_CREATE_SUB_KEY, sa, hKey, disp) <> 0 Then
            Err.Raise (&H80070000 Or Err.LastDllError), "WshShell.RegWrite", "???????/??????????" & path
        End If
        opened = True
    End If
    On Error GoTo Done
    Dim s As String, d As Long, b() As Byte
    Select Case UCase(typ)
        Case "REG_SZ"
            s = CStr(v)
            RegSetValueExA hKey, sVal, 0&, REG_SZ, ByVal s, Len(s) + 1
        Case "REG_EXPAND_SZ"
            s = CStr(v)
            RegSetValueExA hKey, sVal, 0&, REG_EXPAND_SZ, ByVal s, Len(s) + 1
        Case "REG_DWORD"
            d = CLng(v)
            RegSetValueExA hKey, sVal, 0&, REG_DWORD, d, 4
        Case "REG_BINARY"
            b = v   ' Variant ???????
            RegSetValueExA hKey, sVal, 0&, REG_BINARY, b(0), UBound(b) + 1
        Case Else
            Err.Raise wshErr_Invalid, "WshShell.RegWrite", "???????????" & typ & "??????? REG_SZ / REG_EXPAND_SZ / REG_DWORD / REG_BINARY??"
    End Select
Done:
    If opened And hKey <> 0 Then RegCloseKey hKey
    If Err.Number <> 0 Then Err.Raise Err.Number, Err.Source, Err.Description
End Sub

Public Sub RegDeleteValueOrKey(ByVal path As String)
    Dim hRoot As Long, sSub As String, sVal As String
    RegSplitPath path, hRoot, sSub, sVal
    If Len(sSub) = 0 Then Err.Raise wshErr_Invalid, "WshShell.RegDelete", "?????????????" & path
    If Len(sVal) = 0 Then
        ' ��?? '\'???????????
        If RegDeleteKeyA(hRoot, sSub) <> 0 Then
            Err.Raise wshErr_NotFound, "WshShell.RegDelete", "?????????????????????" & path
        End If
    Else
        Dim hKey As Long
        If RegOpenKeyExA(hRoot, sSub, 0, KEY_SET_VALUE, hKey) <> 0 Then
            Err.Raise wshErr_NotFound, "WshShell.RegDelete", "?????????????" & path
        End If
        If RegDeleteValueA(hKey, sVal) <> 0 Then
            RegCloseKey hKey
            Err.Raise wshErr_NotFound, "WshShell.RegDelete", "????????????" & path
        End If
        RegCloseKey hKey
    End If
End Sub

' ?????????????????WshEnvironment ???????
Public Function RegEnumValueNames(ByVal hRoot As Long, ByVal sSub As String) As Variant
    Dim hKey As Long, opened As Boolean
    If Len(sSub) = 0 Then
        hKey = hRoot
    Else
        If RegOpenKeyExA(hRoot, sSub, 0, KEY_QUERY_VALUE Or KEY_ENUMERATE_SUB_KEYS, hKey) <> 0 Then
            RegEnumValueNames = Array()
            Exit Function
        End If
        opened = True
    End If
    Dim names() As String, n As Long, i As Long, hr As Long
    Dim sName As String, cb As Long, t As Long
    Const MAXV As Long = 512
    ReDim names(0 To MAXV - 1)
    For i = 0 To MAXV - 1
        sName = Space(512)
        cb = 512
        t = 0
        hr = RegEnumValueA(hKey, i, sName, cb, 0&, t, ByVal 0&, 0&)
        If hr <> 0 Then Exit For
        names(n) = Left(sName, cb)
        n = n + 1
    Next
    If opened Then RegCloseKey hKey
    If n = 0 Then
        RegEnumValueNames = Array()
    Else
        Dim out() As String
        ReDim out(0 To n - 1)
        For i = 0 To n - 1
            out(i) = names(i)
        Next
        RegEnumValueNames = out
    End If
End Function

'=====================================================================
' ??????????WshEnvironment??
'=====================================================================
' kind: 0=PROCESS 1=SYSTEM 2=USER 3=VOLATILE
Public Function EnvKind(ByVal strType As String) As Long
    Select Case UCase(strType)
        Case "PROCESS": EnvKind = 0
        Case "", "SYSTEM": EnvKind = 1
        Case "USER": EnvKind = 2
        Case "VOLATILE": EnvKind = 3
        Case Else: Err.Raise wshErr_Invalid, "WshShell.Environment", "��??????????" & strType
    End Select
End Function

Public Function EnvReadValue(ByVal kind As Long, ByVal name As String) As String
    On Error GoTo Fallback
    Select Case kind
        Case 0  ' PROCESS
            Dim buf As String, n As Long
            buf = Space(1024)
            n = GetEnvironmentVariableA(name, buf, 1024)
            If n = 0 Then
                If Err.LastDllError = ERROR_ENVVAR_NOT_FOUND Then Exit Function
                EnvReadValue = ""
            ElseIf n > 1024 Then
                buf = Space(n)
                GetEnvironmentVariableA name, buf, n
                EnvReadValue = Left(buf, n)
            Else
                EnvReadValue = Left(buf, n)
            End If
        Case 1
            EnvReadValue = CStr(RegReadValue("HKLM\SYSTEM\CurrentControlSet\Control\Session Manager\Environment\" & name))
        Case 2
            EnvReadValue = CStr(RegReadValue("HKCU\Environment\" & name))
        Case 3
            EnvReadValue = CStr(RegReadValue("HKCU\Volatile Environment\" & name))
    End Select
    Exit Function
Fallback:
    ' ??????? ?? ??????
End Function

Public Sub EnvWriteValue(ByVal kind As Long, ByVal name As String, ByVal v As String)
    Select Case kind
        Case 0
            SetEnvironmentVariableA name, ByVal CStr(v)
        Case 1
            RegWriteValue "HKLM\SYSTEM\CurrentControlSet\Control\Session Manager\Environment\" & name, v, "REG_SZ"
            BroadcastEnvChange
        Case 2
            RegWriteValue "HKCU\Environment\" & name, v, "REG_SZ"
            BroadcastEnvChange
        Case 3
            RegWriteValue "HKCU\Volatile Environment\" & name, v, "REG_SZ"
    End Select
End Sub

Public Sub EnvRemoveValue(ByVal kind As Long, ByVal name As String)
    On Error Resume Next
    Select Case kind
        Case 0
            SetEnvironmentVariableA name, 0&   ' NULL ?? ???
        Case 1
            RegDeleteValueOrKey "HKLM\SYSTEM\CurrentControlSet\Control\Session Manager\Environment\" & name
        Case 2
            RegDeleteValueOrKey "HKCU\Environment\" & name
        Case 3
            RegDeleteValueOrKey "HKCU\Volatile Environment\" & name
    End Select
    If kind = 1 Or kind = 2 Then BroadcastEnvChange
End Sub

' ???? "NAME=VALUE" ?????????
Public Function EnvList(ByVal kind As Long) As Variant
    Dim out() As String, n As Long, i As Long
    Select Case kind
        Case 0  ' PROCESS?????????
            Dim p As Long, s As String
            p = GetEnvironmentStringsA()
            If p = 0 Then
                EnvList = Array()
                Exit Function
            End If
            Do
                s = PtrToAnsiStr(p)
                If Len(s) = 0 Then Exit Do
                ReDim Preserve out(0 To n)
                out(n) = s
                n = n + 1
                p = p + lstrlenA(p) + 1
            Loop
            FreeEnvironmentStringsA p
        Case 1, 2, 3  ' ????
            Dim names As Variant, key As String
            If kind = 1 Then
                names = RegEnumValueNames(HKEY_LOCAL_MACHINE, "SYSTEM\CurrentControlSet\Control\Session Manager\Environment")
                key = "HKLM\SYSTEM\CurrentControlSet\Control\Session Manager\Environment"
            ElseIf kind = 2 Then
                names = RegEnumValueNames(HKEY_CURRENT_USER, "Environment")
                key = "HKCU\Environment"
            Else
                names = RegEnumValueNames(HKEY_CURRENT_USER, "Volatile Environment")
                key = "HKCU\Volatile Environment"
            End If
            Dim lb As Long, ub As Long
            lb = 0: ub = -1
            On Error Resume Next
            lb = LBound(names): ub = UBound(names)
            On Error GoTo 0
            For i = lb To ub
                If Len(names(i)) > 0 Then
                    ReDim Preserve out(0 To n)
                    out(n) = names(i) & "=" & EnvReadValue(kind, CStr(names(i)))
                    n = n + 1
                End If
            Next
    End Select
    If n = 0 Then
        EnvList = Array()
    Else
        Dim fin() As String, j As Long
        ReDim fin(0 To n - 1)
        For j = 0 To n - 1
            fin(j) = out(j)
        Next
        EnvList = fin
    End If
End Function

Public Sub BroadcastEnvChange()
    Dim b() As Byte, r As Long
    AnsiWithNullTo "Environment", b
    SendMessageTimeoutA &HFFFF&, &H1A, 0&, VarPtr(b(0)), 2, 1000, r   ' HWND_BROADCAST / WM_SETTINGCHANGE / SMTO_ABORTIFHUNG
End Sub

'=====================================================================
' ????????WshShell.LogEvent??
'=====================================================================
Public Function WshLogEvent(ByVal evType As Long, ByVal msg As String, ByVal src As String) As Boolean
    If Len(src) = 0 Then src = "WSH"
    Dim h As Long
    h = RegisterEventSourceA(0&, src)
    If h = 0 Then Exit Function
    Dim b() As Byte
    AnsiWithNullTo msg, b
    Dim ps(0 To 0) As Long
    ps(0) = VarPtr(b(0))
    WshLogEvent = (ReportEventA(h, evType, 0, 1, 0&, 1, 0, ps(0), 0&) <> 0)
    DeregisterEventSource h
End Function

'=====================================================================
' Popup???????????????? MessageBoxTimeoutA??
'=====================================================================
Public Function WshPopup(ByVal text As String, ByVal secs As Long, ByVal title As String, ByVal flags As Long) As Long
    If Len(title) = 0 Then title = "Windows Script Host"
    Dim p As Long
    p = GetProcAddress(GetModuleHandleA("user32"), "MessageBoxTimeoutA")
    If p <> 0 Then
        Dim tb() As Byte, cap() As Byte
        AnsiWithNullTo text, tb
        AnsiWithNullTo title, cap
        Dim a(0 To 5) As Variant, t(0 To 5) As Integer, r As Variant, i As Long
        a(0) = 0&: a(1) = CLng(VarPtr(tb(0))): a(2) = CLng(VarPtr(cap(0)))
        a(3) = flags
        a(4) = 0&                                  ' wLanguageId
        If secs <= 0 Then
            a(5) = -1&
        Else
            a(5) = CLng(secs) * 1000
        End If
        For i = 0 To 5
            t(i) = VT_I4
        Next
        VtInvoke 0, p, 6, a, t, VT_I4, r
        WshPopup = CLng(r)
    Else
        WshPopup = MessageBoxA(0&, text, title, flags)
    End If
End Function

'=====================================================================
' AppActivate????? ?? ?? ?? ??????
'=====================================================================

Private Function EnumWndProc(ByVal hWnd As Long, ByVal lParam As Long) As Long
    Dim s As String, n As Long
    s = Space(512)
    n = GetWindowTextA(hWnd, s, 512)
    s = Left(s, n)
    If Len(s) > 0 Then
        Select Case mEnumMode
            Case 0
                If StrComp(s, mEnumTarget, vbTextCompare) = 0 Then mEnumFound = hWnd
            Case 1
                If Len(s) >= Len(mEnumTarget) Then
                    If StrComp(Left(s, Len(mEnumTarget)), mEnumTarget, vbTextCompare) = 0 Then mEnumFound = hWnd
                End If
            Case 2
                If InStr(1, s, mEnumTarget, vbTextCompare) > 0 Then mEnumFound = hWnd
        End Select
    End If
    If mEnumFound <> 0 Then
        EnumWndProc = 0
    Else
        EnumWndProc = 1
    End If
End Function

Public Function WshAppActivate(ByVal title As String) As Boolean
    mEnumTarget = title
    mEnumFound = 0
    mEnumMode = 0
    EnumWindows AddressOf EnumWndProc, 0&
    If mEnumFound = 0 Then
        mEnumMode = 1
        EnumWindows AddressOf EnumWndProc, 0&
    End If
    If mEnumFound = 0 Then
        mEnumMode = 2
        EnumWindows AddressOf EnumWndProc, 0&
    End If
    If mEnumFound <> 0 Then
        If IsIconic(mEnumFound) Then ShowWindow mEnumFound, 9   ' SW_RESTORE
        WshAppActivate = (SetForegroundWindow(mEnumFound) <> 0)
    End If
End Function


'=====================================================================
' ?????????
'=====================================================================
Public Function WshExpandEnv(ByVal s As String) As String
    Dim buf As String, n As Long
    buf = Space(2048)
    n = ExpandEnvironmentStringsA(s, buf, 2048)
    If n > 2048 Then
        buf = Space(n)
        ExpandEnvironmentStringsA s, buf, n
        WshExpandEnv = Left(buf, n)
    ElseIf n > 0 Then
        WshExpandEnv = Left(buf, n - 1)
    Else
        WshExpandEnv = s
    End If
End Function

'=====================================================================
' ?????��?????????WshArguments / WshNamed / WshUnnamed??
'=====================================================================



Public Sub WshParseArgs()
    If g_Parsed Then Exit Sub
    g_Parsed = True

    Dim src As String, p As Long
    If Len(g_CmdLineOverride) > 0 Then
        src = g_CmdLineOverride
    Else
        src = VBA.Command
        If Len(src) = 0 Then
            p = GetCommandLineW()
            If p <> 0 Then src = StripFirstToken(PtrToWideStr(p))
        End If
    End If

    Dim toks() As String, nT As Long
    Tokenize src, toks, nT
    If nT = 0 Then Exit Sub

    ReDim g_Raw(0 To nT - 1)
    ReDim g_Kind(0 To nT - 1)
    ReDim g_Nm(0 To nT - 1)
    ReDim g_Vv(0 To nT - 1)
    ReDim g_NamedName(0 To nT - 1)
    ReDim g_NamedVal(0 To nT - 1)
    ReDim g_Unnamed(0 To nT - 1)

    Dim i As Long, tok As String, c1 As String
    Dim body As String, nm As String, vv As Variant
    For i = 0 To nT - 1
        tok = toks(i)
        g_Raw(i) = tok
        c1 = Left(tok, 1)
        If (c1 = "/" Or c1 = "-") And Len(tok) > 1 Then
            body = Mid(tok, 2)
            p = InStr(body, ":")
            If p > 0 Then
                nm = Left(body, p - 1)
                vv = Mid(body, p + 1)
                If Len(vv) >= 2 Then
                    If Left(vv, 1) = """" And Right(vv, 1) = """" Then vv = Mid(vv, 2, Len(vv) - 2)
                End If
            Else
                nm = body
                vv = True      ' /flag ??? ?? True
            End If
            If Len(nm) = 0 Then
                g_Kind(i) = 0
                g_Vv(i) = tok
                g_Unnamed(g_CountUnnamed) = tok
                g_CountUnnamed = g_CountUnnamed + 1
            Else
                g_Kind(i) = 1
                g_Nm(i) = nm
                g_Vv(i) = vv
                g_NamedName(g_CountNamed) = nm
                g_NamedVal(g_CountNamed) = vv
                g_CountNamed = g_CountNamed + 1
            End If
        Else
            g_Kind(i) = 0
            g_Vv(i) = tok
            g_Unnamed(g_CountUnnamed) = tok
            g_CountUnnamed = g_CountUnnamed + 1
        End If
    Next
    g_CountAll = nT
End Sub

Private Sub Tokenize(ByVal s As String, ByRef toks() As String, ByRef n As Long)
    Dim i As Long, L As Long, cur As String, inQ As Boolean, c As String
    L = Len(s)
    i = 1
    Do While i <= L
        c = Mid(s, i, 1)
        If c = """" Then
            inQ = Not inQ
            i = i + 1
        ElseIf (c = " " Or c = vbTab) And Not inQ Then
            If Len(cur) > 0 Then
                ReDim Preserve toks(0 To n)
                toks(n) = cur
                n = n + 1
                cur = ""
            End If
            i = i + 1
        Else
            cur = cur & c
            i = i + 1
        End If
    Loop
    If Len(cur) > 0 Then
        ReDim Preserve toks(0 To n)
        toks(n) = cur
        n = n + 1
    End If
End Sub

Private Function StripFirstToken(ByVal s As String) As String
    s = Trim(s)
    If Left(s, 1) = """" Then
        Dim p As Long
        p = InStr(2, s, """")
        If p = 0 Then Exit Function
        If p + 1 <= Len(s) Then
            If Mid(s, p + 1, 1) = " " Then p = p + 1
        End If
        StripFirstToken = Mid(s, p + 1)
    Else
        Dim q As Long
        q = InStr(s, " ")
        If q = 0 Then Exit Function
        StripFirstToken = Mid(s, q + 1)
    End If
End Function

'=====================================================================
' ????/??????????
'=====================================================================
Public Function WshComputerName() As String
    Dim s As String, n As Long, r As Long
    s = Space(256)
    n = 256
    r = GetComputerNameA(s, n)
    If r <> 0 Then WshComputerName = Left(s, n)
End Function

Public Function WshUserName() As String
    Dim s As String, n As Long, r As Long
    s = Space(256)
    n = 256
    r = GetUserNameA(s, n)
    If r <> 0 Then WshUserName = Left(s, n - 1)
End Function

Public Function WshUserDomain() As String
    Dim s As String, n As Long, r As Long
    s = Space(512)
    n = 512
    r = GetUserNameExA(2, s, n)
    If r <> 0 And n > 0 Then   ' NameSamCompatible
        s = Left(s, n)
        Dim p As Long
        p = InStr(s, "\")
        If p > 0 Then WshUserDomain = Left(s, p - 1)
    End If
    If Len(WshUserDomain) = 0 Then WshUserDomain = EnvReadValue(0, "USERDOMAIN")
End Function

