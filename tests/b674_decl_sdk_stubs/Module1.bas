Attribute VB_Name = "Module1"
Option Explicit

' 链接期收口 B2（PD §56.65）：针对 SDK DLL 的 Declare 靠 RTL 的转发桩 vb6_di_<名> 链接。
' PD x86 全量构建暴露 265 枚缺桩（LNK2019）。本夹具给生成器这次补的每一样东西各钉一枚，
' 能安全调用的都真调真验：
'   · 新头文件   tlhelp32.h / icm.h / psapi.h / setupapi.h / wininet.h / usp10.h
'   · 新 .lib    mscms / psapi / setupapi / wininet / usp10 / normaliz / ntdll / shfolder
'   · 按名解析   SDK 在 RTL 的编译旗标下没有可用声明：WIC 代理、被 _WIN32_IE 挡掉的 shell API
' 修前：LNK2019 vb6_di_CreateToolhelp32Snapshot 等。
' 句柄与指针一律用 LongPtr 接：x64 上它们是 64 位，用 VB6 的 Long 接会被截断。
' 末尾 Never() 里是只钉链接、从不执行的调用（go 恒为 0）。

' --- win32 族：tlhelp32.h（通用预包含够不着 CreateToolhelp32Snapshot / Process32First）---
Private Type PROCESSENTRY32W
    dwSize As Long
    cntUsage As Long
    th32ProcessID As Long
    th32DefaultHeapID As LongPtr
    th32ModuleID As LongPtr
    cntThreads As Long
    th32ParentProcessID As Long
    pcPriClassBase As Long
    dwFlags As Long
    szExeFile(0 To 519) As Byte   ' WCHAR[260]
End Type
Private Declare Function CreateToolhelp32Snapshot Lib "kernel32" (ByVal dwFlags As Long, ByVal th32ProcessID As Long) As LongPtr
Private Declare Function Process32FirstW Lib "kernel32" (ByVal hSnapshot As LongPtr, ByRef lppe As PROCESSENTRY32W) As Long
Private Declare Function Process32NextW Lib "kernel32" (ByVal hSnapshot As LongPtr, ByRef lppe As PROCESSENTRY32W) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare Function GetTempPathW Lib "kernel32" (ByVal nBufferLength As Long, ByVal lpBuffer As LongPtr) As Long

' --- unknown 族：各自的头文件与 .lib ---
Private Type PROCESS_MEMORY_COUNTERS
    cb As Long
    PageFaultCount As Long
    PeakWorkingSetSize As LongPtr
    WorkingSetSize As LongPtr
    QuotaPeakPagedPoolUsage As LongPtr
    QuotaPagedPoolUsage As LongPtr
    QuotaPeakNonPagedPoolUsage As LongPtr
    QuotaNonPagedPoolUsage As LongPtr
    PagefileUsage As LongPtr
    PeakPagefileUsage As LongPtr
End Type
Private Declare Function GetColorDirectoryW Lib "mscms" (ByVal pMachineName As LongPtr, ByVal pBuffer As LongPtr, ByRef pdwSize As Long) As Long
Private Declare Function GetProcessMemoryInfo Lib "psapi" (ByVal hProcess As LongPtr, ByRef pmc As PROCESS_MEMORY_COUNTERS, ByVal cb As Long) As Long
Private Declare Function SetupDiGetClassDevsW Lib "setupapi" (ByVal ClassGuid As LongPtr, ByVal Enumerator As LongPtr, ByVal hwndParent As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare Function SetupDiDestroyDeviceInfoList Lib "setupapi" (ByVal hDevInfo As LongPtr) As Long
Private Declare Function InternetOpenW Lib "wininet" (ByVal lpszAgent As LongPtr, ByVal dwAccessType As Long, ByVal lpszProxyName As LongPtr, ByVal lpszProxyBypass As LongPtr, ByVal dwFlags As Long) As LongPtr
Private Declare Function InternetCloseHandle Lib "wininet" (ByVal hInternet As LongPtr) As Long
Private Declare Function ScriptFreeCache Lib "usp10" (ByRef psc As LongPtr) As Long
Private Declare Function NormalizeString Lib "Normaliz" (ByVal NormForm As Long, ByVal lpSrcString As LongPtr, ByVal cwSrcLength As Long, ByVal lpDstString As LongPtr, ByVal cwDstLength As Long) As Long
Private Declare Function RtlCompareMemory Lib "ntdll" (ByVal Source1 As LongPtr, ByVal Source2 As LongPtr, ByVal Length As Long) As Long
Private Declare Function SHGetFolderPathW Lib "shfolder" (ByVal hwndOwner As LongPtr, ByVal nFolder As Long, ByVal hToken As LongPtr, ByVal dwFlags As Long, ByVal lpszPath As LongPtr) As Long
' WIC 代理：SDK 头里根本没有声明（wincodec.h 只有 C++ vtable 宏）—— RTL 按名解析
Private Declare Function IWICBitmapSource_GetSize_Proxy Lib "windowscodecs" (ByVal This As LongPtr, ByRef puiWidth As Long, ByRef puiHeight As Long) As Long

' --- shell 族：按名解析（shobjidl_core.h 把它们挡在 _WIN32_IE >= 0x0700 之后）---
Private Type GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type
Private Declare Function SHCreateItemFromParsingName Lib "shell32" (ByVal pszPath As LongPtr, ByVal pbc As LongPtr, ByRef riid As GUID, ByRef ppv As LongPtr) As Long
Private Declare Function SHCreateItemFromIDList Lib "shell32" (ByVal pIDL As LongPtr, ByRef riid As GUID, ByRef ppv As LongPtr) As Long

' --- user32 族：ByVal Boolean 在 C3 原型里是 int16_t，真 API 的 BOOL 是 32 位 ---
Private Type MENUITEMINFO
    cbSize As Long
    fMask As Long
    fType As Long
    fState As Long
    wID As Long
    hSubMenu As LongPtr
    hbmpChecked As LongPtr
    hbmpUnchecked As LongPtr
    dwItemData As LongPtr
    dwTypeData As LongPtr
    cch As Long
    hbmpItem As LongPtr
End Type
Private Declare Function CreatePopupMenu Lib "user32" () As LongPtr
Private Declare Function AppendMenuW Lib "user32" (ByVal hMenu As LongPtr, ByVal uFlags As Long, ByVal uIDNewItem As LongPtr, ByVal lpNewItem As LongPtr) As Long
Private Declare Function GetMenuItemInfoW Lib "user32" (ByVal hMenu As LongPtr, ByVal un As Long, ByVal fByPosition As Boolean, ByRef mii As MENUITEMINFO) As Long
Private Declare Function GetSubMenu Lib "user32" (ByVal hMenu As LongPtr, ByVal nPos As Long) As Long
Private Declare Function DestroyMenu Lib "user32" (ByVal hMenu As LongPtr) As Long

' --- com / net / winmm / dwmapi / gdiplus：各族都有新桩 ---
Private Declare Function CoCreateGuid Lib "ole32" (ByRef pguid As GUID) As Long
Private Declare Function SysAllocStringByteLen Lib "oleaut32" (ByVal lpstr As LongPtr, ByVal len As Long) As LongPtr
Private Declare Sub SysFreeString Lib "oleaut32" (ByVal s As LongPtr)
Private Declare Function OpenProcessToken Lib "advapi32" (ByVal ProcessHandle As LongPtr, ByVal DesiredAccess As Long, ByRef TokenHandle As LongPtr) As Long
Private Declare Function ntohl Lib "Ws2_32" (ByVal srcLong As Long) As Long
Private Declare Function mciSendStringW Lib "winmm" (ByVal lpstrCommand As LongPtr, ByVal lpstrReturnString As LongPtr, ByVal uReturnLength As Long, ByVal hwndCallback As LongPtr) As Long
Private Declare Function DwmIsCompositionEnabled Lib "dwmapi" (ByRef pfEnabled As Long) As Long
Private Declare Function GdipCreateFromHWND Lib "gdiplus" (ByVal hWnd As LongPtr, ByRef Graphics As LongPtr) As Long
Private Declare Function GdipGetFontCollectionFamilyCount Lib "gdiplus" (ByVal hFontCollection As LongPtr, ByRef numFound As Long) As Long
Private Declare Function GdipGetImageEncodersSize Lib "gdiplus" (ByRef numEncoders As Long, ByRef size As Long) As Long
Private Declare Function GdipSetPathGradientWrapMode Lib "gdiplus" (ByVal brush As LongPtr, ByVal wrapMode As Long) As Long
Private Declare Function GdipAddPathLine2 Lib "gdiplus" (ByVal path As LongPtr, ByVal points As LongPtr, ByVal count As Long) As Long

Public Sub Main()
    Dim r As Long, n As Long, a As Long, b As Long
    Dim h As LongPtr, p As LongPtr
    Dim buf As String, s As String
    Dim byPos As Boolean
    Dim pe As PROCESSENTRY32W
    Dim pmc As PROCESS_MEMORY_COUNTERS
    Dim mii As MENUITEMINFO
    Dim g As GUID

    ' tlhelp32.h
    h = CreateToolhelp32Snapshot(2, 0)          ' TH32CS_SNAPPROCESS
    pe.dwSize = LenB(pe)
    r = Process32FirstW(h, pe)
    Debug.Print "SNAP:" & (h <> -1 And r <> 0)
    CloseHandle h

    buf = String(260, 0)
    n = GetTempPathW(260, StrPtr(buf))
    Debug.Print "TEMP:" & (n > 0 And n < 260)

    ' icm.h + mscms.lib
    buf = String(260, 0)
    n = LenB(buf)
    r = GetColorDirectoryW(0, StrPtr(buf), n)
    Debug.Print "ICM:" & (r <> 0)

    ' psapi.h + psapi.lib
    pmc.cb = LenB(pmc)
    r = GetProcessMemoryInfo(GetCurrentProcess(), pmc, LenB(pmc))
    Debug.Print "PSAPI:" & (r <> 0 And pmc.WorkingSetSize > 0)

    ' setupapi.h + setupapi.lib
    h = SetupDiGetClassDevsW(0, 0, 0, &H14)     ' DIGCF_PRESENT | DIGCF_ALLCLASSES
    r = SetupDiDestroyDeviceInfoList(h)
    Debug.Print "SETUPDI:" & (h <> -1 And r <> 0)

    ' wininet.h + wininet.lib（不开任何网络连接）
    buf = "b674"
    h = InternetOpenW(StrPtr(buf), 0, 0, 0, 0)
    r = InternetCloseHandle(h)
    Debug.Print "WININET:" & (h <> 0 And r <> 0)

    ' usp10.h + usp10.lib
    a = 0
    r = ScriptFreeCache(p)
    Debug.Print "USP10=" & r

    ' normaliz.lib / ntdll.lib / shfolder.lib
    s = "abc"
    buf = String(16, 0)
    r = NormalizeString(1, StrPtr(s), 3, StrPtr(buf), 16)     ' NormalizationC
    Debug.Print "NORMALIZ=" & r
    a = &H11223344
    b = &H11223344
    n = RtlCompareMemory(VarPtr(a), VarPtr(b), 4)
    Debug.Print "RTL=" & n
    buf = String(260, 0)
    r = SHGetFolderPathW(0, &H26, 0, 0, StrPtr(buf))          ' CSIDL_PROGRAM_FILES
    Debug.Print "SHFOLDER:" & (r = 0 And Asc(buf) <> 0)

    ' 按名解析：加载器找不到入口点时桩返回 2；真 API 对非法路径返回的是失败的 HRESULT（负数）
    s = "zz:\no\such\item"
    r = SHCreateItemFromParsingName(StrPtr(s), 0, g, p)
    Debug.Print "SHBYNAME:" & (r < 0)

    ' user32：同一个 Boolean 参数分别走 False / 变量 / True，x86 上高 16 位不干净时
    ' 「按命令 ID 查」会被当成「按位置查」而失败。每次调用前要把 cch 设回缓冲区大小
    ' （API 会把它改写成实际拷入的字符数）。
    ' AppendMenuW 写成函数上下文：x64 上「把 Declare 当语句调用」的实参临时量会按表达式
    ' 宽度定宽，StrPtr() 的指针在那里被截成 32 位（另一个缺口，另开一刀）。
    h = CreatePopupMenu()
    s = "A"
    r = AppendMenuW(h, 0, 101, StrPtr(s))
    s = "B"
    r = AppendMenuW(h, 0, 102, StrPtr(s))
    mii.cbSize = LenB(mii)
    mii.fMask = &H40                  ' MIIM_STRING
    buf = String(32, 0)
    mii.dwTypeData = StrPtr(buf)
    mii.cch = 32
    r = GetMenuItemInfoW(h, 101, False, mii)
    Debug.Print "MENUBYCMD:" & Left$(buf, InStr(buf, Chr$(0)) - 1)
    mii.dwTypeData = StrPtr(buf)
    mii.cch = 32
    byPos = False
    r = GetMenuItemInfoW(h, 102, byPos, mii)
    Debug.Print "MENUBYVAR:" & Left$(buf, InStr(buf, Chr$(0)) - 1)
    mii.dwTypeData = StrPtr(buf)
    mii.cch = 32
    r = GetMenuItemInfoW(h, 1, True, mii)
    Debug.Print "MENUBYPOS:" & Left$(buf, InStr(buf, Chr$(0)) - 1)
    DestroyMenu h

    ' com 族
    r = CoCreateGuid(g)
    Debug.Print "OLE:" & (r = 0 And (g.Data1 <> 0 Or g.Data4(0) <> 0))
    h = SysAllocStringByteLen(0, 5)
    SysFreeString h
    Debug.Print "OLEAUT:" & (h <> 0)
    r = OpenProcessToken(GetCurrentProcess(), 8, p)           ' TOKEN_QUERY
    n = CloseHandle(p)
    Debug.Print "ADVAPI:" & (r <> 0 And n <> 0)

    ' net 族
    r = ntohl(&H1020304)
    Debug.Print "NTOHL=" & r

    ' 只钉链接的那一批
    Never 0
    Debug.Print "B674-DONE"
End Sub

' 只钉链接、从不执行的调用（go 恒为 0）：这些 API 要么需要真实对象，要么有副作用。
Private Sub Never(ByVal go As Long)
    Dim a As Long, b As Long, p As LongPtr
    Dim g As GUID
    Dim pe As PROCESSENTRY32W
    If go = 0 Then Exit Sub
    a = IWICBitmapSource_GetSize_Proxy(0, a, b)
    a = SHCreateItemFromIDList(0, g, p)
    a = Process32NextW(0, pe)
    a = GetSubMenu(0, 0)
    a = mciSendStringW(0, 0, 0, 0)
    a = DwmIsCompositionEnabled(a)
    ' gdiplus 五个子文件各一枚
    a = GdipCreateFromHWND(0, p)
    a = GdipGetFontCollectionFamilyCount(0, a)
    a = GdipGetImageEncodersSize(a, b)
    a = GdipSetPathGradientWrapMode(0, 1)
    a = GdipAddPathLine2(0, 0, 0)
End Sub
