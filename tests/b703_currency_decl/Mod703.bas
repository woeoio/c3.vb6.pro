Attribute VB_Name = "Mod703"
Option Explicit

' b703: **Declare 边界上的 Currency** —— VB6 交出去的是原始 64 位定标整数
' (value*10000), 而 C3 内部把 Currency 承载为 double 的**值** (Fix 126)。
' 改前声明侧用 double/double*, 被调方写回的是 IEEE 位型:
'   · GetFileSizeEx 把 LARGE_INTEGER 写进 double 的 8 字节 => 值变成 2.47e-323,
'     pdFSO.FileLenW_Large 的 `tmpVal * 10000` 恒 0 => PhotoDemon 把每个文件都判成
'     零长度, 主题文件永远加载不出来 (冒烟 47985255470)。
' 本夹具钉住四条:
'   1) ByRef Currency 出参换算 (QueryPerformanceFrequency/Counter)
'   2) ByRef Currency 真实文件长度 (GetFileSizeEx)
'   3) ByVal Currency 传原始整数 (StrFormatByteSizeW)
'   4) 语句末回写落在调用方那一格 (上面的 fs 在下一句仍读得到)

Private Declare PtrSafe Function CreateFileW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare PtrSafe Function GetFileSizeEx Lib "kernel32" (ByVal hFile As LongPtr, ByRef lpFileSize As Currency) As Long
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
Private Declare PtrSafe Function StrFormatByteSizeW Lib "shlwapi" (ByVal srcSize As Currency, ByVal ptrDstString As LongPtr, ByVal sizeDstStringInChars As Long) As Long

Public Sub Main()

    ' --- 1) ByRef Currency: 高精度计数器频率 ---
    Dim freq As Currency
    QueryPerformanceFrequency freq
    If CDbl(freq) * 10000# > 100000# Then
        Debug.Print "B703-FREQ=Y"
    Else
        Debug.Print "B703-FREQ=N " & CStr(CDbl(freq) * 10000#)
    End If

    ' --- 2) ByRef Currency: 计数器读数应为大整数 (改前是 denormal) ---
    Dim t1 As Currency
    QueryPerformanceCounter t1
    If CDbl(t1) * 10000# > 1# Then
        Debug.Print "B703-QPC=Y"
    Else
        Debug.Print "B703-QPC=N " & CStr(CDbl(t1) * 10000#)
    End If

    ' --- 3) ByRef Currency: 真实文件长度 (写回值在下一句仍可读) ---
    Dim srcPath As String
    srcPath = Environ("TEMP") & "\b703_currency_probe.txt"
    Open srcPath For Output As #1
    Print #1, String$(1000, "x")
    Close #1

    Dim hFile As LongPtr
    hFile = CreateFileW(StrPtr(srcPath), &H80000000, &H3, 0, 3, 0, 0)
    If hFile <> 0 And hFile <> -1 Then
        Dim fs As Currency
        fs = 0@
        If GetFileSizeEx(hFile, fs) <> 0 Then
            Dim bytes As Double
            bytes = CDbl(fs) * 10000#
            If bytes > 1000# And bytes < 2000# Then
                Debug.Print "B703-FSIZE=Y"
            Else
                Debug.Print "B703-FSIZE=N " & CStr(bytes)
            End If
        Else
            Debug.Print "B703-FSIZE=ERR"
        End If
        CloseHandle hFile
    Else
        Debug.Print "B703-FSIZE=NOHANDLE"
    End If

    ' --- 4) ByVal Currency: 交原始整数 1234 => "1.21 KB" 一类 ---
    Dim buf As String
    buf = String$(64, 0)
    Dim sz As Currency
    sz = 1234@ / 10000@
    If StrFormatByteSizeW(sz, StrPtr(buf), 64) <> 0 Then
        Dim outS As String
        If InStr(buf, Chr$(0)) > 0 Then
            outS = Left$(buf, InStr(buf, Chr$(0)) - 1)
        Else
            outS = buf
        End If
        If Len(outS) > 0 And outS <> "0 bytes" Then
            Debug.Print "B703-BYVAL=Y"
        Else
            Debug.Print "B703-BYVAL=N [" & outS & "]"
        End If
    Else
        Debug.Print "B703-BYVAL=ERR"
    End If

    Debug.Print "B703-DONE"

End Sub
