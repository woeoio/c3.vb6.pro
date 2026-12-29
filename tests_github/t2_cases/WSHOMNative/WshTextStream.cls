VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WshTextStream"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=====================================================================
' WSHOMNative - WshTextStream 对象（原生实现，PublicNotCreatable）
' 对齐 Scripting.TextStream 的成员面（WSH 的 StdIn/StdOut/StdErr 与
' WshScriptExec.StdIn/StdOut/StdErr 均返回 TextStream）。
' 支持两类后端：控制台标准句柄 / 子进程管道。
'=====================================================================
Option Explicit

Private Const MODE_CLOSED As Long = 0
Private Const MODE_WRITE As Long = 1
Private Const MODE_READ As Long = 2

Private mMode As Long
Private mHandle As Long
Private mOwnHandle As Boolean    ' 管道句柄由本对象负责关闭
Private mHProc As Long           ' 关联子进程（EOF 判定用），0=控制台
Private mEof As Boolean
Private mBuf As String           ' 已读未消费的 ANSI 字节（每字符 1 字节）
Private mLine As Long
Private mCol As Long

Private Sub Class_Initialize()
    mMode = MODE_CLOSED
    mLine = 1
    mCol = 1
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    If mOwnHandle And mHandle <> 0 Then CloseHandle mHandle
End Sub

'------------------- 附加（Friend，仅限本工程内部） -------------------
Friend Sub AttachConsole(ByVal hStd As Long, ByVal forWrite As Boolean)
    mHandle = hStd
    mOwnHandle = False
    mHProc = 0
    If forWrite Then
        mMode = MODE_WRITE
    Else
        mMode = MODE_READ
    End If
End Sub

Friend Sub AttachPipe(ByVal hPipe As Long, ByVal forWrite As Boolean, ByVal hProc As Long)
    mHandle = hPipe
    mOwnHandle = True
    mHProc = hProc
    If forWrite Then
        mMode = MODE_WRITE
    Else
        mMode = MODE_READ
    End If
End Sub

Private Sub CheckOpen(ByVal needMode As Long, ByVal src As String)
    If mMode = MODE_CLOSED Then
        Err.Raise wshErr_Invalid, src, "流已关闭"
    ElseIf mMode <> needMode Then
        Err.Raise wshErr_Invalid, src, "流模式不匹配（该操作需要" & IIf(needMode = MODE_READ, "读取", "写入") & "模式）"
    End If
End Sub

'------------------- 读取 -------------------
Private Function FillBuf() As Boolean
    ' 返回 True=读到新数据；False=EOF
    If mEof Then Exit Function
    If mHProc <> 0 Then
        ' 管道：先看有没有数据；没有且进程已结束 → EOF
        Dim avail As Long
        PeekNamedPipe mHandle, 0&, 0&, 0&, avail, 0&
        If avail = 0 Then
            Dim code As Long
            GetExitCodeProcess mHProc, code
            If code <> STILL_ACTIVE Then
                mEof = True
                Exit Function
            End If
            ' 进程仍在运行 → 阻塞读（对齐 WSH 语义）
        End If
    End If
    Dim b() As Byte, n As Long, got As Long
    Dim chunk As Long
    chunk = 256
    ReDim b(0 To chunk - 1)
    got = 0
    Do While got < chunk
        If ReadFile(mHandle, b(got), 1, n, 0&) = 0 Or n = 0 Then Exit Do
        got = got + 1
    Loop
    If got = 0 Then
        mEof = True
        FillBuf = False
    Else
        Dim s() As Byte, i As Long
        ReDim s(0 To got - 1)
        For i = 0 To got - 1
            s(i) = b(i)
        Next
        mBuf = mBuf & StrConv(s, vbUnicode)
        FillBuf = True
    End If
End Function

Public Function Read(ByVal Characters As Long) As String
    CheckOpen MODE_READ, "WshTextStream.Read"
    Dim s As String, n As Long
    Do While n < Characters
        If Len(mBuf) = 0 Then
            If Not FillBuf() Then Exit Do
        End If
        Dim take As Long
        take = Characters - n
        If take > Len(mBuf) Then take = Len(mBuf)
        s = s & Left(mBuf, take)
        mBuf = Mid(mBuf, take + 1)
        n = n + take
    Loop
    UpdatePosRead Len(s)
    Read = s
End Function

Public Function ReadLine() As String
    CheckOpen MODE_READ, "WshTextStream.ReadLine"
    Dim s As String, c As String
    Do
        Do While Len(mBuf) > 0
            c = Left(mBuf, 1)
            mBuf = Mid(mBuf, 2)
            If c = vbLf Then
                UpdatePosRead Len(s) + 1
                ReadLine = s
                Exit Function
            End If
            If c <> vbCr Then s = s & c
        Loop
        If Not FillBuf() Then Exit Do
    Loop
    UpdatePosRead Len(s)
    ReadLine = s    ' EOF 时返回剩余内容
End Function

Public Function ReadAll() As String
    CheckOpen MODE_READ, "WshTextStream.ReadAll"
    Dim s As String
    Do
        If Len(mBuf) = 0 Then
            If Not FillBuf() Then Exit Do
        End If
        s = s & mBuf
        mBuf = ""
    Loop
    UpdatePosRead Len(s)
    ReadAll = s
End Function

Public Sub Skip(ByVal Characters As Long)
    Read Characters
End Sub

Public Sub SkipLine()
    ReadLine
End Sub

Public Property Get AtEndOfStream() As Boolean
    CheckOpen MODE_READ, "WshTextStream.AtEndOfStream"
    If mEof Then
        AtEndOfStream = True
    ElseIf Len(mBuf) > 0 Then
        AtEndOfStream = False
    ElseIf mHProc <> 0 Then
        Dim avail As Long, code As Long
        PeekNamedPipe mHandle, 0&, 0&, 0&, avail, 0&
        If avail > 0 Then
            AtEndOfStream = False
        Else
            GetExitCodeProcess mHProc, code
            If code <> STILL_ACTIVE Then
                mEof = True
                AtEndOfStream = True
            End If
        End If
    Else
        AtEndOfStream = mEof
    End If
End Property

Public Property Get AtEndOfLine() As Boolean
    CheckOpen MODE_READ, "WshTextStream.AtEndOfLine"
    If mEof Or Len(mBuf) = 0 Then
        AtEndOfLine = mEof
    Else
        AtEndOfLine = (Left(mBuf, 1) = vbLf)
    End If
End Property

'------------------- 写入 -------------------
Public Sub WriteText(ByVal s As String)   ' VB6 reserved word: Write -> WriteText
    CheckOpen MODE_WRITE, "WshTextStream.Write"
    WriteBytes s
End Sub

Public Sub WriteLine(ByVal s As String)
    CheckOpen MODE_WRITE, "WshTextStream.WriteLine"
    WriteBytes s & vbCrLf
End Sub

Public Sub WriteBlankLines(ByVal Lines As Long)
    CheckOpen MODE_WRITE, "WshTextStream.WriteBlankLines"
    Dim i As Long
    For i = 1 To Lines
        WriteBytes vbCrLf
    Next
End Sub

Private Sub WriteBytes(ByVal s As String)
    If Len(s) = 0 Then Exit Sub
    Dim b() As Byte, w As Long
    b = StrConv(s, vbFromUnicode)
    If WriteFile(mHandle, b(0), UBound(b) + 1, w, 0&) = 0 Then
        Err.Raise (&H80070000 Or Err.LastDllError), "WshTextStream", "写入失败"
    End If
    Dim nl As Long, i As Long
    nl = Len(s) - Len(Replace(s, vbCrLf, ""))
    mLine = mLine + nl
    Dim lastLf As Long
    lastLf = InStrRev(s, vbLf)
    If lastLf > 0 Then
        mCol = Len(s) - lastLf + 1
    Else
        mCol = mCol + Len(s)
    End If
End Sub

'------------------- 其他 -------------------
Public Sub CloseStream()   ' VB6 reserved word: Close -> CloseStream
    If mOwnHandle And mHandle <> 0 Then
        CloseHandle mHandle
    End If
    mHandle = 0
    mMode = MODE_CLOSED
End Sub

Public Property Get LineNum() As Long   ' VB6 reserved word: Line -> LineNum
    LineNum = mLine
End Property

Public Property Get Column() As Long
    Column = mCol
End Property

Private Sub UpdatePosRead(ByVal nChars As Long)
    ' 简化处理：跨行的位置统计基于本次读取量
    mCol = mCol + nChars
End Sub
