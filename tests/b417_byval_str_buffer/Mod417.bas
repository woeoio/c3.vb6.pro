Attribute VB_Name = "Mod417"
Option Explicit

' 账 #305 第四百十三刀 (blade-417): ByVal String 作可写缓冲的回写语义。
' VB6 里 Declare 的 `ByVal <varString> As String` 实参, 缓冲区被预先
' String$(n, 0) 撑成 n 个 NUL, API 就地写入标签字节后 VB6 **不收缩字符串**,
' 尾部 NUL 仍是内容的一部分 —— 于是 `InStr(sBuf, Chr$(0))` 能定位终止符,
' `Left$(sBuf, InStr(...) - 1)` 截出真值 (McListBox GetVolumeLabel 正是这一形)。
' 旧 C3 把回写做成"按 NUL 截断"(vb6_BSTR_FromANSIBuf cap=0), 尾部 NUL 丢失,
' InStr 得 0 => Left$(-1) => err=5 => ReDrawList 跳过 DrawText => 列表空白。
Private Declare Function GetVolumeInformation Lib "kernel32" Alias "GetVolumeInformationA" ( _
    ByVal lpRootPathName As String, _
    ByVal lpVolumeNameBuffer As String, _
    ByVal nVolumeNameSize As Long, _
    lpVolumeSerialNumber As Long, _
    lpMaximumComponentLength As Long, _
    lpFileSystemFlags As Long, _
    ByVal lpFileSystemNameBuffer As String, _
    ByVal nFileSystemNameSize As Long) As Long

Sub Main()
    Dim sBuf As String
    Dim sFs As String
    Dim r As Long
    Dim ser As Long
    Dim mc As Long
    Dim fl As Long
    Dim ni As Long

    sBuf = String$(256, 0)
    sFs = String$(256, 0)
    r = GetVolumeInformation("C:\", sBuf, 255, ser, mc, fl, sFs, 255)

    ' 修复后判据: 缓冲区保留原长 (256) 且尾部含 NUL => InStr >= 1。
    ' 修复前: 回写按 NUL 截断 => sBuf 无尾部 NUL => InStr = 0。
    ni = InStr(sBuf, Chr$(0))
    Debug.Print "B417-RET=" & Abs(r <> 0) & " LEN=" & Len(sBuf) & " NULPOS=" & ni

    If ni >= 1 And Len(sBuf) >= 256 Then
        Debug.Print "B417-OK=1"
    Else
        Debug.Print "B417-OK=0"
    End If
    Debug.Print "B417-DONE"
End Sub
