Attribute VB_Name = "ModB859"
Option Explicit

' b859: Dir(pathname, attributes) 必须按 VB6 口径过滤属性。
' KafraDesk frmPopup.ShowItems 先用 Dir(..., vbDirectory) 收目录, 再用 Dir(..., vbNormal)
' 收文件; vbNormal 以前把子目录也交出来, 于是存储列表里同一目录出现两次
' (\Testdir 与 Testdir)。本夹具创建一间临时目录 (盒子目录 + 一个文件), 两趟分别点名:
'   vbDirectory -> 目录 1 个 + 文件 1 个;
'   vbNormal    -> 目录 0 个 + 文件 1 个。
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long

Public Sub Main()
    Dim d As String
    Dim a As String
    Dim nDir As Long, nFile As Long

    d = App.Path & "\b859_probe_" & CStr(GetCurrentProcessId())
    MkDir d
    Open d & "\alpha.txt" For Output As #1
    Print #1, "x"
    Close #1
    MkDir d & "\sub"

    a = Dir(d & "\*.*", vbDirectory)
    Do While a <> ""
        If LCase$(a) = "sub" Then nDir = nDir + 1
        If LCase$(a) = "alpha.txt" Then nFile = nFile + 1
        a = Dir
    Loop
    Debug.Print "B859-DIRATTR dir=" & nDir & " file=" & nFile

    nDir = 0
    nFile = 0
    a = Dir(d & "\*.*", vbNormal)
    Do While a <> ""
        If LCase$(a) = "sub" Then nDir = nDir + 1
        If LCase$(a) = "alpha.txt" Then nFile = nFile + 1
        a = Dir
    Loop
    Debug.Print "B859-NORMAL dir=" & nDir & " file=" & nFile

    Kill d & "\alpha.txt"
    RmDir d & "\sub"
    RmDir d
    Debug.Print "B859-DONE"
End Sub