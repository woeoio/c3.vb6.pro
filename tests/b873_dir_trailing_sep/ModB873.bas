Attribute VB_Name = "ModB873"
Option Explicit

' b873: CompositionNodes windowWorkspace.menuFile_Click 用 Dir(App.Path & "/") 枚举
' 当前目录的 .node 文件, 尾部是正斜杠且没有通配符。旧 vb6_Dir 把原样字符串交给
' FindFirstFileW -> INVALID_HANDLE_VALUE, 菜单文件列表恒空。本夹具钉死:
' 末尾 '/' 与 '\' 都按目录枚举补 "*" 归一化, 默认属性仍不返回子目录, vbDirectory 返回。
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long

Private Sub CountDir(ByVal pattern As String, ByVal attrs As Long, ByRef nNode As Long, ByRef nSub As Long, ByRef nTxt As Long)
    Dim a As String
    nNode = 0
    nSub = 0
    nTxt = 0
    a = Dir(pattern, attrs)
    Do While a <> ""
        If LCase$(a) = "alpha.node" Or LCase$(a) = "beta.node" Then nNode = nNode + 1
        If LCase$(a) = "sub" Then nSub = nSub + 1
        If LCase$(a) = "gamma.txt" Then nTxt = nTxt + 1
        a = Dir
    Loop
End Sub

Public Sub Main()
    Dim d As String
    Dim nNode As Long, nSub As Long, nTxt As Long

    d = App.Path & "\b873_probe_" & CStr(GetCurrentProcessId())
    MkDir d
    Open d & "\alpha.node" For Output As #1
    Print #1, "a"
    Close #1
    Open d & "\beta.node" For Output As #2
    Print #2, "b"
    Close #2
    Open d & "\gamma.txt" For Output As #3
    Print #3, "g"
    Close #3
    MkDir d & "\sub"

    CountDir d & "/", vbNormal, nNode, nSub, nTxt
    Debug.Print "B873-FWD node=" & nNode & " sub=" & nSub & " txt=" & nTxt

    CountDir d & "\", vbNormal, nNode, nSub, nTxt
    Debug.Print "B873-BACK node=" & nNode & " sub=" & nSub & " txt=" & nTxt

    CountDir d & "/", vbDirectory, nNode, nSub, nTxt
    Debug.Print "B873-DIR node=" & nNode & " sub=" & nSub & " txt=" & nTxt

    Kill d & "\alpha.node"
    Kill d & "\beta.node"
    Kill d & "\gamma.txt"
    RmDir d & "\sub"
    RmDir d
    Debug.Print "B873-DONE"
End Sub