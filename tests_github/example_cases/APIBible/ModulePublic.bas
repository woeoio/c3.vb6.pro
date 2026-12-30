Attribute VB_Name = "ModulePublic"
'****************************************************************************
'人人为我，我为人人
'枕善居收藏整理
'发布日期：2007/07/04
'描    述： 超强中文API函数浏览器 Ver 3.5.2
'网    站：http://www.Mndsoft.com/  (VB6源码博客)
'网    站：http://www.VbDnet.com/   (VB.NET源码博客,主要基于.NET2005)
'e-mail  ：Mndsoft@163.com
'e-mail  ：Mndsoft@126.com
'OICQ    ：88382850
'          如果您有新的好的代码别忘记给枕善居哦!
'****************************************************************************
Option Explicit
Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
Private Const SW_SHOWNORMAL = 1

'查询处理类
Public SearchAPI As clsSearchAPI

'当前声明文本
Public strCurrentlyDeclareText As String

'应用程序路径
Public strApplicationPath  As String

'配置值
Public strOptionValue As String

'输入窗体单击的是那个按钮
Public bcInputButton As ButtonClick

'输入框单击那个按钮
Public Enum ButtonClick
    ClickVbNet
    ClickCSharp
    ClickCancel
    ClickOK
End Enum

'收藏夹列表框选择项序号
Public intMyListBoxListIndex As Integer

'重命名，保存新名字
Public strReNameSaveNewName As String

'保存输入的类名
Public strClassName As String

'转换错误
Public Sub ConvertError(CurrentlyDispose As Integer, ErrDescription As String, ErrNumber As Long)
    
    Dim strInfo As String
    '错误号对应的错误信息
    Select Case CurrentlyDispose
        Case 1
            strInfo = "处理常量"
        Case 2
            strInfo = "处理类型"
        Case 3
            strInfo = "处理函数"
        Case 4
            strInfo = "处理字符串"
        Case 5
            strInfo = "得到常数中常数"
        Case 6
            strInfo = "得到类型常数"
        Case 7
            strInfo = "处理类型中的常数"
        Case 8
            strInfo = "得到常数中的常数"
        Case 9
            strInfo = "清除首尾括号"
        Case 10
            strInfo = "返回类型的类型"
        Case 11
            strInfo = "反回函数相关的类型"
        Case 12
            strInfo = "通过类型名得到类型体"
        Case 13
            strInfo = "C#代码整理"
        Case 14
            strInfo = "VB或VB.net代码整理成 DllImport声明方式"
        Case 15
            strInfo = "VB或VB.net代码整理"
        Case 16
            strInfo = "VB类型 ---> VB类型"
        Case 17
            strInfo = "VB类型 ---> VB.net类型"
        Case 18
            strInfo = "VB类型 ---> C#类型"
        Case 19
            strInfo = "VB类型 ---> 易语言类型"
        Case 20
            strInfo = "返回函数参数列表"
        Case 21
            strInfo = "分解到函数"
        Case 22
            strInfo = "vb函数 ---> vb.net函数"
        Case 23
            strInfo = "vb函数 ---> vb.net函数DllImport方式"
        Case 24
            strInfo = "VB函数 ---> C#函数"
        Case 25
            strInfo = "vb函数转换为易语言函数"
        Case 26
            strInfo = "vb常数到vb.net常数"
        Case 27
            strInfo = "VB常数 ---> C#常数"
        Case 28
            strInfo = "VB常数 ---> 易语言常数"
        Case 29
            strInfo = "VB常数 ---> VB常数"
        Case 30
            strInfo = "在API函数中返回API函数名"
        Case 31
            strInfo = "在类型声明中返回类型名"
        Case 32
            strInfo = "在常数声明中返回常数名"
        Case 33
            strInfo = "处理Any类型"
        Case 34
            strInfo = "改变关键字VB ---->  VB.net"
        Case 35
            strInfo = "改变关键字VB ---->  C#"
        Case 36
            strInfo = "改变关键字VB ---->  E"
           
      End Select

    
    Dim InterfaceDeputize As New clsInterfaceDeputize
    
    ErrorInformation ("函数/类型/常数: " _
        & vbCrLf _
        & vbCrLf _
        & strCurrentlyDeclareText) _
        & vbCrLf _
        & vbCrLf _
        & "操作系统版本: " _
        & InterfaceDeputize.GetVersion _
        & vbCrLf _
        & vbCrLf _
        & "出错时正在进行的工作: " _
        & strInfo _
        & vbCrLf _
        & vbCrLf _
        & "具体错误描述:" _
        & ErrDescription _
        & vbCrLf _
        & vbCrLf _
        & "错误代码:" _
        & ErrNumber
        
    Set InterfaceDeputize = Nothing
    
End Sub

'错误信息
Public Sub ErrorInformation(InformationText As String)
    
    If MsgBox("执行过程出现错误, 是否将以下出错信息以电子邮件形式发送给作者?" _
        & vbCrLf _
        & vbCrLf _
        & InformationText, VbMsgBoxStyle.vbCritical + vbYesNo, "报告") = vbYes Then
        
        Call ShellExecute(0, "Open", "mailto:qianbodong@163.com.cn&subject=错误报告&body=" _
            & InformationText, vbNullString, vbNullString, SW_SHOWNORMAL)
            
    End If
    
End Sub
'读配置
Public Function ReadOption(Index As Integer) As Integer
    ReadOption = CInt(Mid$(strOptionValue, Index, 1))
End Function
'写配置
Public Sub WriteOption(Index As Integer, Value As Integer)

'优化前的代码
'    If Index = 1 Then
'        strOptionValue = CStr(Value) & Mid$(strOptionValue, Index + 1)
'    Else
'        strOptionValue = Left$(strOptionValue, Index - 1) & CStr(Value) & Mid$(strOptionValue, Index + 1)
'    End If

    '优化后的代码
    Mid$(strOptionValue, Index, 1) = Value
    
End Sub

'--------------------------------------------------------------------------
'替换文本中的一个字符为另一个字符
'Public Function CharacterReplace(Text As String, OldText As String, NewText As String) As String
    
'优化前的代码
'    Dim intPos As Integer
'    intPos = 1
'
'    Dim strText As String
'    strText = Text
'
'    '旧字符长度
'    Dim intLength As Integer
'    intLength = Len(OldText)
'
'    Do
'        intPos = InStr(intPos, strText, OldText, vbTextCompare)
'        If intPos = 0 Then Exit Do '没找到要替换的字符则退出
'        strText = Mid$(strText, 1, intPos - 1) & NewText & Mid$(strText, intPos + intLength)
'        intPos = intPos + intLength
'
'    Loop While True
'
'    '返回处理结果
'    Replace = strText
    
    '优化后的代码
'    Dim strTempText() As String
'    strTempText = Split(Text, OldText)
'    CharacterReplace = Join(strTempText, NewText)
'
'End Function
'--------------------------------------------------------------------------

'是不是全是大写字母与数字与下划线
Public Function AllMajuscule(Text As String) As Boolean
    
    '文本与文本长度
    Dim intTextLen As Long
    intTextLen = Len(Text)

    '是大写字母
    Dim blnIsCapital As Boolean
    
    '保存单个字符Ascii码
    Dim intChar As Integer
    
    '如果是大写字母与下划线则显示搜索按钮
    Dim I As Long
    For I = 1 To intTextLen
        intChar = Asc(Mid$(Text, I, 1))

        If (intChar > 64 And intChar < 91) Or (intChar > 47 And intChar < 58) _
            Or (intChar = 95) Then
            blnIsCapital = True
        Else
            blnIsCapital = False
            Exit For
        End If
    Next I
    
    AllMajuscule = blnIsCapital
    
End Function
'全是数字吗
Public Function AllNumber(Text As String) As Boolean
    Dim strText As String
    strText = Text
    
    Dim intLength As Integer
    intLength = Len(strText)
    
    Dim intChar As Integer
    
    Dim I As Long
    For I = 1 To intLength
        intChar = Asc(Mid$(strText, I, 1))
        
        '不是数字
        If intChar < 48 Or intChar > 57 Then
            AllNumber = False
            Exit Function
        End If
        
    Next I
    AllNumber = True
End Function
'文本中是否存在And Or Not
Public Function isExistAndOrNot(Text As String) As Boolean

    '判断常数值中是否有 and or not
    '如果有，则常数类型是逻辑型
    '否则是短整型
    Dim blnExist As Boolean

    If InStr(1, Text, "Or", vbTextCompare) = 0 Then
        blnExist = False
    Else
        blnExist = True
        GoTo DISPOSE
    End If

    If InStr(1, Text, "And", vbTextCompare) = 0 Then
        blnExist = False
    Else
        blnExist = True
        GoTo DISPOSE
    End If

    If InStr(1, Text, "Not", vbTextCompare) = 0 Then
        blnExist = False
    Else
        blnExist = True
    End If

DISPOSE:

    isExistAndOrNot = blnExist

End Function
'返回常量值
Public Function ConstReturnValue(Text As String) As String

    Dim strReturnConst() As String

    '找到这个常数
    If SearchAPI.GetConstValue(Text, strReturnConst) Then
        ConstReturnValue = strReturnConst(0)
    End If

End Function
