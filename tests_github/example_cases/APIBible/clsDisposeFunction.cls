VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsDisposeFunction"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'调用一个窗口的窗口函数，将一条消息发给那个窗口。除非消息处理完毕，
'否则该函数不会返回。SendMessageBynum， SendMessageByString是该函数的“类型安全”声明形式
Private Declare Function SendMessage Lib "user32" _
                Alias "SendMessageA" (ByVal hwnd As Long, _
                                      ByVal wMsg As Long, _
                                      ByVal wParam As Long, _
                                      lParam As Any) As Long

'查找文本
Private Const LB_FINDSTRINGEXACT = &H1A2

'保存函数分解结果类型
Private Type FunctionSplit
    FunctionName    As String       '函数名
    FunctionAlias   As String       '函数别名
    DllFileName     As String       '动态连接库名
    ReturnValueType As String       '返回值类型
    ParameterList   As String       '参数列表
End Type

'返回函数参数列表
Private Function ParameterList(Text As String) As String
    
    On Error GoTo ON_ERROR

    '公用定位符
    Dim intPos1 As Integer
    Dim intPos2 As Integer

    '得到括号内的部分
    intPos1 = InStr(1, Text, "(")
    intPos2 = InStr(intPos1 + 1, Text, ")")
    intPos1 = intPos1 + 1
    ParameterList = Mid$(Text, intPos1, intPos2 - intPos1)

    Exit Function
    
ON_ERROR:
    '错误信息
    ConvertError 20, Err.Description, Err.Number
    
End Function
'分解到函数
Private Sub SplitFunction(Text As String, ReturnFunctionSplit As FunctionSplit)
        
    On Error GoTo ON_ERROR
            
    Dim strFunctionName As String
    Dim strFunctionAlias As String
    Dim strDllFileName As String
    Dim strReturnValueType As String
    Dim strParameterList As String
    
    '公用定位符
    Dim intPos1 As Integer
    Dim intPos2 As Integer
    
    intPos1 = InStr(1, Text, " Lib ", vbTextCompare)
    intPos2 = InStrRev(Text, " ", intPos1 - 1, vbTextCompare)
    
    '得到函数名
    intPos2 = intPos2 + 1
    strFunctionName = Mid$(Text, intPos2, intPos1 - intPos2)
    
    '以上面得到的Lib位置为基础, 得到使用的dll
    intPos1 = intPos1 + 5
    intPos2 = InStr(intPos1, Text, " ", vbTextCompare)
    strDllFileName = Mid$(Text, intPos1, intPos2 - intPos1) '有双引号
    
    '得到别名
    intPos1 = InStr(1, Text, " Alias ", vbTextCompare)
    If intPos1 <> 0 Then
        intPos1 = intPos1 + 8
        intPos2 = InStr(intPos1, Text, Chr(34))
        strFunctionAlias = Mid$(Text, intPos1, intPos2 - intPos1)
    End If
    
    '如果是函数则得到返回值类型，是过程则返回值为void
    intPos1 = InStr(1, Text, "Declare Function", vbTextCompare)
    If intPos1 = 0 Then
        '没有找到"Declare Function"则说明是过程("Declare Sub") 是过程返回值为Empty
        strReturnValueType = ""
    Else
        '是函数，得到函数返回值类型
        intPos2 = InStr(1, Text, ") As")
        strReturnValueType = Mid$(Text, intPos2 + 5)
    End If
    
    '返回参数列表
    strParameterList = ParameterList(Text)
    
    With ReturnFunctionSplit
        .FunctionName = strFunctionName
        .FunctionAlias = strFunctionAlias
        .DllFileName = strDllFileName
        .ReturnValueType = strReturnValueType
        .ParameterList = strParameterList
    End With

    Exit Sub
ON_ERROR:
    '错误信息
    ConvertError 21, Err.Description, Err.Number
    
End Sub
'vb函数 ---> vb.net函数
Public Function VbFunctionToVbNetFunction(Text As String, Area As String) As String

    On Error GoTo ON_ERROR
            
    Dim strText As String
    strText = Text

    '得到参数列表
    Dim strParameter As String
    strParameter = ParameterList(strText)
    
    '保存全部参数
    Dim strAllParameter As String
    
    '是有参数的
    If Len(strParameter) <> 0 Then
    
        '用Split 以豆号分隔
        Dim strParameterList() As String
        strParameterList = Split(strParameter, ",")
        
        '以上面为基础每条记录用split以空格再分隔, 处理每个参数
        Dim strTemp() As String
        Dim I As Long
        For I = 0 To UBound(strParameterList)
            strTemp = Split(Trim$(strParameterList(I)), " ")

            '判断每个参数是否有返回值，无返回值则加上ref,如果返回值是ByRef， _
             则改为ref，如果返回值byval则删除
                 
            '
            ' 未指明是以什么方式传递参数则是传址方式传递参数
            '
            ' 指明了是以什么方式传递参数则按指定方式传递参数
            '
            '
            
                '等于3则是传址类型
            If UBound(strTemp) + 1 = 3 Then
                
                '没有指定参数传递类型则是传址类型,并且用户设置为结构体添加为类，那么加上<[In], Out>
                If InOutDispose(strTemp(2)) Then
            
                    '没有指定参数传递方式则是传址方式,加上ByRef
                            '类型                  参数名
                    strAllParameter = strAllParameter _
                                        & ("<[In] Out> ByVal " _
                                        & strTemp(0) _
                                        & " As " _
                                        & strTemp(2) _
                                        & ", ")
                Else
                
                    '没有指定参数传递方式则是传址方式,加上ByRef
                            '类型                  参数名
                    strAllParameter = strAllParameter _
                                        & ("ByRef " _
                                        & strTemp(0) _
                                        & " As " _
                                        & strTemp(2) _
                                        & ", ")
                
                End If
            
            Else
                '等于4是传值
                If StrComp(strTemp(0), "ByRef", vbTextCompare) = 0 Then
                        '类型               参数名
                    strAllParameter = strAllParameter _
                                        & ("ByRef " _
                                        & strTemp(1) _
                                        & " As " _
                                        & strTemp(3) _
                                        & ", ")
                                        
                Else
                    
                    '没有指定参数传递类型则是传址类型,并且用户设置为结构体添加为类，那么加上<[In], Out>
                    If InOutDispose(strTemp(2)) Then
                            
                            '类型       参数名
                        strAllParameter = strAllParameter _
                                            & ("<[In] Out> ByVal " _
                                            & strTemp(1) _
                                            & " As " _
                                            & strTemp(3) _
                                            & ", ")
                    
                    Else
                        
                            '类型       参数名
                        strAllParameter = strAllParameter _
                                            & ("ByVal " _
                                            & strTemp(1) _
                                            & " As " _
                                            & strTemp(3) _
                                            & ", ")
                    
                    End If
                
                End If
                
            End If
            
        Next I
        
    End If
    
    '有参数
    If Len(strAllParameter) <> 0 Then
        '处理参数列表中的最后一个豆号
        strAllParameter = Mid$(strAllParameter, 1, Len(strAllParameter) - 2)
    End If
    
    '公用定位符
    Dim intPos1 As Integer
    Dim intPos2 As Integer
    
    intPos1 = InStr(1, Text, "(")
    intPos2 = InStr(intPos1, Text, ")")

    VbFunctionToVbNetFunction = Area _
                                & Mid$(strText, 1, intPos1) _
                                & strAllParameter _
                                & Mid$(strText, intPos2)

    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 22, Err.Description, Err.Number
    
End Function
'vb函数 ---> vb.net函数DllImport方式
Public Function VbFunctionToVbNetFunction2(Text As String, _
    Area As String, _
    blnSetLastError As Boolean, _
    csDICharSet As CharSet, _
    blnExactSpelling As Boolean, _
    ccCallingConvention As CallingConvention, _
    blnAddSetLastError As Boolean, _
    blnAddDICharSet As Boolean, _
    blnAddExactSpelling As Boolean, _
    blnAddCallingConvention As Boolean, _
    blnRemarkSetLastError As Boolean, _
    blnRemarkDICharSet As Boolean, _
    blnRemarkExactSpelling As Boolean, _
    blnRemarkCallingConvention As Boolean) As String
    
    On Error GoTo ON_ERROR
            
    Dim strText As String
    strText = Text
    
    '得到函数各部分
    Dim strTempSave As FunctionSplit
    SplitFunction strText, strTempSave
        
    '没有找到"Declare Function"则说明是过程("Declare Sub")
    strTempSave.ReturnValueType = IIf(strTempSave.ReturnValueType = "", "Sub", "Function")
    
    '公用定位符
    Dim intPos As Integer
    
    '得到(后的部分
    intPos = InStr(1, strText, "(")
    strText = Mid$(strText, intPos)
    
    '参数处理
    Dim intPos1 As Integer
    intPos1 = InStr(1, strText, ")")
    
    Dim strParameter As String
    strParameter = Mid$(strText, 2, intPos1 - 2)
        
    '保存全部参数
    Dim strAllParameter As String
    
    '是有参数的
    If Len(strParameter) <> 0 Then
    
        '用Split 以豆号分隔
        Dim strParameterList() As String
        strParameterList = Split(strParameter, ",")
        
        '以上面为基础每条记录用split以空格再分隔, 处理每个参数
        Dim strTemp() As String
        Dim I As Long
        For I = 0 To UBound(strParameterList)
            strTemp = Split(Trim$(strParameterList(I)), " ")

            '判断每个参数是否有返回值，无返回值则加上ref,如果返回值是ByRef， _
             则改为ref，如果返回值byval则删除
                 
            '
            ' 未指明是以什么方式传递参数则是传址方式传递参数
            '
            ' 指明了是以什么方式传递参数则按指定方式传递参数
            '
            '
            
                '等于3则是传址类型
            If UBound(strTemp) + 1 = 3 Then
                
                '没有指定参数传递类型则是传址类型,并且用户设置为结构体添加为类，那么加上<[In], Out>
                If InOutDispose(strTemp(2)) Then
            
                    '没有指定参数传递方式则是传址方式,加上ByRef
                            '类型                  参数名
                    strAllParameter = strAllParameter _
                                        & ("<[In] Out> ByVal " _
                                        & strTemp(0) _
                                        & " As " _
                                        & strTemp(2) _
                                        & ", ")
                Else
                
                    '没有指定参数传递方式则是传址方式,加上ByRef
                            '类型                  参数名
                    strAllParameter = strAllParameter _
                                        & ("ByRef " _
                                        & strTemp(0) _
                                        & " As " _
                                        & strTemp(2) _
                                        & ", ")
                
                End If
            
            Else
                '等于4是传值
                If StrComp(strTemp(0), "ByRef", vbTextCompare) = 0 Then
                        '类型               参数名
                    strAllParameter = strAllParameter _
                                        & ("ByRef " _
                                        & strTemp(1) _
                                        & " As " _
                                        & strTemp(3) _
                                        & ", ")
                                        
                Else
                    
                    '没有指定参数传递类型则是传址类型,并且用户设置为结构体添加为类，那么加上<[In], Out>
                    If InOutDispose(strTemp(2)) Then
                            
                            '类型       参数名
                        strAllParameter = strAllParameter _
                                            & ("<[In] Out> ByVal " _
                                            & strTemp(1) _
                                            & " As " _
                                            & strTemp(3) _
                                            & ", ")
                    
                    Else
                        
                            '类型       参数名
                        strAllParameter = strAllParameter _
                                            & ("ByVal " _
                                            & strTemp(1) _
                                            & " As " _
                                            & strTemp(3) _
                                            & ", ")
                    
                    End If
                
                End If
                
            End If
            
        Next I
        
    End If
    
    '有参数才处理
    If Len(strAllParameter) <> 0 Then
        '处理参数列表中的最后一个豆号
        strAllParameter = Mid$(strAllParameter, 1, Len(strAllParameter) - 2)
    End If
    
    strAllParameter = "(" + strAllParameter + Mid$(strText, intPos1)
        
    '保存全部结果
    Dim strAllText As String
    '-----------------------------------------------
    Dim strSetLastError As String
    If blnAddSetLastError Then
    
        '设置值
        strSetLastError = ", SetLastError := " & CStr(blnSetLastError)
        
        '是否注释
'        If blnRemarkSetLastError Then
'            strSetLastError = "/*" & strSetLastError & "*/"
'        End If
        
        strAllText = strAllText & strSetLastError
        
    End If
    
    '-----------------------------------------------
    Dim strCharSet As String
    If blnAddDICharSet Then
        
        Select Case csDICharSet
            Case csAuto: strCharSet = "Auto"
            Case csUnicode: strCharSet = "Unicode"
            Case csAnsi: strCharSet = "Ansi"
        End Select
        
        strCharSet = "CharSet := CharSet." & strCharSet
        
'        If blnRemarkDICharSet Then
'            strCharSet = vbCrLf & "/*" & ", " & strCharSet & "*/"
'        Else
            strCharSet = ", _" & vbCrLf & strCharSet
'        End If
        
        strAllText = strAllText & strCharSet
        
    End If
    
    '-----------------------------------------------
    Dim strExactSpelling As String
    If blnAddExactSpelling Then
        
        '设置值
        strExactSpelling = ", ExactSpelling := " & CStr(blnExactSpelling)
        
        '是否注释
'        If blnRemarkExactSpelling Then
'            strExactSpelling = "/*" & strExactSpelling & "*/"
'        End If
        
        strAllText = strAllText & strExactSpelling
        
    End If
    
    '-----------------------------------------------
    Dim strCallingConvention As String
    If blnAddCallingConvention Then
       
        '设置值
        strCallingConvention = "CallingConvention := CallingConvention." _
            & IIf(ccCallingConvention = ccCdecl, "Cdecl", "StdCall")
        
        '是否注释
'        If blnRemarkCallingConvention Then
'            strCallingConvention = vbCrLf & "/*" & ", " & strCallingConvention & "*/"
'        Else
            strCallingConvention = ", _" & vbCrLf & strCallingConvention
'        End If
        
        strAllText = strAllText & strCallingConvention
        
    End If
        
    VbFunctionToVbNetFunction2 = "<DllImport(" _
                                & strTempSave.DllFileName _
                                & ", EntryPoint:=" _
                                & Chr$(34) _
                                & strTempSave.FunctionName _
                                & Chr$(34) _
                                & strAllText _
                                & ")> _" _
                                & vbCrLf _
                                & Area _
                                & "Shared " _
                                & strTempSave.ReturnValueType _
                                & " " _
                                & strTempSave.FunctionName _
                                & strAllParameter _
                                & vbCrLf _
                                & "End " _
                                & strTempSave.ReturnValueType
    
    Exit Function
    
ON_ERROR:
    '错误信息
    ConvertError 23, Err.Description, Err.Number
    
End Function
'In/Out处理
Private Function InOutDispose(Text As String) As Boolean
    
    '将类型添加为结构体，则不作处理
    If ReadOption(8) = 0 Then
        InOutDispose = False
        Exit Function
    End If
    
    '将类型添加为类，则判断是否为结构体类型
    InOutDispose = AllMajuscule(Text) = True
        
End Function
'--------------------------------------------------------------------------
'VB函数 ---> C#函数
Public Function VbFunctionToCSharpFunction(Text As String, _
    Area As String, _
    blnSetLastError As Boolean, _
    csDICharSet As CharSet, _
    blnExactSpelling As Boolean, _
    ccCallingConvention As CallingConvention, _
    blnAddSetLastError As Boolean, _
    blnAddDICharSet As Boolean, _
    blnAddExactSpelling As Boolean, _
    blnAddCallingConvention As Boolean, _
    blnRemarkSetLastError As Boolean, _
    blnRemarkDICharSet As Boolean, _
    blnRemarkExactSpelling As Boolean, _
    blnRemarkCallingConvention As Boolean) As String
    
    On Error GoTo ON_ERROR
            
    Dim strText As String
    strText = Text
    
    '得到函数各部分
    Dim strTempSave As FunctionSplit
    SplitFunction strText, strTempSave
        
    '没有找到"Declare Function"则说明是过程("Declare Sub")
    If Len(strTempSave.ReturnValueType) = 0 Then
        strTempSave.ReturnValueType = "void"
    End If
        
    '保存全部参数
    Dim strAllParameter As String
    
    '是有参数的
    If Len(strTempSave.ParameterList) <> 0 Then
    
        '用Split 以豆号分隔
        Dim strParameterList() As String
        strParameterList = Split(strTempSave.ParameterList, ",")
        
        '以上面为基础每条记录用split以空格再分隔, 处理每个参数
        Dim strTemp() As String
        Dim I As Long
        For I = 0 To UBound(strParameterList)
            strTemp = Split(Trim$(strParameterList(I)), " ")

            '判断每个参数是否有返回值，无返回值则加上ref,如果返回值是ByRef， _
             则改为ref，如果返回值byval则删除
     
                '等于3则是传址类型
            If UBound(strTemp) + 1 = 3 Then
            
                If InOutDispose(strTemp(2)) Then
                
                     '没有指定参数传递类型则是传址类型,并且用户设置为结构体添加为类，那么加上[In, Out]
                                '类型               参数名
                    strAllParameter = strAllParameter _
                                        & ("[In Out] " _
                                        & strTemp(2) _
                                        & " " _
                                        & strTemp(0) _
                                        & ",")
                                       
                Else
                
                    '没有指定参数传递类型则是传址类型,加上ref
                                '类型               参数名
                    strAllParameter = strAllParameter _
                                        & ("ref " _
                                        & strTemp(2) _
                                        & " " _
                                        & strTemp(0) _
                                        & ",")
                                    
                End If
            Else
                '等于4是传值
                If StrComp(strTemp(0), "ByRef", vbTextCompare) = 0 Then
                           '类型               参数名
                    strAllParameter = strAllParameter _
                                    & ("ref " _
                                    & strTemp(3) _
                                    & " " _
                                    & strTemp(1) _
                                    & ",")
                Else
                           '类型               参数名
                    strAllParameter = strAllParameter _
                                    & (strTemp(3) _
                                    & " " _
                                    & strTemp(1) _
                                    & ",")
                End If
                
            End If
            
        Next I
        
    End If
    
    '有参数才处理
    If Len(strAllParameter) <> 0 Then
        '处理参数列表中的最后一个豆号
        strAllParameter = Mid$(strAllParameter, 1, Len(strAllParameter) - 1)
    End If
    
    '保存全部结果
    Dim strAllText As String
    '-----------------------------------------------
    Dim strSetLastError As String
    If blnAddSetLastError Then
    
        '设置值
        strSetLastError = ", SetLastError = " & LCase$(CStr(blnSetLastError))
        
        '是否注释
        If blnRemarkSetLastError Then
            strSetLastError = "/*" & strSetLastError & "*/"
        End If
        
        strAllText = strAllText & strSetLastError
        
    End If
    
    '-----------------------------------------------
    Dim strCharSet As String
    If blnAddDICharSet Then
        
        Select Case csDICharSet
            Case csAuto: strCharSet = "Auto"
            Case csUnicode: strCharSet = "Unicode"
            Case csAnsi: strCharSet = "Ansi"
        End Select
        
        strCharSet = "CharSet = CharSet." & strCharSet
        
        If blnRemarkDICharSet Then
            strCharSet = vbCrLf & "/*" & ", " & strCharSet & "*/"
        Else
            strCharSet = ", " & vbCrLf & strCharSet
        End If
        
        strAllText = strAllText & strCharSet
        
    End If
    
    '-----------------------------------------------
    Dim strExactSpelling As String
    If blnAddExactSpelling Then
        
        '设置值
        strExactSpelling = ", ExactSpelling = " & LCase$(CStr(blnExactSpelling))
        
        '是否注释
        If blnRemarkExactSpelling Then
            strExactSpelling = "/*" & strExactSpelling & "*/"
        End If
        
        strAllText = strAllText & strExactSpelling
        
    End If
    
    '-----------------------------------------------
    Dim strCallingConvention As String
    If blnAddCallingConvention Then
       
        '设置值
        strCallingConvention = "CallingConvention = CallingConvention." _
            & IIf(ccCallingConvention = ccCdecl, "Cdecl", "StdCall")
        
        '是否注释
        If blnRemarkCallingConvention Then
            strCallingConvention = vbCrLf & "/*" & ", " & strCallingConvention & "*/"
        Else
            strCallingConvention = ", " & vbCrLf & strCallingConvention
        End If
        
        strAllText = strAllText & strCallingConvention
        
    End If
    
    '返回处理结果
    VbFunctionToCSharpFunction = "[DllImport(" _
                                & strTempSave.DllFileName _
                                & ", EntryPoint=" _
                                & Chr$(34) _
                                & strTempSave.FunctionName _
                                & Chr$(34) _
                                & strAllText _
                                & ")]" _
                                & vbCrLf _
                                & Area _
                                & "static extern " _
                                & strTempSave.ReturnValueType _
                                & " " _
                                & strTempSave.FunctionName _
                                & "(" _
                                & strAllParameter _
                                & ");"
   

    Exit Function
    
ON_ERROR:
    '错误信息
    ConvertError 24, Err.Description, Err.Number
    
End Function
'汉化易语言参数
Public Function ChineseDispose(Parameter As String) As String
    Dim lngIndex As Long
    lngIndex = SendMessage(frmMain.lstEnglish.hwnd, LB_FINDSTRINGEXACT, -1, ByVal Parameter)
    
    If lngIndex > -1 Then
        ChineseDispose = frmMain.lstChinese.List(lngIndex)
    Else
        ChineseDispose = Parameter
    End If
    
End Function

'vb函数转换为易语言函数
Public Function VbFunctionToEFunction(Text As String, Area As String, Explain As String) As String

'    On Error GoTo ON_ERROR
            
    Dim strText As String
    strText = Text
    
    '得到函数各部分
    Dim strTempSave As FunctionSplit
    SplitFunction strText, strTempSave
    
    '是私有还是公有
    Dim strIsPrivatePublic As String
    strIsPrivatePublic = IIf(StrComp(Area, "private ") = 0, ",", ", 公开")
    
    '保存全部参数
    Dim strAllParameter As String
    
    '是有参数的
    If Len(strTempSave.ParameterList) <> 0 Then
    
        '用Split 以豆号分隔
        Dim strParameterList() As String
        strParameterList = Split(strTempSave.ParameterList, ",")
        
        '以上面为基础每条记录用split以空格再分隔, 处理每个参数
        Dim strTemp() As String
        Dim I As Long
        For I = 0 To UBound(strParameterList)
            strTemp = Split(Trim$(strParameterList(I)), " ")
            

            '判断每个参数是否有返回值，无返回值则加上ref,如果返回值是ByRef， _
             则改为ref，如果返回值byval则删除
     
                '等于3则是传址类型
            If UBound(strTemp) + 1 = 3 Then
                '没有指定参数传递类型则是传址类型,加上ref
                            '参数名          类型
                strAllParameter = strAllParameter _
                                & (String$(3, " ") _
                                & ".参数 " _
                                & IIf(ReadOption(49) = 0, strTemp(0), ChineseDispose(strTemp(0))) _
                                & "," _
                                & strTemp(2) _
                                & ",传址" _
                                & vbCrLf)
            Else
                '等于4是传值
                If StrComp(strTemp(0), "ByRef", vbTextCompare) = 0 Then
                                '类型        参数名
                    strAllParameter = strAllParameter _
                                    & (String$(3, " ") _
                                    & ".参数 " _
                                    & IIf(ReadOption(49) = 0, strTemp(1), ChineseDispose(strTemp(1))) _
                                    & "," _
                                    & strTemp(3) _
                                    & ",传址" _
                                    & vbCrLf)
                Else
                               '类型        参数名
                    strAllParameter = strAllParameter _
                                    & (String$(3, " ") _
                                    & ".参数 " _
                                    & IIf(ReadOption(49) = 0, strTemp(1), ChineseDispose(strTemp(1))) _
                                    & "," _
                                    & strTemp(3) _
                                    & vbCrLf)
                End If
            End If
            
        Next I
        
    End If
    
    '有参数才处理
    If Len(strAllParameter) <> 0 Then
        '处理参数列表中的最后一个豆号
        strAllParameter = Mid$(strAllParameter, 1, Len(strAllParameter) - 1)
    End If
    
    '有备注
    If Len(Explain) <> 0 Then
    
        '处理注释换行问题
        
        '易语言不支持注释的换行,所以要清除掉换行符
        '(已在易论坛反映这个问题,下个版本可能会改进,如果改进了，则删除下面五行代码就可以了)
        
        Dim strTempSaveText() As String
        strTempSaveText = Split(Explain, vbCrLf)
        If UBound(strTempSaveText) <> 0 Then
            Explain = Join(strTempSaveText, "")
        End If
        
        Explain = "," & Explain
    End If
    
    '返回处理结果
    VbFunctionToEFunction = ".版本 2" _
                            & vbCrLf _
                            & vbCrLf _
                            & ".DLL命令 " _
                            & strTempSave.FunctionName _
                            & "," _
                            & strTempSave.ReturnValueType _
                            & "," _
                            & strTempSave.DllFileName _
                            & "," _
                            & Chr$(34) _
                            & IIf(Len(strTempSave.FunctionAlias) <> 0, strTempSave.FunctionAlias, strTempSave.FunctionName) _
                            & Chr$(34) _
                            & strIsPrivatePublic _
                            & Explain _
                            & vbCrLf _
                            & strAllParameter
                            
    Exit Function
    
'ON_ERROR:
    '错误信息
'    ConvertError 25, Err.Description, Err.Number
    
End Function
