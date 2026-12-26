VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsFormatCharacter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'枚举声明------------------------------------------------------
'声明范围
Public Enum DeclareArea
    isPrivate  '私有的
    isPublic   '公有的
End Enum

'什么类型
Public Enum WhatType
    isFunction  '是函数
    isType      '是类型
    isConst     '是常数
End Enum

'转换成什么语言
Public Enum WhatLanguage
    isvb              '是VB语言(指vb6及以下版本)
    isVbNetClassical  '是VB.net语言(指vb7及以上版本)经典的格式声明
    isVbNetDllImport  '是VB.net语言(指vb7及以上版本)DllImport格式声明
    isCsharp1x        '是C#语言1.x
    isCsharp20        '是C#语言2.0
    isE               '是易语言
End Enum

'处理Any类型
Public Enum DisposeAnyType
    PromptSelect            '提示选择类型
    ConvertStringType       '直接转换成String
    ConvertLongType         '直接转换成Long
    NoConvert               '默认不转换
End Enum

'注释样式
Public Enum NoteStyle
    style1
    style2
    style3
    style4
End Enum

'C# 的注释样式
'//
'/*    */
'/**   **/
'-------------
'vb6的注释是单引号注释
'和单引号注释加空格 下划线

'花括号样式
Public Enum ParenthesesStyle
    psParenthesesStyle1
    psParenthesesStyle2
    psParenthesesStyle3
End Enum

'public class abc{
'
'}
'public class abc
'{
'
'}
'public class abc
'    {
'
'    }

'DllImportAttribute特性
Public Enum CharSet
    csAuto
    csUnicode
    csAnsi
End Enum

Public Enum CallingConvention
    ccCdecl
    ccStdCall
End Enum

'StructLayoutAttribute 特性
Public Enum LayoutKind
    lkSequential
    lkExplicit
    lkAuto
End Enum

'==================================================

Private wtCurrentlyDisposeItemType           As WhatType        '当前处理项类型

Private wlCurrentlyItemConvertWhatLanguage   As WhatLanguage    '当前项转换成什么语言

Private nsCSharpNoteStyle                    As NoteStyle       'C#注释样式

Private nsVB6NoteStyle                       As NoteStyle       'vb6注释样式

'==================================================

Private clsConvertFunction As clsDisposeFunction     '转换函数类

Private clsConvertType     As clsDisposeType         '转换类型类

Private clsConvertConst    As clsDisposeConst        '转换常数类

'------------------------------------------
Private clsDisposeAnyType     As clsDisposeAny      '处理Any类型类

Private ChangeKeywords        As clsChangeKeywords  '改变关键字

Private clsFormatAPIDeclare   As clsTrimFunction    '代码整理类

'==================================================

Private blnAddFunctionType     As Boolean   '添加函数中的类型

Private blnAddTypeType         As Boolean   '添加类型中的类型

Private blnAddTypeConst        As Boolean   '添加类型中的常数

Private blnAddConstConst       As Boolean   '添加常数中的常数

Private blnAutoTrimCode        As Boolean   '自动整理代码

Private blnAddExplain          As Boolean   '自动添加备注

'------------------------------------------
Private blnVBnetStructureAddClass    As Boolean           '是不是将vb.net结构体添加为类

Private blnCSharpStructureAddClass   As Boolean           '是不是将C#结构体添加为类

Public psParenthesesStyle            As ParenthesesStyle  '花括号样式
'------------------------------------------

Private blnVBShowDeclareConst    As Boolean '显示声明VB6常数

Private blnVBNetShowDeclareConst As Boolean '显示声明VBnet常数

'------------------------------------------

'DllImportAttribute 特性

'特性值
Public blnSetLastError As Boolean
Public csDICharSet As CharSet
Public blnExactSpelling As Boolean
Public ccCallingConvention As CallingConvention

'是否添加特性
Public blnAddSetLastError As Boolean
Public blnAddDICharSet As Boolean
Public blnAddExactSpelling As Boolean
Public blnAddCallingConvention As Boolean

'是否注释特性
Public blnRemarkSetLastError As Boolean
Public blnRemarkDICharSet As Boolean
Public blnRemarkExactSpelling As Boolean
Public blnRemarkCallingConvention As Boolean

'StructLayoutAttribute 特性

'特性值
Public csSLCharSet As CharSet
Public lkLayoutKind As LayoutKind
Public btePack As Byte
'Public intSize As Integer '不能指定它的大小

'是否添加特性
Public blnAddSLCharSet As Boolean
Public blnAddLayoutKind As Boolean
Public blnAddPack As Boolean
Public blnAddSize As Boolean

'是否注释特性
Public blnRemarkSLCharSet As Boolean
Public blnRemarkLayoutKind As Boolean
Public blnRemarkPack As Boolean
Public blnRemarkSize As Boolean
'------------------------------------------


'通过类型名得到类型体
Private Function GetAllType(colTypeText As Collection, Area As String) As String
    
    On Error GoTo ON_ERROR
    
    '保存类型列表
    Dim strSaveTypeList As String

    '处理传来的类型列表
    '保存搜索结果
    Dim strTempValue() As String
    Dim I As Long
    For I = 1 To colTypeText.Count
        '====================================

        '搜索到则
        If SearchAPI.GetType(colTypeText(I), strTempValue) Then

            '处理重复
            Dim strMyTemp As String
            
            '从VB转到当前选择的类型
            strMyTemp = DisposeType(Area, strTempValue(0))
            
            If InStr(1, strSaveTypeList, strMyTemp) = 0 Then
                strSaveTypeList = strMyTemp _
                            & "|" _
                            & colTypeText(I) _
                            & "|" _
                            & strSaveTypeList

            End If
            
        End If

        '====================================
    Next I

    '返回类型体列表
    GetAllType = strSaveTypeList
    
    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 12, Err.Description, Err.Number
End Function
'反回函数相关的类型
'------------------------------------------------
Public Function GetFunctionType(FunctionText As String, Area As String) As String

    On Error GoTo ON_ERROR
    
    Dim strText As String
    strText = FunctionText

    '公用定位符
    Dim intPos1 As Integer
    Dim intPos2 As Integer

    '得到括号内的部分
    Dim strParameter As String
    intPos1 = InStr(1, strText, "(")
    intPos2 = InStr(intPos1 + 1, strText, ")")
    intPos1 = intPos1 + 1
    strParameter = Mid$(strText, intPos1, intPos2 - intPos1)

    '添加返回值类型
    Dim strReturnValue As String
    strReturnValue = Mid$(strText, intPos2)
     
    Dim intPos3 As Integer
    intPos3 = InStr(1, strReturnValue, "As")

    If intPos3 > 0 Then
        
        '括号内有参数列表则在返回值类型前加逗号
        If Len(strParameter) <> 0 Then
            strParameter = strParameter _
                        & ","
        End If
        
        strParameter = strParameter & Mid$(strReturnValue, intPos3 + 3)
        
    End If
    
    'MsgBox (strParameter)
    
    '是有参数的
    If Len(strParameter) <> 0 Then

        '用Split 以豆号分隔
        Dim strParameterList() As String
        strParameterList = Split(strParameter, ",")

        '保存全部参数
        Dim strTempSaveType As String

        '以上面为基础每条记录用split以空格再分隔, 处理每个参数
        Dim strTemp() As String

        '保存类型列表
        Dim colSaveType As New Collection

        Dim I As Long

        For I = 0 To UBound(strParameterList)

            '以空格分解:传递方式 变量名 as 类型
            strTemp = Split(Trim$(strParameterList(I)), " ")

            '得到类型
            strTempSaveType = strTemp(UBound(strTemp))

            '如果当前这个类型全部是大写与下划线
            If AllMajuscule(strTempSaveType) Then

                '添加到集合中保存，以在类型中提取类型
                colSaveType.Add strTempSaveType

            End If

        Next I

        '保存类型体列表
        Dim strSaveTypeList As String

        strSaveTypeList = GetAllType(colSaveType, Area)

    End If

    '释放内存占用
    Set colSaveType = Nothing

    '反回所有得到的类型体
    GetFunctionType = strSaveTypeList

    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 11, Err.Description, Err.Number
    
End Function
'返回类型的类型
Private Function DistillTypeType(TypeText As String, Area As String) As Collection

    On Error GoTo ON_ERROR
    
    Dim strText As String
    strText = TypeText

    Dim strType() As String

    strType = Split(Trim$(strText), vbCrLf)

    Dim I As Long

    Dim colReturnText As New Collection

    Dim strTypeSplit() As String

    For I = 1 To UBound(strType) - 1

        strTypeSplit = Split(strType(I), " ")

        '得到类型
        If UBound(strTypeSplit) = 2 Then

            '全是大写, 即是常数
            If AllMajuscule(strTypeSplit(2)) Then

                colReturnText.Add strTypeSplit(2)

            End If

        End If

    Next I

    '返回得类型体中的类型
    Set DistillTypeType = colReturnText

    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 10, Err.Description, Err.Number

End Function
'清除首尾括号
Private Function ClearBracket(Text As String) As String
    
    On Error GoTo ON_ERROR

    Dim strText As String

    strText = Trim$(Text)

    If Left$(strText, 1) = "(" Then
        strText = Mid$(strText, 2)
    End If

    If Right$(strText, 1) = ")" Then
        strText = Mid$(strText, 1, Len(strText) - 1)
    End If

    ClearBracket = strText

    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 9, Err.Description, Err.Number
    
End Function

'得到常数中的常数
Private Function GetConst(DeclareArea As String, Text As String) As String
    
    On Error GoTo ON_ERROR

    '保存得到的所有常数
    Dim strAllConst As String

    Dim strText As String

    strText = Text

    '得常数声明中等号后面的数据
    Dim intPos As Integer

    intPos = InStr(1, strText, "=")

    Dim strTempText As String
    strTempText = Mid$(strText, intPos + 1)
    strTempText = Trim$(strTempText)

    Dim strType As String

    '判断常数值中是否有 and or not
    If isExistAndOrNot(strTempText) Then

        '有And Or Not
        '分解，得到常数名
        Dim strConstList() As String

        strConstList = Split(strTempText, " ")

        Dim I As Long

        For I = 0 To UBound(strConstList)


            '清除字符首尾括号
            strTempText = ClearBracket(strConstList(I))

            '判断每一个分解的字符不是Or Not And, 不是空的, 是大写字母与下划线
            If isExistAndOrNot(strTempText) = False _
                And Len(strTempText) <> 0 _
                And AllMajuscule(strTempText) Then

                '得到常数全声明

                '保存搜索结果
                Dim strTempValue() As String

                '搜索到则
                If SearchAPI.GetConst(strTempText, strTempValue) Then

                    '格式化全称
                    strTempValue(0) = DisposeConst(DeclareArea, strTempValue(0))

                    '还没有则添加
                    If Len(strAllConst) = 0 Then

                        strAllConst = strAllConst _
                                    & (strTempValue(0) _
                                    & vbCrLf _
                                    & vbCrLf)
                    '已经有了避免重复添加
                    Else

                        If InStr(1, strAllConst, strTempValue(0), vbTextCompare) = 0 Then

                            strAllConst = strAllConst _
                                        & (strTempValue(0) _
                                        & vbCrLf _
                                        & vbCrLf)
                        End If

                    End If

                End If

            End If

        Next I

        '返回得到的结果
        GetConst = strAllConst

    End If
    
    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 8, Err.Description, Err.Number
    
End Function
'处理类型中的常数
Private Function DistillTypeConst(TypeText As String, Area As String) As String
    
    On Error GoTo ON_ERROR

    Dim strText As String
    strText = TypeText
    
    Dim strTypeText() As String

    '以回车符分隔
    strTypeText = Split(Trim$(strText), vbCrLf)

    Dim I As Long

    Dim intPos1 As Integer
    Dim intPos2 As Integer
    Dim intPos3 As Integer
    Dim intPos4 As Integer

    '保存单个变量进行处理
    Dim strParameter As String
    
    '处理后的参数列表
    Dim strParameterList As String
    
    '保存常数列表
    Dim strConstList As String
    
    '保存括号内的常数
    Dim strConstText As String

    '保存变量初始化文本
    Dim strInitialize As String

    '保存变量名
    Dim strVariableName() As String

    For I = 1 To UBound(strTypeText) - 1
        
        '保存结构体中的单个变量
        strParameter = strTypeText(I)
        
        '变量中是否有(
        
        '---------  原来的代码  ---------
        'intPos1 = InStr(1, strParameter, "(")
                
        '--------- 修改后的代码 ---------
        '添加FieldOffset属性时修改的代码
        '除开FieldOffset(这个关键字中的左括号
        intPos1 = InStr(1, strParameter, "FieldOffset(")
        If intPos1 = 0 Then
            intPos1 = InStr(1, strParameter, "(")
        Else
            intPos1 = InStr(intPos1 + 12, strParameter, "(")
        End If
        
        '-----------------------------
        
        If intPos1 > 0 Then
            
            '从括号下一个字符开始找下一半括号
            intPos1 = intPos1 + 1
        
            '得到另一半括号位置
            intPos2 = InStr(intPos1, strParameter, ")")
            
            '得到括号中的内容
            strConstText = Mid$(strParameter, intPos1, intPos2 - intPos1)

            '-------------------------------------------------------------------------
                        
            '处理括号中有 to 情况  Dim Abc(0 to 5) As String
            If InStr(1, strConstText, " to ", vbTextCompare) <> 0 Then
                '有 to 怎么处理
               
                '保存 to 前后的数字
                Dim lngToForwardNumber As Long
                Dim lngToBackNumber As Long
                
                '保存空字符位置
                Dim lngSpacePos As Long
                
                '得到第一个空格位置 0_to 5
                lngSpacePos = InStr(1, strConstText, " ")
                lngToForwardNumber = CLng(Left$(strConstText, lngSpacePos - 1))
                
                '得到第二个空格位置 0 to_5
                lngSpacePos = InStr(lngSpacePos + 1, strConstText, " ")
                lngToBackNumber = CLng(Mid$(strConstText, lngSpacePos + 1))
        
                'MsgBox "|" & lngToForwardNumber & "|" & lngToBackNumber & "|"
                
                'to前一个数字减后一个数字，得到数组大小，直接使用大小
                strConstText = CStr(lngToBackNumber - lngToForwardNumber)
                
'                strParameter = Mid$(strParameter, 1, intPos1 - 1) _
'                    & strConstText _
'                    & Mid$(strParameter, intPos2)
                
            End If
            
            '-------------------------------------------------------------------------

            '全是数字吗
            If AllNumber(strConstText) Then
                '是常数值
            Else
            
                '避免重复添加
                Dim strMyText1 As String
                
                strMyText1 = DisposeConst(Area, "const " _
                            & strConstText _
                            & " = " _
                            & ConstReturnValue(strConstText))
                            
                If InStr(1, strConstList, strMyText1, vbTextCompare) = 0 Then
                
                    '得到常数与常数相关常数
                    strConstList = strConstList _
                                & (strMyText1 _
                                & "|" _
                                & strConstText _
                                & "|")
                End If
                
            End If
            
            Select Case wlCurrentlyItemConvertWhatLanguage
                Case isvb
                    strParameterList = strParameterList & strParameter & vbCrLf
                    
                Case isVbNetClassical, isVbNetDllImport
                    
                    '为变量添加属性
                    strParameterList = strParameterList _
                                        & (vbCrLf _
                                        & vbTab _
                                        & "<VBFixedArray(" _
                                        & strConstText _
                                        & ")> _" _
                                        & vbCrLf)
                    
                    '清除括号内的文本
                    strParameterList = strParameterList _
                                        & (Mid$(strParameter, 1, intPos1 - 1) _
                                        & Mid$(strParameter, intPos2) _
                                        & vbCrLf)
                    
                    strVariableName = Split(strParameter, " ")
                    
                    '处理 abc(0 to 100) as string问题
                    If UBound(strVariableName) = 5 Then
                    
                        strInitialize = strInitialize _
                                    & (vbTab _
                                    & vbTab _
                                    & "ReDim " _
                                    & Mid$(strVariableName(1), 1, Len(strVariableName(1)) - 1) _
                                    & strConstText _
                                    & ")" _
                                    & vbCrLf)
                        
                    Else
                    
                        strInitialize = strInitialize _
                                    & (vbTab _
                                    & vbTab _
                                    & "ReDim " _
                                    & strVariableName(1) _
                                    & vbCrLf)
                    End If
                    
                Case isCsharp1x
                
                    '为变量添加属性
                    strParameterList = strParameterList _
                                        & (vbCrLf _
                                        & vbTab _
                                        & "[MarshalAs(UnmanagedType.ByValTStr, SizeConst=" _
                                        & strConstText _
                                        & ")]" _
                                        & vbCrLf)
                    
                    '清除括号内的文本
                    strParameter = Mid$(strParameter, 1, intPos1 - 2) _
                                    & Mid$(strParameter, intPos2 + 1)

                    strVariableName = Split(strParameter, " ")
                    
                    '有可能不该这么转换，如果是这样，将这三行删除即可。
                    '处理string 到char (不区大小写的比较)
                    If StrComp(strVariableName(1), "string", vbTextCompare) = False Then
                        strVariableName(1) = "char"
                    End If

                    '重组
                    strParameterList = strParameterList _
                                        & strVariableName(0) _
                                        & " " _
                                        & strVariableName(1) _
                                        & "[] " _
                                        & strVariableName(2) _
                                        & vbCrLf
                                        
                Case isCsharp20
                    
                    '变量重组
                    strParameter = Mid$(strParameter, 1, intPos1 - 2) _
                                    & "[" _
                                    & strConstText _
                                    & "]" _
                                    & Mid$(strParameter, intPos2 + 1) _
                                    & vbCrLf
                
                    '得到变量各部分
                    strVariableName = Split(strParameter, " ")
                
                    '处理string 到char (不区大小写的比较)
                    If StrComp(strVariableName(1), "string", vbTextCompare) = False Then
                        strVariableName(1) = "char"
                    End If
                
                    '把圆括号变方括号
                    strParameterList = strParameterList _
                                    & (strVariableName(0) _
                                    & " unsafe fixed " _
                                    & strVariableName(1) _
                                    & " " _
                                    & strVariableName(2))
                Case isE
                
            End Select
            
        End If

        '变量中是否有*
        intPos3 = InStr(1, strParameter, "*")
        If intPos3 > 0 Then
            
            '根据不同的语言得到星号后的常数或数值
            
            '通过*位置找空格
            intPos3 = intPos3 + 2
            
            Select Case wlCurrentlyItemConvertWhatLanguage
                Case isVbNetClassical, isVbNetDllImport, isvb
                
                    strConstText = Mid$(strParameter, intPos3)
                    
                Case isCsharp1x, isCsharp20
                    
                    '*号后面加两位然后找空格
                    intPos4 = InStr(intPos3, strParameter, " ")
                    
                    '得到定长数
                    strConstText = Mid$(strParameter, intPos3, intPos4 - intPos3)
                    
                Case isE
                
            End Select
            
            '清除首尾分隔空格
            strConstText = Trim$(strConstText)
            
            '全是数字吗
            If AllNumber(strConstText) Then
                '是常数值
            Else
                        
                '避免重复添加
                Dim strMyText2 As String
                
                '得到常数与常数相关常数
                strMyText2 = DisposeConst(Area, "const " _
                            & strConstText _
                            & " = " _
                            & ConstReturnValue(strConstText))

                If InStr(1, strConstList, strMyText2, vbTextCompare) = 0 Then
                
                    '得到常数与常数相关常数
                    strConstList = strConstList _
                                & (strMyText2 _
                                & "|" _
                                & strConstText _
                                & "|")

                End If
                
            End If
            
            Select Case wlCurrentlyItemConvertWhatLanguage
                Case isvb
                    strParameterList = strParameterList & strParameter & vbCrLf
                Case isVbNetClassical, isVbNetDllImport
                     
                    '得到变量各部分
                    strVariableName = Split(strParameter, " ")
                    
                    '重组变量
                    strParameter = strVariableName(0) _
                                    & " " _
                                    & strVariableName(1) _
                                    & "() " _
                                    & strVariableName(2) _
                                    & " " _
                                    & "Char"
                                    
                    '添加定长字符修饰符
                    strParameterList = strParameterList _
                                        & (vbCrLf _
                                        & vbTab _
                                        & "<VBFixedString(" _
                                        & strConstText _
                                        & "), MarshalAs(UnmanagedType.ByValArray, SizeConst:=" _
                                        & strConstText _
                                        & ")> _" _
                                        & vbCrLf _
                                        & strParameter _
                                        & vbCrLf)
                    
                Case isCsharp1x
                
                    '分解变量
                    strVariableName = Split(strParameter, " ")
                
                    '有可能不该这么转换，如果是这样，将这三行删除即可。
                    '处理string 到char (不区大小写的比较)
                    If StrComp(strVariableName(1), "string", vbTextCompare) = False Then
                        strVariableName(1) = "char"
                    End If
                    
                    '为变量添加属性
                    strParameterList = strParameterList _
                                        & (vbCrLf _
                                        & vbTab _
                                        & "[MarshalAs(UnmanagedType.ByValTStr, SizeConst=" _
                                        & strConstText _
                                        & ")]" _
                                        & vbCrLf)
                                        
                    '重组变量
                    strParameter = strVariableName(0) _
                                    & " " _
                                    & strVariableName(1) _
                                    & "[] " _
                                    & strVariableName(4)
                                    
                    '叠加
                    strParameterList = strParameterList _
                                        & strParameter _
                                        & vbCrLf
               
                Case isCsharp20
                
                    '分解变量
                    strVariableName = Split(strParameter, " ")
                    
                    '处理string 到char (不区大小写的比较)
                    If StrComp(strVariableName(1), "string", vbTextCompare) = False Then
                        strVariableName(1) = "char"
                    End If
                    
                    '重组
                    strVariableName(4) = Mid$(strVariableName(4), 1, Len(strVariableName(4)) - 1)
                    strParameterList = strParameterList _
                                        & (strVariableName(0) _
                                        & " unsafe fixed " _
                                        & strVariableName(1) _
                                        & " " _
                                        & strVariableName(4) _
                                        & "[" _
                                        & strVariableName(3)) _
                                        & "];" _
                                        & vbCrLf
                    
                Case isE
                
            End Select
            
        End If
        
        '如果结构体中无( 也无 * 则原样叠加
        '如果两者都有则是定长/数组，vb.net cshap 不支持定长数组
        If intPos1 = 0 And intPos3 = 0 Then
            strParameterList = strParameterList & strParameter & vbCrLf
        End If

    Next I
    
    '如果有需要初始化的变量则添加初始化的前后缀
    If Len(strInitialize) <> 0 Then
        strInitialize = vbCrLf _
                        & vbTab _
                        & "Public Sub Initialize()" _
                        & vbCrLf _
                        & strInitialize _
                        & vbTab _
                        & "End Sub" _
                        & vbCrLf _
                        & vbCrLf
    End If
    
'    '有常数后面加一个回车
'    If len(strConstList) <> 0 Then
'        strConstList = strConstList '& vbCrLf
'    End If
    
    DistillTypeConst = strConstList _
                    & strTypeText(0) _
                    & vbCrLf _
                    & strParameterList _
                    & strInitialize _
                    & strTypeText(UBound(strTypeText))

    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 7, Err.Description, Err.Number

End Function
'得到类型常数
Private Function GetType(TypeText As String, Area As String) As String

    On Error GoTo ON_ERROR
    
    Dim strTypeList As String

    '得到类型中的类型列表
    Dim colTypeList As Collection

    '得到类型体中的类型名
    Set colTypeList = DistillTypeType(TypeText, Area)

    '读取所有类型的类型体
    strTypeList = GetAllType(colTypeList, Area)

    '返回类型中的类型与常数
    GetType = strTypeList

    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 6, Err.Description, Err.Number

End Function
'得到常数中常数
Private Function GetConstConst(ConstText As String, Area As String) As String
    
    On Error GoTo ON_ERROR
    
    Dim strConstList As String
    
    '得到常数中的常数
    strConstList = GetConst(Area, ConstText)
    
    GetConstConst = strConstList
    
    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 5, Err.Description, Err.Number

End Function
'////////////////////////////////////////////////////////////////////////////////
'处理字符串                      '处理字符是什么范围的声明   要处理的文本
Public Function DisposeCharacter(Area As DeclareArea, Text As String, Explain As String) As String

    On Error GoTo ON_ERROR
            
    '处理的文本
    Dim strText As String
    strText = Text
    
    '得到声明范围(公有/私有)
    Dim strDeclareArea As String
    strDeclareArea = IIf(Area = isPrivate, "private ", "public ")
    
    '当前处理的是什么类型
    Select Case wtCurrentlyDisposeItemType
        Case isFunction
            '处理的函数
            '***********************************************************
            
            '是否自动添加备注
            If blnAddExplain = False Then
                Explain = ""
            End If
            
            strText = DisposeFunction(strDeclareArea, strText, Explain)
        Case isType
            '处理类型
            '***********************************************************
            strText = DisposeType(strDeclareArea, strText)
        Case isConst
            '处理常数
            '***********************************************************
            strText = DisposeConst(strDeclareArea, strText)
    End Select
    
    '返回处理结果
    DisposeCharacter = strText
    
    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 4, Err.Description, Err.Number
    
End Function

Private Function DisposeFunction(strDeclareArea As String, _
        Text As String, _
        Explain As String) As String

    On Error GoTo ON_ERROR

    Dim strText As String
    strText = Text
    
    '保存函数中类型
    Dim strSaveType As String
    
    '自动添加函数中类型
    If blnAddFunctionType Then
        strSaveType = GetFunctionType(strText, strDeclareArea)
    End If
    
    '处理Any类型
    strText = clsDisposeAnyType.DisposeAnyType(strText, wlCurrentlyItemConvertWhatLanguage)
    
    '改变关键字
    Select Case wlCurrentlyItemConvertWhatLanguage
        Case isvb
        Case isVbNetClassical, isVbNetDllImport: strText = ChangeKeywords.ChangeVBKeywordsToVbNet(strText)
        Case isCsharp1x, isCsharp20: strText = ChangeKeywords.ChangeVBKeywordsToCSharp(strText)
        Case isE: strText = ChangeKeywords.ChangeVBKeywordsToE(strText)
    End Select
    
    '当前处理项转换为什么
    Select Case wlCurrentlyItemConvertWhatLanguage
        Case isvb: strText = strDeclareArea & strText
        Case isVbNetClassical: strText = clsConvertFunction.VbFunctionToVbNetFunction(strText, strDeclareArea)
        Case isVbNetDllImport '传递参数时传递属性设置
            strText = clsConvertFunction.VbFunctionToVbNetFunction2(strText, _
                strDeclareArea, _
                blnSetLastError, _
                csDICharSet, _
                blnExactSpelling, _
                ccCallingConvention, _
                blnAddSetLastError, _
                blnAddDICharSet, _
                blnAddExactSpelling, _
                blnAddCallingConvention, _
                blnRemarkSetLastError, _
                blnRemarkDICharSet, _
                blnRemarkExactSpelling, _
                blnRemarkCallingConvention)
                
        Case isCsharp1x, isCsharp20 '传递参数时传递属性设置
            strText = clsConvertFunction.VbFunctionToCSharpFunction(strText, _
                strDeclareArea, _
                blnSetLastError, _
                csDICharSet, _
                blnExactSpelling, _
                ccCallingConvention, _
                blnAddSetLastError, _
                blnAddDICharSet, _
                blnAddExactSpelling, _
                blnAddCallingConvention, _
                blnRemarkSetLastError, _
                blnRemarkDICharSet, _
                blnRemarkExactSpelling, _
                blnRemarkCallingConvention)
                
        Case isE: strText = clsConvertFunction.VbFunctionToEFunction(strText, strDeclareArea, Explain)
        
    End Select
    
    '整理代码为真则根据不同的语言进行代码整理
    If blnAutoTrimCode Then

        '当前处理项转换为什么
        Select Case wlCurrentlyItemConvertWhatLanguage
            Case isvb: strText = clsFormatAPIDeclare.VBAndVBNetTrimCode(strText, strDeclareArea)
            Case isVbNetClassical: strText = clsFormatAPIDeclare.VBAndVBNetTrimCode(strText, strDeclareArea)
            Case isVbNetDllImport: strText = clsFormatAPIDeclare.VBAndVBNetTrimCode2(strText, strDeclareArea)
            Case isCsharp1x, isCsharp20: strText = clsFormatAPIDeclare.CSharpTrimCode(strText, strDeclareArea)
            Case isE:
        End Select
    
    End If
    
    '有备注则  添加注释前的 ' 或 //
    If Len(Explain) <> 0 Then
                
        '处理注释换行问题
        Dim strTempText() As String
        strTempText = Split(Explain, vbCrLf)
        
        Select Case wlCurrentlyItemConvertWhatLanguage
            Case isvb, isVbNetClassical, isVbNetDllImport
                
                'vb6的注释可以是多行的，要在行尾加: 空格+下划线+回车换行符
                'vb.net的注释与vb6不同，它必需在注释的每行前加'
                
                '<> 0 就是有回车符
                
                If wlCurrentlyItemConvertWhatLanguage = isvb Then
                    If UBound(strTempText) <> 0 Then
                        
                        If nsVB6NoteStyle = style1 Then
                            Explain = Join(strTempText, " " & "_" & vbCrLf)
                        Else
                            Explain = Join(strTempText, vbCrLf & "'")
                        End If
                        
                    End If
                Else
                    If UBound(strTempText) <> 0 Then
                        Explain = Join(strTempText, vbCrLf & "'")
                    End If
                End If
        
                Explain = "'" & Explain & vbCrLf
                
            Case isCsharp1x, isCsharp20
                
                '无回车换行符用//注释一行
                'If UBound(strTempText) = 0 Then
                '    Explain = "// " & Explain & vbCrLf
                'Else
                '注释多行
                    'MsgBox nsCSharpNoteStyle
                    Select Case nsCSharpNoteStyle
                        Case style1
                        '//_
                            Explain = Join(strTempText, vbCrLf & "//")
                            Explain = "// " & Explain & vbCrLf
                        Case style2
                        '//
                            Explain = Join(strTempText, vbCrLf & "//")
                            Explain = "//" & Explain & vbCrLf
                        Case style3
                        '/*    */
                            'Explain = Join(strTempText, vbCrLf & " *")
                            Explain = "/*" & Explain & "*/" & vbCrLf
                        Case style4
                        '  /**
                        '   *
                        '   **/
                            Explain = Join(strTempText, vbCrLf & " *")
                            Explain = "/**" & vbCrLf & " *" & Explain & vbCrLf & " **/" & vbCrLf
                    End Select
                    
                'End If
                
            Case isE: Explain = ""
        End Select
    End If
    
    '类型/常数 _
     函数说明 _
     函数
    
    DisposeFunction = strSaveType _
                        & Explain _
                        & strText

    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 3, Err.Description, Err.Number
    
End Function
'处理类型
Private Function DisposeType(strDeclareArea As String, Text As String) As String
    
    On Error GoTo ON_ERROR

    Dim strText As String
    strText = Text

    '保存函数中类型
    Dim strSaveTypeConst As String
    
    '自动添加函数中类型
    If blnAddTypeType Then
        strSaveTypeConst = GetType(strText, strDeclareArea)
    End If

    '改变关键字
    Select Case wlCurrentlyItemConvertWhatLanguage
        Case isvb
        Case isVbNetClassical, isVbNetDllImport: strText = ChangeKeywords.ChangeVBKeywordsToVbNet(strText)
        Case isCsharp1x, isCsharp20: strText = ChangeKeywords.ChangeVBKeywordsToCSharp(strText)
        Case isE: strText = ChangeKeywords.ChangeVBKeywordsToE(strText)
    End Select

    '当前处理项转换为什么
    Select Case wlCurrentlyItemConvertWhatLanguage
        Case isvb: strText = clsConvertType.VbTypeToVbType(strText, strDeclareArea)
        Case isVbNetClassical, isVbNetDllImport '传递StructLayout设置
            strText = clsConvertType.VbTypeToVbNetType(strText, _
                strDeclareArea, _
                blnVBnetStructureAddClass, _
                csSLCharSet, _
                lkLayoutKind, _
                btePack, _
                blnAddSLCharSet, _
                blnAddLayoutKind, _
                blnAddPack, _
                blnAddSize, _
                blnRemarkSLCharSet, _
                blnRemarkLayoutKind, _
                blnRemarkPack, _
                blnRemarkSize)
                
        Case isCsharp1x, isCsharp20 '传递StructLayout设置
            strText = clsConvertType.VbTypeToCSharpType(strText, _
                strDeclareArea, _
                blnCSharpStructureAddClass, _
                psParenthesesStyle, _
                csSLCharSet, _
                lkLayoutKind, _
                btePack, _
                blnAddSLCharSet, _
                blnAddLayoutKind, _
                blnAddPack, _
                blnAddSize, _
                blnRemarkSLCharSet, _
                blnRemarkLayoutKind, _
                blnRemarkPack, _
                blnRemarkSize)
            
            
        Case isE: strText = clsConvertType.VbTypeToEType(strText, strDeclareArea)
    End Select

    '处理类型中的常数(1、自动添加常数，及常数中的常数。2、添加一些常数修饰符。)
    If blnAddTypeConst Then
        strText = DistillTypeConst(strText, strDeclareArea)
    End If

    '类型相关类型与常数 + 类型
    DisposeType = strSaveTypeConst _
                    & strText
    
    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 2, Err.Description, Err.Number
    
End Function
'处理常量
Private Function DisposeConst(strDeclareArea As String, Text As String) As String

    On Error GoTo ON_ERROR

    Dim strText As String
    strText = Text
    
    '保存函数中类型
    Dim strSaveConstConst As String
    
    '自动添加函数中类型
    If blnAddConstConst Then
        strSaveConstConst = GetConstConst(strText, strDeclareArea)
    End If
    
    '当前处理项转换为什么
    Select Case wlCurrentlyItemConvertWhatLanguage
        Case isvb
            
            '在vb6中显示声明常数吗?
            If blnVBShowDeclareConst Then
                strText = clsConvertConst.VBConstToVBConst(strText, strDeclareArea) 'OK
            Else
                strText = strDeclareArea & strText
            End If
            
        Case isVbNetClassical, isVbNetDllImport
        
            '在VbNet中显示声明常数吗?
            If blnVBNetShowDeclareConst Then
                 strText = clsConvertConst.VbConstToVBNetConst(strText, strDeclareArea) 'OK
            Else
                strText = strDeclareArea & strText
            End If
            
        Case isCsharp1x, isCsharp20: strText = clsConvertConst.VbConstToCSharpConst(strText, strDeclareArea)
        Case isE: strText = clsConvertConst.VbConstToEConst(strText, strDeclareArea)
    End Select

    DisposeConst = strSaveConstConst _
                    & strText
    
    
    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 1, Err.Description, Err.Number
    
End Function

'////////////////////////////////////////////////////////////////////////////////
Private Sub Class_Initialize()
    
    '初始化转换函数
    Set clsConvertFunction = New clsDisposeFunction
    
    '初始化转换类型
    Set clsConvertType = New clsDisposeType
    
    '初始化转换常数
    Set clsConvertConst = New clsDisposeConst
    
    '初始化处理Any类型类
    Set clsDisposeAnyType = New clsDisposeAny
        
    '改变关键字
    Set ChangeKeywords = New clsChangeKeywords

End Sub

Private Sub Class_Terminate()
    
    '销毁格式化API声明
    Set clsFormatAPIDeclare = Nothing
    
    '销毁转换函数
    Set clsConvertFunction = Nothing
    
    '销毁转换类型
    Set clsConvertType = Nothing
    
    '销毁转换常数
    Set clsConvertConst = Nothing
    
    '销毁处理Any类型类
    Set clsDisposeAnyType = Nothing
    
    '销毁关键字处理类
    Set ChangeKeywords = Nothing
    
End Sub
'////////////////////////////////////////////////////////////////////////////////
'当前处理项类型
Public Property Get CurrentlyDisposeItemType() As WhatType
    CurrentlyDisposeItemType = wtCurrentlyDisposeItemType
End Property
Public Property Let CurrentlyDisposeItemType(Value As WhatType)
    wtCurrentlyDisposeItemType = Value
End Property
'当前处理项所在转换成的语言
'---------------------------------------------
Public Property Get CurrentlyDisposeItemConvert() As WhatLanguage
    CurrentlyDisposeItemConvert = wlCurrentlyItemConvertWhatLanguage
End Property
Public Property Let CurrentlyDisposeItemConvert(Value As WhatLanguage)
    wlCurrentlyItemConvertWhatLanguage = Value
End Property
'=============================================================
'添加函数中的类型
Public Property Get AddFunctionType() As Boolean
    AddFunctionType = blnAddFunctionType
End Property
Public Property Let AddFunctionType(Value As Boolean)
    blnAddFunctionType = Value
End Property
'---------------------------------------------
'添加类型中的类型
Public Property Get AddTypeType() As Boolean
    AddTypeType = blnAddTypeType
End Property
Public Property Let AddTypeType(Value As Boolean)
    blnAddTypeType = Value
End Property
'---------------------------------------------
'添加类型中的常数
Public Property Get AddTypeConst() As Boolean
    AddTypeConst = blnAddTypeConst
End Property
Public Property Let AddTypeConst(Value As Boolean)
    blnAddTypeConst = Value
End Property
'---------------------------------------------
'添加常数中的常数
Public Property Get AddConstConst() As Boolean
    AddConstConst = blnAddConstConst
End Property
Public Property Let AddConstConst(Value As Boolean)
    blnAddConstConst = Value
End Property
'=============================================================
'VB.net结构体添加为类
Public Property Get VBnetStructureAddClass() As Boolean
    VBnetStructureAddClass = blnVBnetStructureAddClass
End Property
Public Property Let VBnetStructureAddClass(Value As Boolean)
    blnVBnetStructureAddClass = Value
End Property
'C#结构体添加为类
Public Property Get CSharpStructureAddClass() As Boolean
    CSharpStructureAddClass = blnCSharpStructureAddClass
End Property
Public Property Let CSharpStructureAddClass(Value As Boolean)
    blnCSharpStructureAddClass = Value
End Property
'=============================================================
'自动添加注释
Public Property Get AddExplain() As Boolean
    AddExplain = blnAddExplain
End Property
Public Property Let AddExplain(Value As Boolean)
    blnAddExplain = Value
End Property
'=============================================================
'是否整理代码
Public Property Get AutoTrimCode() As Boolean
    AutoTrimCode = blnAutoTrimCode
End Property
Public Property Let AutoTrimCode(Value As Boolean)

    If Value Then
        Set clsFormatAPIDeclare = New clsTrimFunction
    Else
        Set clsFormatAPIDeclare = Nothing
    End If

    blnAutoTrimCode = Value
    
End Property
'=============================================================
'C#注释样式
Public Property Get CSharpNoteStyle() As NoteStyle
    CSharpNoteStyle = nsCSharpNoteStyle
End Property
Public Property Let CSharpNoteStyle(Value As NoteStyle)
    nsCSharpNoteStyle = Value
End Property
'=============================================================
'VB6注释样式
Public Property Get VB6NoteStyle() As NoteStyle
    VB6NoteStyle = nsVB6NoteStyle
End Property
Public Property Let VB6NoteStyle(Value As NoteStyle)
    nsVB6NoteStyle = Value
End Property
'=============================================================
'显示声明VB6常数
Public Property Get VBShowDeclareConst() As Boolean
    VBShowDeclareConst = blnVBShowDeclareConst
End Property
Public Property Let VBShowDeclareConst(Value As Boolean)
    blnVBShowDeclareConst = Value
End Property
'=============================================================
'显示声明VBnet常数
Public Property Get VBNetShowDeclareConst() As Boolean
    VBNetShowDeclareConst = blnVBNetShowDeclareConst
End Property
Public Property Let VBNetShowDeclareConst(Value As Boolean)
    blnVBNetShowDeclareConst = Value
End Property


