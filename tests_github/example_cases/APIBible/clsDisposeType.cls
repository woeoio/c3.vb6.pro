VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsDisposeType"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'VB类型 ---> VB类型
Public Function VbTypeToVbType(Text As String, Area As String) As String
    
    On Error GoTo ON_ERROR
    
    Dim strText As String
    strText = Text
    
    '---------------------------------------------------------------
    '找 Type关键字
    Dim intTypePos As Integer
    intTypePos = InStr(1, strText, "Type ", vbTextCompare)
    If intTypePos = 0 Then Exit Function
    
    '找回车换行符
    Dim intEnterPos As Integer
    intTypePos = intTypePos + 5
    intEnterPos = InStr(intTypePos, strText, vbCrLf)
    If intEnterPos = 0 Then Exit Function
    
    '取得类型名
    Dim strTypeName As String
    strTypeName = Mid$(strText, intTypePos, intEnterPos - intTypePos)
    
    Dim strReturnValue As String
    Dim strParameter As String
    Dim strType As String
    
    '保存找到的回车符与'的位置
    Dim intEnter As Integer
    Dim intSingle As Integer
    
    Dim intPos1 As Integer
    Dim intPos2 As Integer
    
    '保存注释
    Dim strRemark As String
    
    intPos1 = 1
    
    '如:ABC as Integer
    
    Do
        '先返回As的位置
        intPos1 = InStr(intPos1, strText, " As ", vbTextCompare)
        
        '如果未找到则退出循环
        If intPos1 = 0 Then Exit Do
        
        'ABC |as Integer  从|处开始向前找Tab
        
        '从后向前找Tab
        intPos2 = InStrRev(strText, vbTab, intPos1)
        
        '找到Tab后得到名字
        strParameter = Mid$(strText, intPos2 + 1, intPos1 - intPos2 - 1)
        
        '想办法得到类型----------------------------------------------
        
        '从As_后开始查找 回车符
        intEnter = InStr(intPos1, strText, vbCrLf)
       
        '得到类型
        intPos1 = intPos1 + 4
        strType = Mid$(strText, intPos1, intEnter - intPos1)
                
        '过滤注释
        intSingle = InStr(1, strType, "'")
        
        '找到单引号,则得到注释
        If intSingle = 0 Then
            strRemark = ""
        Else
            
            '得到备注
            strRemark = Mid$(strType, intSingle + 1)
            strRemark = " '" & Trim$(strRemark)
            
            '得到类型
            strType = Mid$(strType, 1, intSingle - 1)
            
            '去掉首尾空格
            strType = Trim$(strType)
            
        End If

                
        '累加取得的结果
        strReturnValue = strReturnValue _
                        & (vbTab _
                        & strParameter _
                        & " As " _
                        & strType _
                        & strRemark _
                        & vbCrLf)
        
    Loop While True
    

    VbTypeToVbType = Area _
                    & "Type " _
                    & strTypeName _
                    & vbCrLf _
                    & strReturnValue _
                    & "End Type"
    

    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 16, Err.Description, Err.Number
    
End Function

'VB类型 ---> VB.net类型
Public Function VbTypeToVbNetType(Text As String, _
    Area As String, _
    StructureAddClass As Boolean, _
    csSLCharSet As CharSet, _
    lkLayoutKind As LayoutKind, _
    btePack As Byte, _
    blnAddSLCharSet As Boolean, _
    blnAddLayoutKind As Boolean, _
    blnAddPack As Boolean, _
    blnAddSize As Boolean, _
    blnRemarkSLCharSet As Boolean, _
    blnRemarkLayoutKind As Boolean, _
    blnRemarkPack As Boolean, _
    blnRemarkSize As Boolean) As String
    
    On Error GoTo ON_ERROR
    
    Dim strText As String
    strText = Text
    
    '---------------------------------------------------------------
    '找 Type关键字
    Dim intTypePos As Integer
    intTypePos = InStr(1, strText, "Type ", vbTextCompare)
    If intTypePos = 0 Then Exit Function
    
    '找回车换行符
    Dim intEnterPos As Integer
    intTypePos = intTypePos + 5
    intEnterPos = InStr(intTypePos, strText, vbCrLf)
    If intEnterPos = 0 Then Exit Function
    
    '取得类型名
    Dim strTypeName As String
    strTypeName = Mid$(strText, intTypePos, intEnterPos - intTypePos)
    
    Dim strReturnValue As String
    Dim strParameter As String
    Dim strType As String
    
    '保存找到的回车符与'的位置
    Dim intEnter As Integer
    Dim intSingle As Integer
    
    Dim intPos1 As Integer
    Dim intPos2 As Integer
    
    '保存注释
    Dim strRemark As String
    
    intPos1 = 1
    
    '如:ABC as Integer
    
    Do
        '先返回As的位置
        intPos1 = InStr(intPos1, strText, " As ", vbTextCompare)
        
        '如果未找到则退出循环
        If intPos1 = 0 Then Exit Do
        
        'ABC |as Integer  从|处开始向前找Tab
        
        '从后向前找Tab
        intPos2 = InStrRev(strText, vbTab, intPos1)
        
        '找到Tab后得到名字
        strParameter = Mid$(strText, intPos2 + 1, intPos1 - intPos2 - 1)
        
        '想办法得到类型----------------------------------------------
        
        '从As_后开始查找 回车符
        intEnter = InStr(intPos1, strText, vbCrLf)
       
        '得到类型
        intPos1 = intPos1 + 4
        strType = Mid$(strText, intPos1, intEnter - intPos1)
                
        '过滤注释
        intSingle = InStr(1, strType, "'")
        
        '找到单引号,则得到注释
        If intSingle = 0 Then
            strRemark = ""
        Else
            
            '得到备注
            strRemark = Mid$(strType, intSingle + 1)
            strRemark = " '" & Trim$(strRemark)
            
            '得到类型
            strType = Mid$(strType, 1, intSingle - 1)
            
            '去掉首尾空格
            strType = Trim$(strType)
            
        End If
        
                
        '累加取得的结果
        strReturnValue = strReturnValue _
                        & (vbTab _
                        & "public " _
                        & strParameter _
                        & " As " _
                        & strType _
                        & strRemark _
                        & vbCrLf)
        
    Loop While True

    '是添加为结构体还是类
    Dim strIsStructureClass As String
    
    If StructureAddClass Then
        strIsStructureClass = "Class"
    Else
        strIsStructureClass = "Structure"
    End If
    
    '保存全部结果
    Dim strAllText As String
    '-----------------------------------------------
    Dim strLayoutKind  As String
    If blnAddLayoutKind Then
        Select Case lkLayoutKind
            Case lkAuto: strLayoutKind = "Auto"
            Case lkExplicit: strLayoutKind = "Explicit"
            Case lkSequential: strLayoutKind = "Sequential"
        End Select

        strLayoutKind = "LayoutKind." & strLayoutKind

        strAllText = strAllText & strLayoutKind

    End If
    
    '-----------------------------------------------
    Dim strCharSet As String
    If blnAddSLCharSet Then
        
        Select Case csSLCharSet
            Case csAuto: strCharSet = "Auto"
            Case csUnicode: strCharSet = "Unicode"
            Case csAnsi: strCharSet = "Ansi"
        End Select
        
        strCharSet = ", CharSet := CharSet." & strCharSet
        
        strAllText = strAllText & strCharSet
    
    End If

    'LayoutKind 设置为 "Explicit"　类型中每个变量前加FieldOffset特性
    If strLayoutKind = "LayoutKind.Explicit" Then
                        
        Dim strVariableArray() As String
        strVariableArray = Split(strReturnValue, vbTab)
        Dim J As Long
        For J = 1 To UBound(strVariableArray)
            strVariableArray(J) = "<FieldOffset(" & CStr(J - 1) & ")>" & strVariableArray(J)
        Next J
        strReturnValue = Join(strVariableArray, vbTab)
        
    End If
    
    VbTypeToVbNetType = "<StructLayout(" _
                        & strAllText _
                        & ")> _" _
                        & vbCrLf _
                        & Area _
                        & strIsStructureClass _
                        & " " _
                        & strTypeName _
                        & vbCrLf _
                        & strReturnValue _
                        & "End " _
                        & strIsStructureClass
    
    Exit Function
    
ON_ERROR:
    '错误信息
    ConvertError 17, Err.Description, Err.Number
    
End Function

'VB类型 ---> C#类型
Public Function VbTypeToCSharpType(Text As String, _
    Area As String, _
    StructureAddClass As Boolean, _
    psParenthesesStyle As ParenthesesStyle, _
    csSLCharSet As CharSet, _
    lkLayoutKind As LayoutKind, _
    btePack As Byte, _
    blnAddSLCharSet As Boolean, _
    blnAddLayoutKind As Boolean, _
    blnAddPack As Boolean, _
    blnAddSize As Boolean, _
    blnRemarkSLCharSet As Boolean, _
    blnRemarkLayoutKind As Boolean, _
    blnRemarkPack As Boolean, _
    blnRemarkSize As Boolean) As String

   
    On Error GoTo ON_ERROR
   
    Dim strText As String
    strText = Text
    
    '---------------------------------------------------------------
    '找 Type关键字
    Dim intTypePos As Integer
    intTypePos = InStr(1, strText, "Type ", vbTextCompare)
    If intTypePos = 0 Then Exit Function
    
    '找回车换行符
    Dim intEnterPos As Integer
    intTypePos = intTypePos + 5
    intEnterPos = InStr(intTypePos, strText, vbCrLf)
    If intEnterPos = 0 Then Exit Function
    
    '取得类型名
    Dim strTypeName As String
    strTypeName = Mid$(strText, intTypePos, intEnterPos - intTypePos)
    
    Dim strReturnValue As String
    Dim strParameter As String
    Dim strType As String
    
    '保存找到的回车符与'的位置
    Dim intEnter As Integer
    Dim intSingle As Integer
    
    Dim intPos1 As Integer
    Dim intPos2 As Integer
    
    '保存注释
    Dim strRemark As String
    
    intPos1 = 1
    
    '如:ABC as Integer
    
    Do
        '先返回As的位置
        intPos1 = InStr(intPos1, strText, " As ", vbTextCompare)
        
        '如果未找到则退出循环
        If intPos1 = 0 Then Exit Do
        
        'ABC |as Integer  从|处开始向前找Tab
        
        '从后向前找Tab
        intPos2 = InStrRev(strText, vbTab, intPos1)
        
        '找到Tab后得到名字
        strParameter = Mid$(strText, intPos2 + 1, intPos1 - intPos2 - 1)
        
        '想办法得到类型----------------------------------------------
        
        '从As_后开始查找 回车符
        intEnter = InStr(intPos1, strText, vbCrLf)
       
        '得到类型
        intPos1 = intPos1 + 4
        strType = Mid$(strText, intPos1, intEnter - intPos1)
                
        '过滤注释
        intSingle = InStr(1, strType, "'")
        
        '找到单引号,则得到注释
        If intSingle = 0 Then
            strRemark = ""
        Else
            
            '得到备注
            strRemark = Mid$(strType, intSingle + 1)
            strRemark = "//" & Trim$(strRemark)
            
            '得到类型
            strType = Mid$(strType, 1, intSingle - 1)
            
            '去掉首尾空格
            strType = Trim$(strType)
            
        End If
                
        '累加取得的结果
        strReturnValue = strReturnValue _
                        & (vbTab _
                        & "public " _
                        & strType _
                        & " " _
                        & strParameter _
                        & ";" _
                        & strRemark _
                        & vbCrLf)
        
    Loop While True

    '是添加为结构体还是类
    Dim strIsStructureClass As String
    
    If StructureAddClass Then
        strIsStructureClass = "class "
    Else
        strIsStructureClass = "struct "
    End If
    
    '保存全部结果
    Dim strAllText As String
    '-----------------------------------------------
    Dim strLayoutKind  As String
    If blnAddLayoutKind Then
        Select Case lkLayoutKind
            Case lkAuto: strLayoutKind = "Auto"
            Case lkExplicit: strLayoutKind = "Explicit"
            Case lkSequential: strLayoutKind = "Sequential"
        End Select

        strLayoutKind = "LayoutKind." & strLayoutKind

        strAllText = strAllText & strLayoutKind

    End If
    
    '-----------------------------------------------
    Dim strCharSet As String
    If blnAddSLCharSet Then
        
        Select Case csSLCharSet
            Case csAuto: strCharSet = "Auto"
            Case csUnicode: strCharSet = "Unicode"
            Case csAnsi: strCharSet = "Ansi"
        End Select
        
        strCharSet = ", CharSet = CharSet." & strCharSet
        
        If blnRemarkSLCharSet Then
            strCharSet = "/*" & strCharSet & "*/"
        End If
        
        strAllText = strAllText & strCharSet
    
    End If

    Dim strParentheses As String
    
    '花括号样式
    Select Case psParenthesesStyle
        Case psParenthesesStyle1
        
            strParentheses = vbCrLf _
                        & "{" _
                        & vbCrLf _
                        & strReturnValue _
                        & "}"
                        
        Case psParenthesesStyle2
        
            strParentheses = "{" _
                        & vbCrLf _
                        & strReturnValue _
                        & "}"
                        
        Case psParenthesesStyle3
        
            strParentheses = vbCrLf _
                        & vbTab _
                        & "{" _
                        & vbCrLf _
                        & strReturnValue _
                        & vbTab _
                        & "}"
    End Select


    'LayoutKind 设置为 "Explicit"　类型中每个变量前加FieldOffset特性
    If strLayoutKind = "LayoutKind.Explicit" Then

        Dim strVariableArray() As String
        strVariableArray = Split(strParentheses, vbTab)
        Dim J As Long
        For J = 1 To UBound(strVariableArray)
            strVariableArray(J) = "[FieldOffset(" & CStr(J - 1) & ")]" & strVariableArray(J)
        Next J
        strParentheses = Join(strVariableArray, vbTab)
        
    End If

    VbTypeToCSharpType = "[StructLayout(" _
                        & strAllText _
                        & ")]" _
                        & vbCrLf _
                        & Area _
                        & strIsStructureClass _
                        & strTypeName _
                        & strParentheses
    
    Exit Function
    
ON_ERROR:
    '错误信息
    ConvertError 18, Err.Description, Err.Number
    
End Function
'VB类型 ---> 易语言类型
Public Function VbTypeToEType(Text As String, Area As String) As String
    
    On Error GoTo ON_ERROR
    
    Dim strText As String
    strText = Text
    
    '是私有还是公有
    Dim strIsPrivatePublic As String
    strIsPrivatePublic = IIf(StrComp(Area, "private ") = 0, "", ", 公开")
    
    '找 Type关键字
    Dim intTypePos As Integer
    intTypePos = InStr(1, strText, "Type ", vbTextCompare)
    If intTypePos = 0 Then Exit Function
    
    '找回车换行符
    Dim intEnterPos As Integer
    intTypePos = intTypePos + 5
    intEnterPos = InStr(intTypePos, strText, vbCrLf)
    If intEnterPos = 0 Then Exit Function
    
    '取得类型名
    Dim strTypeName As String
    strTypeName = Mid$(strText, intTypePos, intEnterPos - intTypePos)

    Dim strReturnValue As String
    Dim strParameter As String
    Dim strType As String
    
    '保存找到的回车符与'的位置
    Dim intEnter As Integer
    Dim intSingle As Integer
    
    Dim intPos1 As Integer
    Dim intPos2 As Integer
    
    '处理数组需要---------------------
    '保存数组
    Dim strArray As String
    
    Dim intPos3 As Integer
    Dim intPos4 As Integer
    '处理数组需要---------------------
    
    '保存注释
    Dim strRemark As String
    
    intPos1 = 1
    
    '如:ABC as Integer
    
    Do
        '先返回As的位置
        intPos1 = InStr(intPos1, strText, " As ", vbTextCompare)
        
        '如果未找到则退出循环
        If intPos1 = 0 Then Exit Do
        
        'ABC |as Integer  从|处开始向前找Tab
        
        '从后向前找Tab
        intPos2 = InStrRev(strText, vbTab, intPos1)
        
        '找到Tab后得到名字
        strParameter = Mid$(strText, intPos2 + 1, intPos1 - intPos2 - 1)
        
        '想办法得到类型----------------------------------------------
        
        '从As_后开始查找 回车符
        intEnter = InStr(intPos1, strText, vbCrLf)
       
        '得到类型
        intPos1 = intPos1 + 4
        strType = Mid$(strText, intPos1, intEnter - intPos1)
                
        '过滤注释
        intSingle = InStr(1, strType, "'")
        
        '找到单引号,则得到注释
        If intSingle = 0 Then
            strRemark = ""
        Else
            
            '得到备注
            strRemark = Mid$(strType, intSingle + 1)
            strRemark = ", " & Trim$(strRemark)
            
            '得到类型
            strType = Mid$(strType, 1, intSingle - 1)
            
            '去掉首尾空格
            strType = Trim$(strType)
            
        End If
        
        '---------------------------------
        '处理数组
        
        '变量中是否有(
        intPos3 = InStr(1, strParameter, "(")
        
        '无括号
        If intPos3 = 0 Then
        
            '类型中是否有*
            intPos3 = InStr(1, strType, "*")
    
            '变量中无(
            '类型中也无*
            If intPos3 = 0 Then
                
                strArray = ""
                
                '有备注则加上",,"
                If Len(strRemark) <> 0 Then
                    strRemark = ",," & strRemark
                End If
                
            Else
            '类型中有*
            
                '得到类型中的数组
                Dim strSaveTypeArrat As String
                strSaveTypeArrat = Mid$(strType, intPos3 + 1)
                
                '去掉空格
                strSaveTypeArrat = Trim$(strSaveTypeArrat)
                
                '全部是数字
                If AllNumber(strSaveTypeArrat) Then
                    '得到的是数字，不是常量名，直接用数字
                    strArray = strSaveTypeArrat
                Else
                    '查找常量得到返回值给strArray
                    strArray = ConstReturnValue(strSaveTypeArrat)
                End If
                
                strArray = ",," & Chr$(34) & strArray & Chr$(34)
                
                '重新得到去掉数组的变量类型
                strType = Mid$(strType, 1, intPos3 - 1)
                
                '去掉空格
                strType = Trim$(strType)
            
            End If
            
        Else
        '有括号
            intPos4 = InStr(intPos3, strParameter, ")")
            If intPos3 < intPos4 Then
                intPos3 = intPos3 + 1
                
                '得到常量值
                Dim strSaveConstValue As String
                strSaveConstValue = Mid$(strParameter, intPos3, intPos4 - intPos3)
                
                '-------------------------------------------------------------------------
                            
                '处理括号中有 to 情况  Dim Abc(0 to 5) As String
                If InStr(1, strSaveConstValue, " to ", vbTextCompare) <> 0 Then
                    '有 to 怎么处理
                   
                    '保存 to 前后的数字
                    Dim lngToForwardNumber As Long
                    Dim lngToBackNumber As Long
                    
                    '保存空字符位置
                    Dim lngSpacePos As Long
                    
                    '得到第一个空格位置 0_to 5
                    lngSpacePos = InStr(1, strSaveConstValue, " ")
                    lngToForwardNumber = CLng(Left$(strSaveConstValue, lngSpacePos - 1))
                    
                    '得到第二个空格位置 0 to_5
                    lngSpacePos = InStr(lngSpacePos + 1, strSaveConstValue, " ")
                    lngToBackNumber = CLng(Mid$(strSaveConstValue, lngSpacePos + 1))
            
                    'MsgBox "|" & lngToForwardNumber & "|" & lngToBackNumber & "|"
                    
                    'to前一个数字减后一个数字，得到数组大小，直接使用大小
                    strSaveConstValue = CStr(lngToBackNumber - lngToForwardNumber)
                    
                End If
                
                '-------------------------------------------------------------------------
                
                '全部是数字
                If AllNumber(strSaveConstValue) Then
                    '得到的是数字，不是常量名，直接用数字
                    strArray = strSaveConstValue
                Else
                    '查找常量得到返回值给strArray
                    strArray = ConstReturnValue(strSaveConstValue)
                End If
                
                strArray = ",," & Chr$(34) & strArray & Chr$(34)
                
                '重新得到去掉数组的变量名
                strParameter = Mid$(strParameter, 1, intPos3 - 2)

            End If
        End If
        
        '---------------------------------
                
        '累加取得的结果
        strReturnValue = strReturnValue _
                        & (String$(4, " ") _
                        & ".成员 " _
                        & strParameter _
                        & ", " _
                        & strType _
                        & strArray _
                        & strRemark _
                        & vbCrLf)
        
    Loop While True

    VbTypeToEType = ".版本 2 " _
                    & vbCrLf _
                    & vbCrLf _
                    & ".数据类型 " _
                    & strTypeName _
                    & strIsPrivatePublic _
                    & vbCrLf _
                    & strReturnValue


    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 19, Err.Description, Err.Number
    
End Function


