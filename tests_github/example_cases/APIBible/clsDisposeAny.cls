VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsDisposeAny"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const ANY_TYPE_CONVERT_PROMPT = "此函数中包含一个 Any 类型, 你必需根据你的需要" & vbCrLf & "将它转换为数值型或字符型来替换这种数" & "据类型。详细信息请看本软件帮助。" & vbCrLf & vbCrLf & "1、单击是添加为数值型。" & vbCrLf & "2、单击否添加为字符型。" & vbCrLf & "3、单击取消不作处理并添加。"
    
'是否存在Any类型
Private Function ExistAnyType(Text As String) As Boolean
    ExistAnyType = IIf(InStr(1, Text, "As Any", vbTextCompare) = 0, False, True)
End Function
'替换为Long型
Private Function ReplaceLong(Text As String) As String
    ReplaceLong = Replace(Text, "As Any", "As Long", , , vbTextCompare)
End Function
'替换为String型
Private Function ReplaceString(Text As String) As String
    ReplaceString = Replace(Text, "As Any", "As String", , , vbTextCompare)
End Function
'处理Any类型
Public Function DisposeAnyType(Text As String, _
    wlCurrentlyItemConvertWhatLanguage As WhatLanguage) As String

    On Error GoTo ON_ERROR
            
    Dim strText As String
    strText = Text
    
    '无Any类型
    If ExistAnyType(strText) = False Then
    
        '原样返回
        DisposeAnyType = strText
        Exit Function
        
    End If
    
    '根据不同的语言对Any类型处理的设置进行处理
    Dim datCurrentDisposeAnyType As DisposeAnyType

    Select Case wlCurrentlyItemConvertWhatLanguage
    
        Case isvb:
            datCurrentDisposeAnyType = ReadOption(14)
        Case isVbNetClassical, isVbNetDllImport:
            datCurrentDisposeAnyType = ReadOption(51)
        Case isCsharp1x, isCsharp20:
            datCurrentDisposeAnyType = ReadOption(52)
        Case isE:
            datCurrentDisposeAnyType = ReadOption(53)
    End Select
    
    
    Select Case datCurrentDisposeAnyType
    
        Case PromptSelect
            
            '询问替换成什么类型
            Select Case MsgBox(ANY_TYPE_CONVERT_PROMPT, vbYesNoCancel + vbQuestion, "询问")
                Case vbYes: strText = ReplaceLong(strText)
                Case vbNo: strText = ReplaceString(strText)
            End Select
            
        Case ConvertStringType
        
            '不询问替换为String型
            strText = ReplaceString(strText)
            
        Case ConvertLongType
        
            '不询问替换为Long型
            strText = ReplaceLong(strText)
            
        Case NoConvert
            '默认不转换
            
    End Select
    
    
    DisposeAnyType = strText
    
    Exit Function
    
ON_ERROR:
    '错误信息
    ConvertError 33, Err.Description, Err.Number
    
End Function
