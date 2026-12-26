VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsTrimFunction"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'/////////////////////////////////////////////////////////////////////

'格式化声明

'/////////////////////////////////////////////////////////////////////

Option Explicit

'VB或VB.net代码整理
Public Function VBAndVBNetTrimCode(Text As String, Area As String) As String
            
    On Error GoTo ON_ERROR
            
    Dim strText As String
    Dim intPos As Integer
    strText = Text
    
    '得到除别名位置
    Dim intAliasNamePos  As Integer
    intAliasNamePos = InStr(1, strText, " Alias ", vbTextCompare)
    
    '要删除别名则
    If ReadOption(50) = 1 Then
        If intAliasNamePos <> 0 Then
            
            '重新组合删除别名
            strText = Mid$(strText, 1, intAliasNamePos) & Mid$(strText, _
                InStr(intAliasNamePos, strText, "(", vbTextCompare))
            
            '标明已将别名删除了
            intAliasNamePos = 0
            
        End If
    End If
    
    '根据声明的范围不同设置不同的左边空格数
    Dim intLeftSpacePos As Integer
    
    If StrComp(Area, "public ", vbTextCompare) <> 0 Then
        intLeftSpacePos = 15
    Else
        If StrComp(Area, "private ", vbTextCompare) <> 0 Then
            intLeftSpacePos = 14
        End If
    End If

    '没有别名则以Lib的位置换行，有别名则以别名换行
    If intAliasNamePos = 0 Then
        intPos = InStr(1, strText, " Lib ", vbTextCompare)
    Else
        intPos = InStr(1, strText, " Alias ", vbTextCompare)
    End If
    
    Dim strTempText As String
    Dim intKhPos As Integer
    
    '产生n个空格
    strTempText = String$(intLeftSpacePos, " ") & Mid$(strText, intPos)

    intKhPos = InStr(1, strTempText, "(")

    '找到了，处理代码格式
    strText = Mid$(strText, 1, intPos) & "_" & vbCrLf & strTempText
    
    '替换 逗号空格---> 逗号空格下划线指定长度空字符串
    strText = Replace(strText, ", ", ", _" & vbCrLf & String$(intKhPos, " "))
    
    strText = Replace(strText, "<[In] Out>", "<[In], Out>")
    
    VBAndVBNetTrimCode = strText

    Exit Function
    
ON_ERROR:
    '错误信息
    ConvertError 15, Err.Description, Err.Number
    
End Function

'VB或VB.net代码整理成 DllImport声明方式
Public Function VBAndVBNetTrimCode2(Text As String, Area As String) As String

    On Error GoTo ON_ERROR
    
    '根据声明的范围不同设置不同的左边空格数
    Dim strLeftSpacePos As String
    
    If StrComp(Area, "public ", vbTextCompare) <> 0 Then
        strLeftSpacePos = String$(15, " ")
    Else
        If StrComp(Area, "private ", vbTextCompare) <> 0 Then
            strLeftSpacePos = String$(14, " ")
        End If
    End If
    
    Dim lngPos As Long
    
    '得到)>位置
    lngPos = InStr(1, Text, ")>") + 5
    
    Dim strText As String
    strText = Mid$(Text, lngPos)
    
    strText = Replace(strText, "(", " _" & vbCrLf & strLeftSpacePos & "(")
    
    strText = Replace(strText, ", ", ", _" & vbCrLf & strLeftSpacePos & " ")
    
    '替换<[In] Out> 为 <[In], Out>
    strText = Replace(strText, "<[In] Out> ", "<[In], Out> ")

    VBAndVBNetTrimCode2 = Left$(Text, lngPos) & strText
    
    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 14, Err.Description, Err.Number
    
End Function

'C#代码整理
Public Function CSharpTrimCode(Text As String, Area As String) As String
    
    On Error GoTo ON_ERROR
    
    Dim lngPos As Long
    
    '得到)]位置
    lngPos = InStr(1, Text, ")]") + 3

    Dim strText As String
    strText = Mid$(Text, lngPos)
    
    '替换( 为 ( enter tab
    strText = Replace(strText, "(", "(" & vbCrLf & vbTab)
    '替换, 为 , enter tab
    strText = Replace(strText, ",", "," & vbCrLf & vbTab)
    '替换);为 , enter );
    strText = Replace(strText, ");", vbCrLf & ");")
    '替换[In Out] 为 [In, Out]
    strText = Replace(strText, "[In Out] ", "[In, Out] ")
   
    CSharpTrimCode = Left$(Text, lngPos) & strText
    
    Exit Function
    
ON_ERROR:
    '错误信息
    ConvertError 13, Err.Description, Err.Number
    
End Function

