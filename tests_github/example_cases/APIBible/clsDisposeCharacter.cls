VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsDisposeCharacter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'如果一个API函数、类型、常数声明中有Public Private 关键字则清除 Public Private
'用在添加或修改函数、类型、常数声明时。

'Public Function ClearPrivatePublicKeyword(Text As String) As String
'
'    On Error GoTo ON_ERROR
'
'    '先清除首尾空格
'    Dim strText As String
'    strText = Trim$(Text)
'
'    '返回左边8个字符Private_
'    Dim strPrivatePublic As String
'    strPrivatePublic = Left$(strText, 8)
'
'    '判断是否有Private_关键字
'    If StrComp(strPrivatePublic, "Private ", vbTextCompare) = 0 Then
'        '有Private_ 则清除 Private_ 并返回清除结果
'        ClearPrivatePublicKeyword = Mid$(strText, 9)
'        Exit Function
'    End If
'
'    '返回左边7个字符Public_
'    strPrivatePublic = Left$(strText, 7)
'
'    '判断是否有Public_ 关键字
'    If StrComp(strPrivatePublic, "Public ", vbTextCompare) = 0 Then
'        '有Public_ 则清除 Public_ 并返回清除结果
'        ClearPrivatePublicKeyword = Mid$(strText, 8)
'        Exit Function
'    End If
'
'    '没有Private_ 与public_ 关键字 则原样返回
'    ClearPrivatePublicKeyword = strText
'
'    Exit Function
'ON_ERROR:
'    '错误信息
'    ConvertError 29, Err.Description, Err.Number
'
'End Function
'--------------------------------------------------------------------------

'在API函数中返回API函数名
Public Function GetFunctionName(Text As String) As String

    On Error GoTo ON_ERROR
            
    Dim intLibPos As Integer
    
    '返回Lib位置
    intLibPos = InStr(1, Text, " Lib ", vbTextCompare)
    
    '没找Lib则跳出本函数
    If intLibPos = 0 Then Exit Function
    
    Dim intSpacePos As Integer
    
    '以上面为基础向回找空格
    intSpacePos = InStrRev(Text, " ", intLibPos - 1)
    
    intSpacePos = intSpacePos + 1
    
    '返回函数名
    GetFunctionName = Mid$(Text, intSpacePos, intLibPos - intSpacePos)
    
    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 30, Err.Description, Err.Number
    
End Function
'在类型声明中返回类型名
Public Function GetTypeName(TypeText As String) As String
    
    On Error GoTo ON_ERROR
            
    Dim intTypePos As Integer
    
    '找 Type_ 关键字
    intTypePos = InStr(1, TypeText, "Type ", vbTextCompare)
    
    '没找Type_则跳出本函数
    If intTypePos = 0 Then Exit Function
    
    Dim intEnterPos As Integer
    
    '找回车换行符
    intTypePos = intTypePos + 5
    
    '以上面为基础向回找回车换行符
    intEnterPos = InStr(intTypePos, TypeText, vbCrLf)
    
    '找到了
    If intEnterPos = 0 Then Exit Function
    
    '得到类型名
    GetTypeName = Mid$(TypeText, intTypePos, intEnterPos - intTypePos)

    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 31, Err.Description, Err.Number
    
End Function
'在常数声明中返回常数名
Public Function GetConstName(ConstText As String) As String
    
    On Error GoTo ON_ERROR
            
    Dim intConstPos As Integer
    
    '找 Const_ 关键字
    intConstPos = InStr(1, ConstText, "Const ", vbTextCompare)
    
    '没找 Const_ 则跳出本函数
    If intConstPos = 0 Then Exit Function
        
    Dim intEquationPos As Integer
    intConstPos = intConstPos + 6
    
    '以上面为基础找等号
    intEquationPos = InStr(intConstPos, ConstText, "=")
    
    '没找到跳出本函数
    If intEquationPos = 0 Then Exit Function
    
    '找到了返回常数名
    GetConstName = Trim$(Mid$(ConstText, intConstPos, intEquationPos - intConstPos))
  
    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 32, Err.Description, Err.Number
    
End Function
'////////////////////////////////////////////////////////////////////////////////

