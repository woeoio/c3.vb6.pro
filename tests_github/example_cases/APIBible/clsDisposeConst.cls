VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsDisposeConst"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'vb常数到vb常数
Public Function VBConstToVBConst(Text As String, DeclareArea As String) As String

    On Error GoTo ON_ERROR
            
    Dim strText As String
    
    strText = Text
    
    '得常数声明中等号后面的数据
    Dim intPos As Integer
    
    intPos = InStr(1, strText, "=")
   
    Dim strTempText As String
    strTempText = Mid$(strText, intPos)
    
    Dim strType As String
    
    '判断常数值中是否有 and or not
    '如果有，则常数类型是逻辑型
    '否则是短整型
    If isExistAndOrNot(strTempText) Then
        strType = "As Boolean "
    Else
        strType = "As Integer "
    End If
    
    VBConstToVBConst = DeclareArea _
                        & Mid$(strText, 1, intPos - 1) _
                        & strType _
                        & strTempText

    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 29, Err.Description, Err.Number
    
End Function

'vb常数到vb.net常数
Public Function VbConstToVBNetConst(Text As String, DeclareArea As String) As String

    On Error GoTo ON_ERROR
            
    Dim strText As String
    
    strText = Text
    
    '得常数声明中等号后面的数据
    Dim intPos As Integer
    
    intPos = InStr(1, strText, "=")
   
    Dim strTempText As String
    strTempText = Mid$(strText, intPos)
    
    Dim strType As String
    
    '判断常数值中是否有 and or not
    '如果有，则常数类型是逻辑型
    '否则是短整型
    If isExistAndOrNot(strTempText) Then
        strType = "As Boolean "
    Else
        strType = "As Short "
    End If
    
    VbConstToVBNetConst = DeclareArea _
                        & Mid$(strText, 1, intPos - 1) _
                        & strType _
                        & strTempText
    

    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 26, Err.Description, Err.Number
    
End Function
'VB常数 ---> C#常数
Public Function VbConstToCSharpConst(Text As String, Area As String) As String
    
    On Error GoTo ON_ERROR

    'vb常数到C# 常数
    
    '在const后加上int
    Text = Replace(Text, "Const ", "const int ")
    
    '&H替换为0x
    Text = Replace(Text, "&H", "0x")
    
    '不要最后一个&
    Text = Replace(Text, "&", "")
    
    VbConstToCSharpConst = Area & Text & ";"

    Exit Function
    
ON_ERROR:
    '错误信息
    ConvertError 27, Err.Description, Err.Number
    
End Function

'VB常数 ---> 易语言常数
Public Function VbConstToEConst(Text As String, Area As String) As String
    
    On Error GoTo ON_ERROR
            
    Dim strText As String
    strText = Text
    
    Dim strIsPrivatePublic As String
    strIsPrivatePublic = IIf(StrComp(Area, "private ") = 0, "", ", 公开")
    
    '将常数值转换成的10进制
    
    '得到等号后面的数据
    Dim strTempSave() As String
    strTempSave = Split(strText, " = ")
    
    '去掉空格
    strTempSave(1) = Trim$(strTempSave(1))
    
    '是16进制
    If InStr(1, strTempSave(1), "&H", vbTextCompare) <> 0 Then
        
        strTempSave(1) = Val(strTempSave(1))
        
        '常数名与常数值连接
        strText = Join(strTempSave, " = ")
    
    End If
        
    strText = Replace(strText, "Const ", ".常量 ", , , vbTextCompare)
    
    strText = Replace(strText, " = ", ", ")
    
    VbConstToEConst = ".版本 2 " & vbCrLf & vbCrLf & strText & strIsPrivatePublic
    

    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 28, Err.Description, Err.Number
    
End Function

