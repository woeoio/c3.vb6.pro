VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsChangeKeywords"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'改变关键字
Public Function ChangeVBKeywordsToVbNet(Text As String) As String
    'VB ---->  VB.net
    
    '注: vb代码转换为vb.net需要把: _
     long型转换为integer 类型 _
     Integer转换为Short 类型 _
     Date转换为DateTime 类型
     
    On Error GoTo ON_ERROR
            
    Dim strText As String
    strText = Text

    strText = Replace(strText, "As Integer", "As Short", , , vbTextCompare)
    strText = Replace(strText, "As Long", "As Integer", , , vbTextCompare)
    strText = Replace(strText, "As Variant", "As Object", , , vbTextCompare)
    strText = Replace(strText, "As Currency", "As Decimal", , , vbTextCompare)
    strText = Replace(strText, "As Date", "As DateTime", , , vbTextCompare)
 
    strText = Replace(strText, "hwnd As Integer", "hWnd As IntPtr", , , vbTextCompare)

    ChangeVBKeywordsToVbNet = strText

    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 34, Err.Description, Err.Number
    
End Function

'改变关键字
Public Function ChangeVBKeywordsToCSharp(Text As String) As String
    'VB ---->  C#
    On Error GoTo ON_ERROR
            
    Dim strText As String
    strText = Text

    strText = Replace(strText, "As Integer", "As short", , , vbTextCompare)
    strText = Replace(strText, "As Long", "As int", , , vbTextCompare)
    strText = Replace(strText, "As String", "As string", , , vbTextCompare)
    strText = Replace(strText, "As Byte", "As byte", , , vbTextCompare)
    strText = Replace(strText, "As Double", "As double", , , vbTextCompare)
    strText = Replace(strText, "As Variant", "As object", , , vbTextCompare)
    
    strText = Replace(strText, "As Boolean", "|||", , , vbTextCompare)
    strText = Replace(strText, "bool", "Boolean", , , vbTextCompare)
    strText = Replace(strText, "|||", "As bool", , , vbTextCompare)
    
    
    strText = Replace(strText, "hwnd As int", "hWnd As IntPtr", , , vbTextCompare)

    ChangeVBKeywordsToCSharp = strText
    

    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 35, Err.Description, Err.Number
    
End Function

'改变关键字
Public Function ChangeVBKeywordsToE(Text As String) As String
    'VB ---->  E
    On Error GoTo ON_ERROR
            
    Dim strText As String
    strText = Text

    strText = Replace(strText, "As Integer", "As 短整数型", , , vbTextCompare)
    strText = Replace(strText, "As Long", "As 整数型", , , vbTextCompare)
    strText = Replace(strText, "As String", "As 文本型", , , vbTextCompare)
    strText = Replace(strText, "As Byte", "As 字节型", , , vbTextCompare)
    strText = Replace(strText, "As Double", "As 双精度小数型", , , vbTextCompare)
    strText = Replace(strText, "As Variant", "As 对象", , , vbTextCompare)
    strText = Replace(strText, "As Single", "As 小数型", , , vbTextCompare)
    strText = Replace(strText, "As Date", "As 日期时间型", , , vbTextCompare)
    
    strText = Replace(strText, "As Boolean", "As 逻辑型", , , vbTextCompare)
 
    ChangeVBKeywordsToE = strText
    
    Exit Function
ON_ERROR:
    '错误信息
    ConvertError 36, Err.Description, Err.Number
    
End Function
