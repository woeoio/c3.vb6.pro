VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsDBManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'------------------------------------------------------------------------
'数据访问层
'------------------------------------------------------------------------

Private conConnection As Connection
Public rctRecordSet As Recordset
'连接数据库
Public Function ConnectToServer(ByVal StrDBName) As Boolean

On Error GoTo ON_ERROR
    
    Call CloseConnect
    Set conConnection = New Connection
    conConnection.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & StrDBName
                            
    conConnection.CommandTimeout = 30
    conConnection.Open
    ConnectToServer = True
    
    Exit Function

ON_ERROR:
    
    MsgBox "错误描述:" _
        & Err.Description _
        & vbCrLf _
        & ";错误代码:" _
        & Err.Number, vbCritical + vbOKOnly, "打开数据库出错"
        
    ConnectToServer = False
    
End Function
'关闭连接
Public Function CloseConnect() As Boolean

On Error Resume Next
    
    If (Not conConnection Is Nothing) Then conConnection.Close
    Set conConnection = Nothing
    
End Function
'数据库查询
Public Function RunSQL(ByVal strSQL As String) As Boolean

On Error GoTo ON_ERROR

    Set rctRecordSet = Nothing
'    MsgBox strSQL
    Set rctRecordSet = conConnection.Execute(strSQL)
    
    RunSQL = True
    
    Exit Function
    
ON_ERROR:
    
    MsgBox "错误描述:" _
        & Err.Description _
        & vbCrLf _
        & ";错误代码:" _
        & Err.Number, vbCritical + vbOKOnly, "查询数据库出错"
        
    RunSQL = False
    
End Function
