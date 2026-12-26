VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsSearchAPI"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'------------------------------------------------------------------------
'数据处理层
'------------------------------------------------------------------------

'调用数据访问层
Dim DBManager As clsDBManager

'数据查询条件类型
Private Enum NumberType
    IntegerType = 0   '整型
    StringType = 1    '文本型
End Enum

'保存不存在的函数/类型/常量
Public NotExitsFunction As String
Public NotExitsType As String
Public NotExitsConst As String

'打开数据库
Public Sub OpenDb(strDbPath As String)
    DBManager.ConnectToServer strDbPath
End Sub

'关闭数据库
Public Sub CloseDb()
    DBManager.CloseConnect
End Sub

Private Function SearchItem(strSqlText As String, ResultItem As Recordset) As Boolean
    
    '查询失败退出
    If DBManager.RunSQL(strSqlText) = False Then
        SearchItem = False
        '查询出错则退出
        Exit Function
    End If
    
    '如果查询结果没有一条相匹配则退出
    If DBManager.rctRecordSet.EOF And DBManager.rctRecordSet.BOF Then
        SearchItem = False
        Exit Function
    End If

    SearchItem = True
    
    '返回记录集
    Set ResultItem = DBManager.rctRecordSet
    
End Function

'读取数据库名列表
Public Function GetDataBaseNameList(ResultDataBaseNameList As Recordset) As Boolean
    Dim strSqlText As String
    
    strSqlText = "SELECT * FROM DataBaseNames"
    
    '查询成功返回真
    If SearchItem(strSqlText, ResultDataBaseNameList) Then
        GetDataBaseNameList = True
    End If
    
End Function

'读取数据库连接名
Public Function GetDataBaseLinkName(ID As Long, ResultDataBaseLinkName As Recordset) As Boolean
    
    Dim strSqlText As String
    
    strSqlText = "SELECT * FROM ConnectionNames WHERE ID = " & ID & " ORDER BY ID DESC"
    
    '查询成功返回真
    If SearchItem(strSqlText, ResultDataBaseLinkName) Then
        GetDataBaseLinkName = True
    End If
    
End Function

'读取收藏夹项目
Public Function GetFavoriteIdItem(ID As String, ResultItem As Recordset) As Boolean

    Dim strSqlText As String
    
    strSqlText = "SELECT Value FROM CollectionItems where ID = " & ID & " ORDER BY Value DESC"
    
    GetFavoriteIdItem = SearchItem(strSqlText, ResultItem)
    
End Function

'读取收藏夹所有分类名
Public Function GetFavoriteName(ResultItem As Recordset) As Boolean

    Dim strSqlText As String
    
    strSqlText = "SELECT * FROM CollectionNames ORDER BY ID ASC"
    
    GetFavoriteName = SearchItem(strSqlText, ResultItem)
    
End Function

'读取类型ID项目
Public Function GetTypeIdItem(ID As String, ResultItem As Recordset) As Boolean

    Dim strSqlText As String
    
    strSqlText = "SELECT Name FROM Functions WHERE SortID = " & ID & " ORDER BY Name DESC"
    
    GetTypeIdItem = SearchItem(strSqlText, ResultItem)
    
End Function

'读取所有分类名
Public Function GetClassName(ResultItem As Recordset) As Boolean

    Dim strSqlText As String
    
    strSqlText = "SELECT * FROM SortNames ORDER BY ID ASC"
    
    GetClassName = SearchItem(strSqlText, ResultItem)
    
End Function

'搜索项目名
Private Function SearchItemName(TableName As String, Text As String, ResultItem As Recordset) As Boolean

    Dim strSqlText As String
    
    '根据表名查询 name 字段 三个表都有name 字段
    strSqlText = "SELECT Name FROM " & TableName & " WHERE Name Like '" _
                & Text _
                & "%' ORDER BY Name ASC"
    
    '替换 * 到 % / ? 到_
    strSqlText = Replace(strSqlText, "*", "%")
    
    strSqlText = Replace(strSqlText, "?", "_")
    
    SearchItemName = SearchItem(strSqlText, ResultItem)
    
End Function

'搜索函数
Public Function SearchFunction(Text As String, ResultItem As Recordset) As Boolean
    SearchFunction = SearchItemName("Functions", Text, ResultItem)
End Function
'搜索类型
Public Function SearchType(Text As String, ResultItem As Recordset) As Boolean
    SearchType = SearchItemName("Types", Text, ResultItem)
End Function
'搜索常量
Public Function SearchConst(Text As String, ResultItem As Recordset) As Boolean
    SearchConst = SearchItemName("Constants", Text, ResultItem)
End Function
'+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'函数全文检索
Public Function FullSearchFunction(Text As String, ResultItem As Recordset) As Boolean

    Dim strSqlText As String
    
    '根据表名查询 name 字段 三个表都有name 字段
    strSqlText = "SELECT Name From Functions WHERE (FullName Like '%" _
        & Text _
        & "%') or (Explain Like '%" _
        & Text _
        & "%') or (Return Like '%" _
        & Text _
        & "%') or (Parameter Like '%" _
        & Text _
        & "%') or (Remark Like '%" _
        & Text _
        & "%') or (Libraries Like '%" _
        & Text _
        & "%') or (Ensample Like '%" _
        & Text _
        & "%') ORDER BY Name ASC"

    '替换 * 到 % / ? 到_
    strSqlText = Replace(strSqlText, "*", "%")
    
    strSqlText = Replace(strSqlText, "?", "_")
    
    FullSearchFunction = SearchItem(strSqlText, ResultItem)

End Function
'函数全文类型
Public Function FullSearchType(Text As String, ResultItem As Recordset) As Boolean
    Dim strSqlText As String
    
    '根据表名查询 name 字段 三个表都有name 字段
    strSqlText = "SELECT Name From Types WHERE (FullName Like '%" _
        & Text _
        & "%') ORDER BY Name ASC"

    '替换 * 到 % / ? 到_
    strSqlText = Replace(strSqlText, "*", "%")
    
    strSqlText = Replace(strSqlText, "?", "_")
    
    FullSearchType = SearchItem(strSqlText, ResultItem)

End Function
'函数全文常数
Public Function FullSearchConst(Text As String, ResultItem As Recordset) As Boolean
    Dim strSqlText As String
    
    '根据表名查询 name 字段 三个表都有name 字段
    strSqlText = "SELECT Name From Constants WHERE (Value Like '%" _
        & Text _
        & "%') ORDER BY Name ASC"

    '替换 * 到 % / ? 到_
    strSqlText = Replace(strSqlText, "*", "%")
    
    strSqlText = Replace(strSqlText, "?", "_")
    
    FullSearchConst = SearchItem(strSqlText, ResultItem)

End Function

'+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'搜索函数
Public Function GetFunction(Text As String, ResultItem() As String) As Boolean

    Dim strSqlText As String
    
    '根据表名查询 name 字段 三个表都有name 字段  '对应字段数
    strSqlText = "SELECT SortID,Name,IsFunction,FullName,Explain," _
                & "Return,Parameter,Remark,Libraries,Ensample FROM " _
                & "Functions WHERE Name Like '" _
                & Text _
                & "'"
    
    '得到查询结果
    Dim rctTempSaveRecord As Recordset
    
    If SearchItem(strSqlText, rctTempSaveRecord) Then
        
        '移到首条记录
        'rctTempSaveRecord.MoveFirst
    
        '把查询结果处理成数组
        Dim strTempText(7) As String '对应字段数
        
        '分类字段
        strTempText(0) = IIf(IsNull(rctTempSaveRecord.Fields(0)), "", rctTempSaveRecord.Fields(0))
        
        '组成函数体字段
        strTempText(1) = "Declare " _
                        & IIf(rctTempSaveRecord.Fields(2), "Function ", "Sub ") _
                        & rctTempSaveRecord.Fields(1) _
                        & " Lib " _
                        & rctTempSaveRecord.Fields(3)
                            
        Dim I As Long
        
        '其它字段
        For I = 2 To UBound(strTempText)
            strTempText(I) = IIf(IsNull(rctTempSaveRecord.Fields(I + 2)), "", rctTempSaveRecord.Fields(I + 2))
        Next I
        
        '替换音乐符为单引号
        For I = LBound(strTempText) To UBound(strTempText)
            strTempText(I) = Replace(strTempText(I), Chr$(14), "'")
        Next I
        
        ResultItem = strTempText
        GetFunction = True
    Else
        '保存不存在的函数
        If Len(NotExitsFunction) = 0 Then
            NotExitsFunction = NotExitsFunction & Text & vbCrLf
        Else '不要重复的
            
            If 0 = InStr(1, NotExitsFunction, Text, vbTextCompare) Then
                NotExitsFunction = NotExitsFunction & Text & vbCrLf
            End If
            
        End If
        
        GetFunction = False
    End If
End Function

'搜索类型
Public Function GetType(Text As String, ResultItem() As String) As Boolean

    Dim strSqlText As String
    
    '根据表名查询 name 字段 三个表都有name 字段
    strSqlText = "SELECT Name,FullName FROM " _
                & "Types WHERE Name Like '" _
                & Text _
                & "'"
    
    '得到查询结果
    Dim rctTempSaveRecord As Recordset
    
    If SearchItem(strSqlText, rctTempSaveRecord) Then
        
        '移到首条记录
        'rctTempSaveRecord.MoveFirst
        
        '把查询结果处理成数组
        Dim strTempText(0) As String
        strTempText(0) = "Type " _
                        & rctTempSaveRecord.Fields(0) _
                        & vbCrLf _
                        & vbTab _
                        & Replace(rctTempSaveRecord.Fields(1), vbCrLf, vbCrLf & vbTab) _
                        & vbCrLf _
                        & "End Type"
                        
        '替换音乐符为单引号
        strTempText(0) = Replace(strTempText(0), Chr$(14), "'")
                        
        ResultItem = strTempText
        GetType = True
    Else
        '保存不存在的类型
        If Len(NotExitsType) = 0 Then
            NotExitsType = NotExitsType & Text & vbCrLf
        Else '不要重复的
            If 0 = InStr(1, NotExitsType, Text, vbTextCompare) Then
                NotExitsType = NotExitsType & Text & vbCrLf
            End If
        End If
        
        GetType = False
    End If
    
End Function
'搜索常量返回常量名称与值
Public Function GetConst(Text As String, ResultItem() As String) As Boolean

    Dim strSqlText As String
    
    '根据表名查询 name 字段 三个表都有name 字段
    strSqlText = "SELECT Name,Value FROM " _
                & "Constants WHERE Name Like '" _
                & Text _
                & "'"
    
    '得到查询结果
    Dim rctTempSaveRecord As Recordset
    
    If SearchItem(strSqlText, rctTempSaveRecord) Then
        
        '移到首条记录
        'rctTempSaveRecord.MoveFirst
    
        '把查询结果处理成数组
        Dim strTempText(0) As String
        strTempText(0) = "Const " _
                        & rctTempSaveRecord.Fields(0) _
                        & " = " _
                        & rctTempSaveRecord.Fields(1)
                        
        '替换音乐符为单引号
        strTempText(0) = Replace(strTempText(0), Chr$(14), "'")
                        
        ResultItem = strTempText
        GetConst = True
    Else
        '保存不存在的常数
        If Len(NotExitsConst) = 0 Then
            NotExitsConst = NotExitsConst & Text & vbCrLf
        Else '不要重复的
            If 0 = InStr(1, NotExitsConst, Text, vbTextCompare) Then
                NotExitsConst = NotExitsConst & Text & vbCrLf
            End If
        End If
        
        GetConst = False
    End If
        
End Function
'搜索常量返回常量值
Public Function GetConstValue(Text As String, ResultItem() As String) As Boolean

    Dim strSqlText As String
    
    '根据表名查询 name 字段 三个表都有name 字段
    strSqlText = "SELECT Value FROM " _
                & "Constants WHERE Name Like '" _
                & Text _
                & "'"
    
    '得到查询结果
    Dim rctTempSaveRecord As Recordset
    
    If SearchItem(strSqlText, rctTempSaveRecord) = True Then
        
        '移到首条记录
        'rctTempSaveRecord.MoveFirst
    
        '把查询结果处理成数组
        Dim strTempText(0) As String
        strTempText(0) = rctTempSaveRecord.Fields(0)
                       
        ResultItem = strTempText
        GetConstValue = True
        
    Else
        GetConstValue = False
    End If
    
End Function
'+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'添加函数
Public Function AddDeclares(Value As String) As Boolean
    AddDeclares = AddRecord("Functions", Value)
End Function
'添加类型
Public Function AddTypes(Value As String) As Boolean
    AddTypes = AddRecord("Types", Value)
End Function
'添加常量
Public Function AddConstants(Value As String) As Boolean
    AddConstants = AddRecord("Constants", Value)
End Function
'插入收藏夹项目
Public Function AddFavorite(ID As String, Value As String) As Boolean
    
    Dim strSqlText As String
    strSqlText = "SELECT * FROM CollectionItems WHERE ID = " _
        & ID _
        & " And Value = '" _
        & Value & "'"
      
    '得到查询结果
    Dim rctTempSaveRecord As Recordset
    
    '没有这个项目才插入
    If SearchItem(strSqlText, rctTempSaveRecord) Then
        AddFavorite = False
    Else
        Dim strFavoriteValue As String
        
        strFavoriteValue = ID & ",'" & Value & "'"
        
        AddFavorite = AddRecord("CollectionItems", strFavoriteValue)
        
    End If
    
End Function
'插入收藏夹项目集
Public Function AddFavoriteColl(ID As Long, NewCollName As String) As Boolean
    
    Dim strSqlText As String
    
    '得到未使用的ID
    strSqlText = "SELECT ID FROM CollectionNames WHERE Name = ''"
    
    '得到查询结果
    Dim rctTempSaveRecord As Recordset
    
    If SearchItem(strSqlText, rctTempSaveRecord) Then
        '更新记录
        ID = rctTempSaveRecord.Fields(0)
        strSqlText = "Update CollectionNames Set Name = '" _
            & NewCollName _
            & "' WHERE ID = " _
            & ID
            
        AddFavoriteColl = DBManager.RunSQL(strSqlText)
    Else
        '添加记录
        AddFavoriteColl = AddRecord("CollectionNames", "'" _
            & NewCollName _
            & "'," & ID)
            
    End If

End Function

'添加一条记录
Private Function AddRecord(TableName As String, Value As String) As Boolean

    '添加记录
    Dim strSqlText As String
    strSqlText = "INSERT INTO " _
        & TableName _
        & " Values(" _
        & Value _
        & ")"
    
    'MsgBox strSqlText
    
    AddRecord = DBManager.RunSQL(strSqlText)
    
End Function
'+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'删除函数
Public Function DeleteDeclares(Name As String) As Boolean
    DeleteDeclares = DeleteRecord("Functions", Name)
End Function
'删除类型
Public Function DeleteTypes(Name As String) As Boolean
    DeleteTypes = DeleteRecord("Types", Name)
End Function
'删除常量
Public Function DeleteConstants(Name As String) As Boolean
    DeleteConstants = DeleteRecord("Constants", Name)
End Function
'删除收藏夹项
Public Function DeleteFavoriteItem(ID As String, FunctionName As String) As Boolean
    
    Dim strSqlText As String

    strSqlText = "DELETE FROM CollectionItems WHERE ID = " _
        & ID _
        & " and Value = '" _
        & FunctionName _
        & "'"

    DeleteFavoriteItem = DBManager.RunSQL(strSqlText)
    
End Function
'删除收藏夹项目集
Public Function DeleteFavoriteItemColl(ID As String, strCollName As String) As Boolean
    
    Dim strSqlText As String

    '先删除项目集中的项目
    strSqlText = "DELETE FROM CollectionItems WHERE ID = " & ID
    
    '项目集中的项目删除成功 则删除项目集名
    If DBManager.RunSQL(strSqlText) Then
        
        '修改前
        'strSqlText = "DELETE FROM CollectionNames WHERE ID = " & id & " and Name = '" & strCollName & "'"
        
        '修改后
        strSqlText = "UPDATE CollectionNames Set Name='' WHERE ID = " _
            & ID _
            & " And Name = '" _
            & strCollName _
            & "'"

        DeleteFavoriteItemColl = DBManager.RunSQL(strSqlText)
        
    End If
    
End Function
'删除一条记录
Private Function DeleteRecord(TableName As String, Name As String) As Boolean
    
    Dim strSqlText As String

    strSqlText = "DELETE FROM " _
        & TableName _
        & " WHERE Name Like '" _
        & Name & "'"

    DeleteRecord = DBManager.RunSQL(strSqlText)
    
End Function
'+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'更新记录
'更改收藏夹项目集名
Public Function ChangeFavoriteItemCollName(ID As String, strCollName As String, NewCollName As String) As Boolean

    Dim strSqlText As String

    strSqlText = "Update CollectionNames Set Name = '" _
        & NewCollName _
        & "' WHERE ID = " _
        & ID _
        & " and Name = '" _
        & strCollName _
        & "'"

    ChangeFavoriteItemCollName = DBManager.RunSQL(strSqlText)
    
End Function
'+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()
    '初始化对象
    Set DBManager = New clsDBManager
End Sub

Private Sub Class_Terminate()
    '释放对象
    Set DBManager = Nothing
End Sub

