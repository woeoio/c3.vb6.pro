VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsSearch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'*************************************************************************
''               人人为我，我为人人
''      枕善居VB及.NET源码博客汉化收藏整理
''网    站：http://www.Mndsoft.com/
''e-mail  ：mndsoft@126.com
''发布日期：2009-08-13 17:04:51
''QQ      ：88382850
''   如果您有新的、好的代码可以提供给枕善居上发布，让大家学习哦!
''----------------------------------------------------------------------
'**系统名称：开源桌面搜索引擎 Ver 1.0
'**模块描述：
'**模 块 名：clsSearch
'**创 建 人：
'**汉 化 者：枕善居(mndsoft)
'**日    期：2009-08-13 17:04:51
'**修 改 人：
'**日    期：
'**描    述：
'**版    本：V1.0.0
'*************************************************************************
Option Explicit

Public Sub Results_Process()
'/* scan for an exact match

Dim S As String
Dim x As Long
Dim l As Long
Dim V As Variant

On Error Resume Next
    
    With c_CReturn
        If c_CForward.Count = 0 Then Exit Sub
        For Each V In c_CForward
            '/* look up key
           S = c_Storage.Item(CStr(V))
            If Not LenB(S) > 0 Then GoTo Skip
            x = LenB(S)
            '/* if exists add it to results
            If Not LenB(x) = 0 Then
                .Add S
                '/* test for additional keys
                Do Until x = 0
                    l = l + 1
                    S = vbNullString
                    S = c_Storage.Item(V & Chr$(31) & l)
                    x = LenB(S)
                    If Not LenB(S) > 0 Then Exit Do
                    .Add S
                Loop
            End If
Skip:
        Next V
    End With

On Error GoTo 0

End Sub

Public Sub Results_Pattern()
'/* search for a pattern within items

Dim V As Variant
Dim M As Variant
Dim S As Variant
Dim l As Long

On Error Resume Next

    If c_CForward.Count = 0 Then Exit Sub
        For Each V In c_CForward
            For Each M In c_Storage
                If Not LenB(M) > 0 Then GoTo Skip
                S = Mid$(M, InStrRev(M, Chr$(92)) + 1)
                If InStr(1, S, V) > 0 Then
                    c_CReturn.Add M
                End If

Skip:
            Next M
       Next V

On Error GoTo 0

End Sub

