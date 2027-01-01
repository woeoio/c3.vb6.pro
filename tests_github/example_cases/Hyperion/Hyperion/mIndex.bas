Attribute VB_Name = "mIndex"
'*************************************************************************
''               人人为我，我为人人
''      枕善居VB及.NET源码博客汉化收藏整理
''网    站：http://www.Mndsoft.com/
''e-mail  ：mndsoft@126.com
''发布日期：2009-08-13 16:38:57
''QQ      ：88382850
''   如果您有新的、好的代码可以提供给枕善居上发布，让大家学习哦!
''----------------------------------------------------------------------
'**系统名称：开源桌面搜索引擎 Ver 1.0
'**模块描述：
'**模 块 名：mIndex
'**创 建 人：
'**汉 化 者：枕善居(mndsoft)
'**日    期：2009-08-13 16:38:57
'**修 改 人：
'**日    期：
'**描    述：
'**版    本：V1.0.0
'*************************************************************************
Option Explicit

Private Declare Function GetLogicalDriveStrings Lib "kernel32" Alias "GetLogicalDriveStringsA" (ByVal nBufferLength As Long, _
                                                                                               ByVal lpBuffer As String) As Long

Public Function Scan_Time(ByVal sDrive As String, _
                          ByRef sUsed As String, _
                          ByRef sScnTm As String)
'/* good use of byref

Dim lEstimate   As Long
Dim lRefNum     As Long

    lRefNum = Drive_Used(sDrive)
    lEstimate = lRefNum / 190
    sUsed = "已用空间: " & lRefNum & " MB"
    sScnTm = "扫描估计用时: " & lEstimate & " 秒"
    
End Function

Public Function File_Exists(ByVal sPath As String) As Boolean
'/* test file path

    If Len(Dir(sPath)) > 0 Then
        File_Exists = True
    End If
    
End Function

Public Function Get_Drive(ByVal iDrive As Long) As String
'/* get drive letter from index

Dim sDrive As String
Dim lBuffer As Long

    '/* get the buffer size
    lBuffer = GetLogicalDriveStrings(0, sDrive)
    '/* set string len
    sDrive = String$(lBuffer, 0)
    '/* get the drive list
    GetLogicalDriveStrings lBuffer, sDrive
    '/* a: drive
    If iDrive = 0 Then
        Get_Drive = left$(sDrive, 3)
    Else
        '/* format and return
        iDrive = iDrive * 4
        Get_Drive = Mid$(sDrive, InStr((iDrive), sDrive, vbNullChar) + 1, 3)
    End If
    
End Function

Public Sub Unload_All()
'/* unload all forms and end

Dim frm As Form

On Error GoTo Handler

    For Each frm In Forms
        Unload frm
    Next

Handler:
End

End Sub


