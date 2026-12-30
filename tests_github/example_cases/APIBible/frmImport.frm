VERSION 5.00
Begin VB.Form frmImport 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "批量导入"
   ClientHeight    =   7200
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10320
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7200
   ScaleWidth      =   10320
   StartUpPosition =   2  '屏幕中心
   Begin API_Bible.MyButton mbnStop 
      Height          =   420
      Left            =   6750
      TabIndex        =   7
      Top             =   6570
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   741
      Icon            =   "frmImport.frx":0000
      Style           =   8
      Caption         =   "  停止导入   "
      iNonThemeStyle  =   0
      Tooltiptitle    =   ""
      ToolTipIcon     =   0
      ToolTipType     =   1
      ttForeColor     =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaskColor       =   0
      RoundedBordersByTheme=   0   'False
   End
   Begin API_Bible.MyButton mbnOpenTxtFile 
      Height          =   420
      Left            =   570
      TabIndex        =   3
      Top             =   6045
      Width           =   1350
      _ExtentX        =   2381
      _ExtentY        =   741
      Icon            =   "frmImport.frx":001C
      Style           =   8
      Caption         =   " 打开文件   "
      iNonThemeStyle  =   0
      Tooltiptitle    =   ""
      ToolTipIcon     =   0
      ToolTipType     =   1
      ttForeColor     =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaskColor       =   0
      RoundedBordersByTheme=   0   'False
   End
   Begin API_Bible.MyButton mbnAllImport 
      Default         =   -1  'True
      Height          =   420
      Left            =   4410
      TabIndex        =   2
      Top             =   6570
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   741
      Icon            =   "frmImport.frx":0038
      Style           =   8
      Caption         =   " 批量导入　　　"
      iNonThemeStyle  =   0
      Tooltiptitle    =   ""
      ToolTipIcon     =   0
      ToolTipType     =   1
      ttForeColor     =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaskColor       =   0
      RoundedBordersByTheme=   0   'False
   End
   Begin API_Bible.MyMultiTextBox MyMultiTextBox1 
      Height          =   5790
      Left            =   2445
      TabIndex        =   1
      Top             =   135
      Width           =   7725
      _extentx        =   13626
      _extenty        =   10213
      locked          =   -1
   End
   Begin API_Bible.MyListBox mlbListBoxImport 
      Height          =   5760
      Left            =   120
      TabIndex        =   0
      Top             =   135
      Width           =   2220
      _ExtentX        =   3916
      _ExtentY        =   10160
      Picture         =   "frmImport.frx":0054
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      IconFocus       =   0   'False
      RowHeight       =   18
      ShowIcon        =   -1  'True
      AutoHideScrollBars=   -1  'True
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "0 / 0"
      Height          =   180
      Left            =   6075
      TabIndex        =   6
      Top             =   6135
      Width           =   450
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   10.5
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   3255
      TabIndex        =   5
      Top             =   6105
      Visible         =   0   'False
      Width           =   120
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   10.5
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   3255
      TabIndex        =   4
      Top             =   6105
      Width           =   6195
   End
End
Attribute VB_Name = "frmImport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'****************************************************************************
'人人为我，我为人人
'枕善居收藏整理
'发布日期：2007/07/04
'描    述： 超强中文API函数浏览器 Ver 3.5.2
'网    站：http://www.Mndsoft.com/  (VB6源码博客)
'网    站：http://www.VbDnet.com/   (VB.NET源码博客,主要基于.NET2005)
'e-mail  ：Mndsoft@163.com
'e-mail  ：Mndsoft@126.com
'OICQ    ：88382850
'          如果您有新的好的代码别忘记给枕善居哦!
'****************************************************************************
Option Explicit
Private Type OPENFILENAME
    lStructSize As Long
    hwndOwner As Long
    hInstance As Long
    lpstrFilter As String
    lpstrCustomFilter As String
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As String
    nMaxFile As Long
    lpstrFileTitle As String
    nMaxFileTitle As Long
    lpstrInitialDir As String
    lpstrTitle As String
    flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As String
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As String
End Type
Private Const OFN_HIDEREADONLY = &H4
Private Declare Function GetOpenFileName Lib "comdlg32.dll" Alias "GetOpenFileNameA" (pOpenfilename As OPENFILENAME) As Long

Dim colSortFunctionTypeConst As Collection

Dim colSortID As Collection
Dim colFullName As Collection
Dim colExplain As Collection
Dim colReturn As Collection
Dim colParameter As Collection
Dim colRemark As Collection
Dim colLibraries As Collection
Dim colEnsample As Collection

Dim colType As Collection
Dim colConst As Collection

'处理关键字如得到函数、类型、常数、清除Private Public 关键字
Private MyDisposeCharacter As clsDisposeCharacter
Private Const MULTI_TEXTBOX_CAPTION = "分类|声明|说明|返回值|参数|备注|类库|示例"

'是否完成导入操作
Dim blnisImport As Boolean

Private Function ShowOpen() As String
    Dim OFName As OPENFILENAME
    'Set the structure size
    OFName.lStructSize = Len(OFName)
    'Set the owner window
    OFName.hwndOwner = Me.hwnd
    'Set the application's instance
    OFName.hInstance = App.hInstance
    'Set the filet
    OFName.lpstrFilter = "文本文件 (*.txt)" + Chr$(0) + "*.txt" + Chr$(0) + "All Files (*.*)" + Chr$(0) + "*.*" + Chr$(0)
    'Create a buffer
    OFName.lpstrFile = Space$(254)
    'Set the maximum number of chars
    OFName.nMaxFile = 255
    'Create a buffer
    OFName.lpstrFileTitle = Space$(254)
    'Set the maximum number of chars
    OFName.nMaxFileTitle = 255
    'Set the initial directory
    'OFName.lpstrInitialDir = "C:\"
    'Set the dialog title
    'OFName.lpstrTitle = ""
    'no extra flags
    OFName.flags = OFN_HIDEREADONLY
    'Show the 'Open File'-dialog
    If GetOpenFileName(OFName) Then
        ShowOpen = Trim$(OFName.lpstrFile)
    Else
        ShowOpen = ""
    End If
End Function

Private Sub Form_Load()
    '初始化字符处理类
    Set MyDisposeCharacter = New clsDisposeCharacter

End Sub

Private Sub Form_Unload(Cancel As Integer)
    '处理字符
    Set MyDisposeCharacter = Nothing

End Sub
Private Function AddFunction(ApiName As String, Index As Long) As Boolean
    
    '保存插入sql文本
    Dim strTempText As String
    
    '分类为空则默认为0
    strTempText = Str(colSortID(Index))
    
    '添加函数名
    strTempText = strTempText & ",'" & ApiName & "'"
        
    '添加的是函数吗
    Dim lngPos As Long
    lngPos = InStr(1, colFullName(Index), "Declare Function", vbTextCompare)
    strTempText = strTempText & "," & IIf(lngPos = 0, "False", "True")
    
    '添加声明体
    Dim strDeclaresFull As String
    lngPos = InStr(1, colFullName(Index), "Lib", vbTextCompare)
    lngPos = lngPos + 4
    
    'Lib后面的文本是声明体
    strDeclaresFull = Mid$(colFullName(Index), lngPos)
    
    '替换声明体中的单引号为音乐符
    strDeclaresFull = Replace(strDeclaresFull, "'", Chr$(14))
    
    '加上单引号
    strDeclaresFull = "'" & strDeclaresFull & "'"
    
    '添加到插入到数据库的sql文本
    strTempText = strTempText & "," & strDeclaresFull
        
        
    '替换单引号为音乐符　才能用sql 进行保存
    
    '连接说明
    strTempText = strTempText _
                    & "," _
                    & "'" _
                    & Replace(colExplain(Index), "'", Chr$(14)) _
                    & "'"

    '连接返回值
    strTempText = strTempText _
                    & "," _
                    & "'" _
                    & Replace(colReturn(Index), "'", Chr$(14)) _
                    & "'"

    '连接参数
    strTempText = strTempText _
                    & "," _
                    & "'" _
                    & Replace(colParameter(Index), "'", Chr$(14)) _
                    & "'"

    '连接备注
    strTempText = strTempText _
                    & "," _
                    & "'" _
                    & Replace(colRemark(Index), "'", Chr$(14)) _
                    & "'"

    '连接库
    strTempText = strTempText _
                    & "," _
                    & "'" _
                    & Replace(colLibraries(Index), "'", Chr$(14)) _
                    & "'"

    '连接示例
    strTempText = strTempText _
                    & "," _
                    & "'" _
                    & Replace(colEnsample(Index), "'", Chr$(14)) _
                    & "'"

    'MsgBox strTempText

    '如果添加成功返回真
    If SearchAPI.AddDeclares(strTempText) Then
       AddFunction = True
    End If

End Function
Private Function AddConst(ConstName As String, Index As Long) As Boolean
    
    '保存插入sql文本
    Dim strTempText As String
    
    '添加常量名
    strTempText = Replace(ConstName, "'", Chr$(14))
    
    '给常量名加单引号
    strTempText = "'" & strTempText & "'"
    
    '得到常量值
    Dim strConstValue As String
    strConstValue = colConst(Index)
    strConstValue = Trim$(Mid$(strConstValue, InStr(1, strConstValue, "=") + 1))
    
    '替换声明体中的单引号为音乐符
    strConstValue = Replace(strConstValue, "'", Chr$(14))
    
    '添加上声明体
    strTempText = strTempText & ",'" & strConstValue & "'"
    
    '转换成大写
    strTempText = UCase$(strTempText)
    
    '如果添加成功显示提示信息
    If SearchAPI.AddConstants(strTempText) Then
        AddConst = True
    End If
    
End Function
Private Function AddTypes(ConstName As String, Index As Long) As Boolean
    
    '保存插入sql文本
    Dim strTempText As String
    
    '添加常量名
    strTempText = Replace(ConstName, "'", Chr$(14))
    
    '类型名为大写
    strTempText = UCase$(strTempText)
    
    '加上单引号
    strTempText = "'" & strTempText & "'"
        
    Dim strText As String
    strText = colType(Index)
    
    'tab替换为空
    strText = Replace(strText, vbTab, "")
    
    '得到声明体
    Dim lngPos1 As Long
    Dim lngPos2 As Long
    lngPos1 = InStr(1, strText, vbCrLf)
    lngPos2 = InStrRev(strText, vbCrLf)
    lngPos1 = lngPos1 + 2
    
    strText = Mid$(strText, lngPos1, lngPos2 - lngPos1)
    
    '替换声明体中的单引号为音乐符
    strText = Replace(strText, "'", Chr$(14))
    
    '给声明体添加单引号
    strTempText = strTempText & "," & "'" & strText & "'"
    
    '如果添加成功显示提示信息
    If SearchAPI.AddTypes(strTempText) Then
       AddTypes = True
    End If
     
End Function
Private Sub mbnAllImport_Click()

    If mlbListBoxImport.ListCount <= 0 Then Exit Sub

    Dim I As Long
    Dim strName As String
    
    Dim lngCount As Long
    
    Dim lblWidthPos As Single
    lblWidthPos = Label1.Width / mlbListBoxImport.ListCount
    
    Label2.Visible = True
    Label2.Width = 0
    
    blnisImport = True
    
    '导入函数
    For I = 1 To colFullName.Count
        
        '得到函数名
        strName = MyDisposeCharacter.GetFunctionName(colFullName(I))
        
        lngCount = lngCount + 1
        
        '添加函数
        If AddFunction(strName, I) = False Then
        
            '添加出错提示
            MsgBox "添加函数" _
                & strName _
                & "出错, 可能是格式不规范 ,单击确定继续添加其它!", vbOKOnly, "提示"
            
        End If
        
        Label2.Width = lngCount * lblWidthPos
        Label3.Caption = CStr(mlbListBoxImport.ListCount) & " / " & CStr(lngCount)
        
        Label3.Left = Label1.Left + (Label1.Width - Label3.Width) / 2
        
        '每添加5条记录判断是否点击了停止导入按钮
        If I Mod 5 = 0 Then
            DoEvents
            If blnisImport = False Then
                MsgBox "成功导入" _
                    & lngCount _
                    & "条记录!", vbOKOnly, "提示"
                    
                Exit Sub
            End If
        End If
        
    Next I
        
    '导入函数
    For I = 1 To colType.Count

        '得到函数名
        strName = MyDisposeCharacter.GetTypeName(colType(I))
        
        lngCount = lngCount + 1

        '添加函数
        If AddTypes(strName, I) = False Then

            '添加出错提示
            MsgBox "添加类型" _
                & strName _
                & "出错, 可能是格式不规范 ,单击确定继续添加其它!", vbOKOnly, "提示"

        End If
        
        Label2.Width = lngCount * lblWidthPos
        Label3.Caption = CStr(mlbListBoxImport.ListCount) & " / " & CStr(lngCount)
        Label3.Left = Label1.Left + (Label1.Width - Label3.Width) / 2
        
        '每添加5条记录判断是否点击了停止导入按钮
        If I Mod 5 = 0 Then
            DoEvents
            If blnisImport = False Then
                MsgBox "成功导入" _
                    & lngCount _
                    & "条记录!", vbOKOnly, "提示"
                    
                Exit Sub
            End If
        End If
        
    Next I

    '导入常数
    For I = 1 To colConst.Count

        '得到函数名
        strName = MyDisposeCharacter.GetConstName(colConst(I))

        lngCount = lngCount + 1
        
        '添加函数
        If AddConst(strName, I) = False Then

            '添加出错提示
            MsgBox "添加常数" _
                & strName _
                & "出错, 可能是格式不规范 ,单击确定继续添加其它!", vbOKOnly, "提示"

        End If
        
        Label2.Width = lngCount * lblWidthPos
        Label3.Caption = CStr(mlbListBoxImport.ListCount) & " / " & CStr(lngCount)
        Label3.Left = Label1.Left + (Label1.Width - Label3.Width) / 2
        
        '每添加5条记录判断是否点击了停止导入按钮
        If I Mod 5 = 0 Then
            DoEvents
            If blnisImport = False Then
                MsgBox "成功导入" _
                    & lngCount _
                    & "条记录!", vbOKOnly, "提示"
                    
                Exit Sub
            End If
        End If

    Next I
    
    Label2.Visible = False
    
    mlbListBoxImport.Clear
    MyMultiTextBox1.Clear
    blnisImport = False

    MsgBox "全部导入完毕!", vbOKOnly, "提示"
    
    
End Sub

Private Sub mbnOpenTxtFile_Click()

    Dim strFile As String
    
    '显示打开对话框
    strFile = ShowOpen
    If Len(strFile) = 0 Then Exit Sub
    
    '-----------------------------
    Dim lngFno As Long
    lngFno = FreeFile
    
    Dim strLineText As String
    Dim strAllText As String
    '打开文件读
    Open strFile For Input As #lngFno
    
    Do Until EOF(lngFno)
        
        '读一行
        Line Input #lngFno, strLineText
        
        strAllText = strAllText & strLineText & vbCrLf
        
    Loop
    
    Close #lngFno
    
    '-----------------------------
    
    mlbListBoxImport.Clear
    
    Set colSortFunctionTypeConst = New Collection
    
    Set colSortID = New Collection
    Set colFullName = New Collection
    Set colExplain = New Collection
    Set colReturn = New Collection
    Set colParameter = New Collection
    Set colRemark = New Collection
    Set colLibraries = New Collection
    Set colEnsample = New Collection
    
    Set colType = New Collection
    Set colConst = New Collection
    
    '分类分解
    Dim strSplitFunctionTypeConst() As String
    strSplitFunctionTypeConst = Split(strAllText, "|'")
    
    Dim StrSplitText() As String
    Dim I As Long
    For I = LBound(strSplitFunctionTypeConst) To UBound(strSplitFunctionTypeConst)
        
        '进行分解
        StrSplitText = Split(strSplitFunctionTypeConst(I), "||")
        
        If UBound(StrSplitText) > 0 Then
            
            colSortFunctionTypeConst.Add StrSplitText(0)
            
            '根据不同的类型以不同的图标添加到列表框
            If InStr(1, StrSplitText(0), "#") > 0 Then
                '函数
                                    
                If UBound(StrSplitText) >= 8 Then
                    colSortID.Add StrSplitText(1)
                    colFullName.Add StrSplitText(2)
                    colExplain.Add StrSplitText(3)
                    colReturn.Add StrSplitText(4)
                    colParameter.Add StrSplitText(5)
                    colRemark.Add StrSplitText(6)
                    colLibraries.Add StrSplitText(7)
                    colEnsample.Add StrSplitText(8)
                End If
                
            End If
            
                '类型
            If InStr(1, StrSplitText(0), "@") > 0 Then
                If UBound(StrSplitText) >= 1 Then
                    colType.Add StrSplitText(1)
                End If
            End If
                
                '常数
            If InStr(1, StrSplitText(0), "%") > 0 Then
                If UBound(StrSplitText) >= 1 Then
                    colConst.Add StrSplitText(1)
                End If
            End If
        
        End If
        
    Next I
    
    '添加函数名到列表框
    For I = 1 To colFullName.Count
        mlbListBoxImport.AddItem MyDisposeCharacter.GetFunctionName(colFullName(I)), -1, 0
    Next I
    
    '添加类型名到列表框
    For I = 1 To colType.Count
        mlbListBoxImport.AddItem MyDisposeCharacter.GetTypeName(colType(I)), -1, 1
    Next I
    
    '添加常数名字到列表框
    For I = 1 To colConst.Count
        mlbListBoxImport.AddItem MyDisposeCharacter.GetConstName(colConst(1)), -1, 2
    Next I
    
    mlbListBoxImport.Refresh
    
End Sub

Private Sub mbnStop_Click()
    blnisImport = False
End Sub

Private Sub mlbListBoxImport_SelChange()

    If mlbListBoxImport.ListCount <= 0 Then Exit Sub
    
    If mlbListBoxImport.ListIndex < 0 Then Exit Sub

    Dim lngListIndex As Long
    lngListIndex = mlbListBoxImport.ListIndex + 1

    Dim strCaption() As String
    Dim strText() As String
    
    Select Case lngListIndex
        Case 1 To colFullName.Count
        
            ReDim strText(7) As String
            
            strText(0) = colSortID(lngListIndex)
            strText(1) = colFullName(lngListIndex)
            strText(2) = colExplain(lngListIndex)
            strText(3) = colReturn(lngListIndex)
            strText(4) = colParameter(lngListIndex)
            strText(5) = colRemark(lngListIndex)
            strText(6) = colLibraries(lngListIndex)
            strText(7) = colEnsample(lngListIndex)
            
            strCaption = Split(MULTI_TEXTBOX_CAPTION, "|")

        Case colFullName.Count To colFullName.Count + colType.Count
            ReDim strText(0) As String
            ReDim strCaption(0) As String
            
            strCaption(0) = "类型"
            strText(0) = colType(lngListIndex - colFullName.Count)
            
        Case colFullName.Count + colType.Count To colFullName.Count + colType.Count + colConst.Count
            ReDim strText(0) As String
            ReDim strCaption(0) As String
            
            strCaption(0) = "常数"
            strText(0) = colConst(lngListIndex - (colFullName.Count + colType.Count))
        
    End Select
    
    MyMultiTextBox1.PanelCountAdd strCaption, strText
    
End Sub
