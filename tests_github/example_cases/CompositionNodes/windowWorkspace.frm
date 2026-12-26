VERSION 5.00
Begin VB.Form windowWorkspace 
   Caption         =   "图形化关系图(节点关联处理)工具 Ver 0.6"
   ClientHeight    =   11310
   ClientLeft      =   60
   ClientTop       =   420
   ClientWidth     =   15360
   ScaleHeight     =   754
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   1024
   StartUpPosition =   2  '屏幕中心
   Begin VB.PictureBox imageDisplay 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   11520
      Left            =   0
      ScaleHeight     =   768
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   1024
      TabIndex        =   0
      Top             =   0
      Width           =   15360
   End
   Begin VB.Menu menuFile 
      Caption         =   "文件(&F)"
      Begin VB.Menu itemNew 
         Caption         =   "新建(&N)"
         Shortcut        =   ^N
      End
      Begin VB.Menu submenuOpen 
         Caption         =   "打开(&O)"
         Begin VB.Menu itemOpen 
            Caption         =   ""
            Index           =   0
         End
      End
      Begin VB.Menu itemSaveAs 
         Caption         =   "另存为(&S)..."
         Shortcut        =   ^S
      End
      Begin VB.Menu itemSeparator0 
         Caption         =   "-"
      End
      Begin VB.Menu itemQuit 
         Caption         =   "退出(&Q)"
      End
   End
   Begin VB.Menu menuEdit 
      Caption         =   "编辑(&E)"
      Begin VB.Menu submenuAdd 
         Caption         =   "添加(&A)"
         Begin VB.Menu itemAdd 
            Caption         =   ""
            Index           =   0
         End
      End
      Begin VB.Menu itemRemove 
         Caption         =   "移除(&R)"
         Shortcut        =   {DEL}
      End
      Begin VB.Menu itemSeparator1 
         Caption         =   "-"
      End
      Begin VB.Menu itemProperties 
         Caption         =   "属性(&P)..."
         Shortcut        =   {F4}
      End
   End
   Begin VB.Menu menuView 
      Caption         =   "视图(&V)"
      Begin VB.Menu itemReset 
         Caption         =   "复位(&R)"
      End
   End
   Begin VB.Menu menuRun 
      Caption         =   "运行(&U)"
      Begin VB.Menu itemProcess 
         Caption         =   "渲染全部(&A)..."
         Shortcut        =   {F5}
      End
      Begin VB.Menu itemProcessOne 
         Caption         =   "渲染所选(&E)..."
         Shortcut        =   ^{F5}
      End
   End
End
Attribute VB_Name = "windowWorkspace"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*************************************************************************
''               人人为我，我为人人
''      枕善居VB及.NET源码博客汉化收藏整理
''网    站：http://www.Mndsoft.com/
''e-mail  ：mndsoft@126.com
''发布日期：2009-09-04 08:36:44
''QQ      ：88382850
''   如果您有新的、好的代码可以提供给枕善居上发布，让大家学习哦!
''----------------------------------------------------------------------
'**系统名称：图形化关系图(节点关联处理)工具 Ver 0.6
'**模块描述：
'**模 块 名：windowWorkspace
'**创 建 人：
'**汉 化 者：枕善居(mndsoft)
'**日    期：2009-09-04 08:36:44
'**修 改 人：
'**日    期：
'**描    述：
'**版    本：V0.1.70
'*************************************************************************

'需要变量声明
Option Explicit
Option Base 0


' 当前文件的名字
Private file As String
Private counter As Long


'
'应用入口点
'
Private Sub Form_Load()

      Dim i As Long
    i = 0
    Do While (i < instance_count)

        ' 创建菜单项,获得它的标题
        If (i <> 0) Then Load itemAdd(i)
        Dim title As String
        title = instance_title(i)
        If (Len(title) <> 0) Then
            itemAdd(i).Caption = instance_title(i) ' 节点
        Else
            itemAdd(i).Caption = "-" ' 分隔符
        End If

        i = i + 1
    Loop

    ' 重置工作文件的名字
    counter = 1
    file = "untitled" & counter

    selection = -1

    reset_actions ' 重置鼠标动作
    view_identity ' 复位视图
    graph_new     ' 初始化新组成图

    Icon = Nothing

End Sub


'
' 关闭程序
'
Private Sub Form_QueryUnload(cancel As Integer, UnloadMode As Integer)

    ' 退出确认
    If (MsgBox("如果此时退出所有未保存的工作将会丢失。确认退出程序吗?", vbQuestion Or vbYesNo, "提醒") = vbNo) Then
        cancel = 1
        Exit Sub
    End If

    ' 清除并退出
    graph_new
    End

End Sub


'
' 窗体大小调整
'
Private Sub Form_Resize()

    ' 无任务时窗体最小化
    If (WindowState = vbMinimized) Then Exit Sub

    ' 调整工作区的图像大小
    imageDisplay.Move 0, 0, ScaleWidth, ScaleHeight

    ' 更新视图大小
    view_width = ScaleWidth
    view_height = ScaleHeight

    ' 刷新图像
    layout_draw imageDisplay

End Sub


'
' 鼠标按钮按下
'
Private Sub imageDisplay_MouseDown(button As Integer, Shift As Integer, x As Single, y As Single)

    mouse_down button, Int(x), Int(y)

    ' 刷新图像
    layout_draw imageDisplay

End Sub


'
' 鼠标移动
'
Private Sub imageDisplay_MouseMove(button As Integer, Shift As Integer, x As Single, y As Single)

    mouse_move button, Int(x), Int(y)

    ' 刷新图像
    If (button <> 0) Then layout_draw imageDisplay

End Sub


'
' 鼠标按键释放
'
Private Sub imageDisplay_MouseUp(button As Integer, Shift As Integer, x As Single, y As Single)

    mouse_up button, Int(x), Int(y)

    ' 刷新图像
    layout_draw imageDisplay

End Sub


'
' 新建节点
'
Private Sub itemAdd_Click(index As Integer)

    ' 添加节点
    If (node_create(index) <> 0) Then
        If (index > 10) Then itemProcessOne_Click
        layout_draw imageDisplay ' 刷新图像
    End If

End Sub


'
' 复位当前工程
'
Private Sub itemNew_Click()

    ' 确认
    If (MsgBox("所有未保存的工作将会丢失。初始化新项目吗?", vbYesNo Or vbQuestion, "提醒") = vbYes) Then

        selection = -1

        reset_actions ' 重置所有鼠标动作
        view_identity ' 重置视图
        graph_new     '初始化新组成图

        ' 产生一个新的文件的名字
        counter = counter + 1
        file = "untitled" & counter

        ' 刷新图像
        layout_draw imageDisplay

    End If

End Sub


'
' 项目文件加载
'
Private Sub itemOpen_Click(index As Integer)

    ' check file name
    Dim length As Long
    length = Len(itemOpen(index).Caption)
    If (length <> 0) Then

        selection = -1

        reset_actions ' 重置所有鼠标动作
        view_identity ' 重置视图
        graph_new     ' 初始化新组成图

        If (project_read(App.Path & "\" & itemOpen(index).Caption) <> 0) Then

            ' 更新文件名
            file = Left$(itemOpen(index).Caption, length - 5)

            ' 为所有的节点生成缩略图,
            Dim i As Long
            i = 0
            Do While (i < nodes)
                node(i).kernel.buffer.render_thumbnail node(i).thumbnail(), thumb_width, thumb_height
                i = i + 1
            Loop

        Else ' 加载失败

            ' 产生一个新的文件的名字
            counter = counter + 1
            file = "untitled" & counter

            view_identity ' 重置视图
            graph_new     ' 初始化新组成图

            MsgBox "工程载入失败.", vbCritical, "出错"

        End If

        layout_draw imageDisplay ' 刷新图像

    End If

End Sub


'
' 渲染节点图
'
Private Sub itemProcess_Click()

    reset_actions                 ' 重置所有鼠标动作

    Load windowRender
    windowRender.Show vbModal, Me ' 开始渲染
    Unload windowRender

    layout_draw imageDisplay      ' 刷新图像

End Sub


'
' 渲染选定的节点
'
Private Sub itemProcessOne_Click()

    If (selection <> -1) Then
        reset_actions                   ' 重置所有鼠标动作

        Load windowRender
        windowRender.number = selection '处理选定的节点
        windowRender.Show vbModal, Me   ' 开始渲染
        Unload windowRender

        layout_draw imageDisplay        ' 刷新图像
    Else
        MsgBox "未选中节点.", vbExclamation, "提醒"
    End If

End Sub


'
' 打开节点配置对话框
'
Private Sub itemProperties_Click()

    If (selection <> -1) Then '

        reset_actions ' 重置所有鼠标动作

        ' 打开对话框
        node(selection).kernel.show_options
        node(selection).thumb_valid = 0 ' 无效的缩略图
        layout_draw imageDisplay ' 刷新图像 ()

    End If

End Sub



'
' 退出程序
'
Private Sub itemQuit_Click()

  Unload Me

End Sub


'
'删除选定的节点
'
Private Sub itemRemove_Click()

    If (selection <> -1) Then '

        ' 确认
        If (MsgBox("确认删除节点 #" & selection & " [" & node(selection).kernel.get_title & "]?", vbYesNo Or vbQuestion, "提醒") = vbYes) Then

            ' 摧毁节点
            node_destroy selection

            selection = -1 '
            reset_actions  ' 重置所有鼠标动作

            ' 刷新图像
            layout_draw imageDisplay

        End If

    End If

End Sub

'
'视图复位
Private Sub itemReset_Click()

  reset_actions ' 重置所有鼠标动作
  view_identity ' 视图复位

  ' 刷新图像
  layout_draw imageDisplay

End Sub

' 保存项目文件
'
Private Sub itemSaveAs_Click()

    ' 文件名
    Dim name As String
    name = InputBox("请输入文件名:", "保存工程", file)
    Dim length As Long
    length = Len(name)
    If (length <> 0) Then

        ' 检查文件名
        Dim i As Long
        i = 1
        Do While (i <= length)

            ' 测试每一个字符 (A-Z, a-z, 0-9)
            Dim char As Byte
            char = Asc(Mid$(name, i, 1))
            If ((char < 65 Or char > 90) And (char < 97 Or char > 122) And (char < 48 Or char > 57)) Then length = 0: Exit Do

            i = i + 1 '下一个字符
        Loop

        ' 保存二进制
        If (length <> 0) Then

            ' 获得文件名称与完整路径
            Dim fullname As String
            fullname = App.Path & "\" & name & ".node"

            ' 确认覆盖
            If (Len(Dir(fullname)) <> 0) Then
                If (Err.number <> 0) Then Err.Clear: MsgBox "工程保存失败.", vbCritical, "出错": Exit Sub
                If (MsgBox("文件已存在, 是否覆盖?", vbQuestion Or vbYesNo, "提醒") = vbNo) Then Exit Sub
            End If

            If (project_write(fullname) <> 0) Then
                file = name ' 更新文件名
            Else
                MsgBox "工程保存失败.", vbCritical, "出错"
            End If

        Else
            MsgBox "错误的文件名 (只允许输入 A..Z, a..z, 0..9等字符串).", vbExclamation, "提醒"
        End If

    End If

End Sub


'
' 更新文件列表
'
Private Sub menuFile_Click()

    On Error Resume Next

    ' 卸载全部项目
    Dim i As Long
    i = itemOpen.ubound
    Do While (i >= 0)
        itemOpen(i).Caption = vbNullString
        If (i <> 0) Then Unload itemOpen(i)
        i = i - 1
    Loop

    ' 列举了所有的文件在当前目录
    Dim index As Long
    index = 0
    Dim name As String
    name = Dir(App.Path & "/")
    Do While (Len(name) <> 0)

        ' 出错检查
        If (Err.number <> 0) Then Exit Do

        ' 把文件名插入菜单
        If Right$(LCase$(name), 5) = ".node" Then

            If (index <> 0) Then Load itemOpen(index) ' 创建菜单项
            itemOpen(index).Caption = name            ' 项目标题
            index = index + 1

        End If

        name = Dir ' f或许下一个文件名
    Loop

    ' 错误清除
    If (Err.number <> 0) Then Err.Clear

End Sub
