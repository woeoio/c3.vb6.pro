Attribute VB_Name = "B960GridTyped"
' b960 回归: DataGrid 作为 UDT 字段 / 过程形参类型时，即使构建机没有注册
' MSDATGRD.OCX 类型库 (CI runner)，也必须按内建控件对象槽 (void*) 走晚绑定，
' 不能发裸 `h.g.RowBookmark` C 结构访问 (C2224)。ComBoxGrid GridCombo.ctl:
' Public Type pDataStruct ... DataGridCntl As DataGrid。
Public Type TGridHolder
    g As DataGrid
End Type

Private Sub TouchGrid(ByVal g As DataGrid)
    If Not g Is Nothing Then g.Visible = False
End Sub

Sub Main()
    Dim h As TGridHolder
    TouchGrid h.g
    If h.g Is Nothing Then
        Debug.Print "B960-GRIDTYPE=1"
    Else
        Debug.Print "B960-GRIDTYPE=0"
    End If
    Debug.Print "B960-GRIDTYPE-DONE"
End Sub