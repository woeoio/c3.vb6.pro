Option Explicit

' b1002: TabDlg (TABCTL32.OCX 1.1) 内置类型库回归夹具。
' SSTab 控件本体由 vb6forms_sstab.c 原生实现; 本夹具覆盖类型库面:
' TabDlg.SSTab / ISSTabCtl 属性与方法、OLE_HANDLE hWnd -> LongPtr、
' 以及 8 个枚举 / 54 个 ss* 常量 (含三段限定常量)。
Sub Main()
    Dim s As TabDlg.SSTab
    Dim v As Long
    Dim h As LongPtr
    Dim b As Boolean
    Dim strText As String

    s.Tabs = 3
    s.TabsPerRow = 3
    s.Tab = 1
    s.Style = ssStyleTabbedDialog
    s.TabOrientation = ssTabOrientationTop
    s.OLEDropMode = ssOLEDropNone
    s.ShowFocusRect = True
    s.WordWrap = True
    s.TabVisible = True
    s.TabEnabled = True
    s.TabCaption = "One"
    s.MousePointer = ssArrow
    s.BackColor = 0
    s.ForeColor = 0
    s.OLEDrag

    v = s.Tab
    v = s.Tabs
    v = s.TabsPerRow
    v = s.Rows
    v = s.Style
    v = s.TabOrientation
    strText = s.TabCaption
    strText = s.Caption
    b = s.Enabled
    h = s.hWnd
    s.hWnd = h

    v = ssStylePropertyPage
    v = ssTabOrientationBottom
    v = ssOLEDropManual
    v = ssInvalidPicture
    v = TabDlg.StyleConstants.ssStylePropertyPage
    v = TabDlg.TabOrientationConstants.ssTabOrientationBottom
    v = TabDlg.ErrorConstants.ssInvalidPicture
    Debug.Print v; strText; b; h
End Sub
